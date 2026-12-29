"""批次扫描、去重、入账与发布。"""

from dataclasses import dataclass
from datetime import date
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from .recognition import (
    CATEGORIES, DISTANCE, FORMATS, HOTEL, MAX_FILE, MEAL, OTHER, REVIEW, TRIP,
    Ticket, money_cents, parse_ticket, powershell_script, read_text, render_ocr_images, run_ocr,
)

RANK = {ext: index for index, ext in enumerate((".pdf", ".ofd", ".xml", ".png", ".jpg", ".jpeg"))}
LINES = ("源文件", "归档文件", "分类", "票据类型", "发票号码", "开票日期", "消费/乘车日期", "人员",
         "识别金额(元)", "参与计算金额(元)", "处理状态", "识别来源", "备注")


@dataclass
class Entry:
    path: Path | None
    relative: Path
    digest: str
    ticket: Ticket
    archived: str = ""
    status: str = ""
    duplicate_of: str = ""
    included: int | None = None


def business_meal_numbers(numbers, label="指定业务招待"):
    """保留发票号文本和顺序，保证同一张票只代表一顿招待。"""
    if not isinstance(numbers, list) or any(not isinstance(n, str) or not re.fullmatch(r"[0-9]{8}|[0-9]{20}", n)
                                            for n in numbers):
        raise ValueError(f"{label}须填写 8 位或 20 位发票号码")
    if len(numbers) != len(set(numbers)):
        raise ValueError(f"{label}的发票号码重复")
    return numbers


def settings(data):
    city = str(data.get("city", "")).strip()
    names = [str(name).strip() for name in data.get("people", [])]
    if not city or len(city) > 40 or not 1 <= len(names) <= 50:
        raise ValueError("请填写地区及 1 至 50 位人员")
    if any(not name or len(name) > 30 for name in names) or len(names) != len(set(names)):
        raise ValueError("姓名不能为空、超过 30 字或重复")
    start, end = (date.fromisoformat(data[key]) for key in ("start", "end"))
    duration = (end - start).days + 1
    if not 1 <= duration <= 366:
        raise ValueError("行程日期范围须为 1 至 366 天")
    days = data.get("meal_days")
    if days is None:
        days = duration
    if type(days) is not int or not 0 <= days <= duration:
        raise ValueError("计餐天数须为行程范围内的整数")
    rate = data.get("meal_rate", 150 if city[:2] in {"北京", "上海", "广州", "深圳"} else 100)
    if money_cents(rate) < 0:
        raise ValueError("每日餐费标准不能为负数")
    hotel = data.get("hotel", {})
    if not set(hotel) <= set(names) or any(money_cents(v) < 0 for v in hotel.values()):
        raise ValueError("手录住宿费须为本次人员的非负金额")
    mode = data.get("meal_mode", "按实报销")
    if mode not in {"按实报销", "按标准发放"}:
        raise ValueError("餐费方式须为按实报销或按标准发放")
    paper_taxi = money_cents(data["paper_taxi"]) if data.get("paper_taxi") is not None else 0
    if paper_taxi < 0:
        raise ValueError("纸质出租车费不能为负数")
    excluded = business_meal_numbers(data.get("excluded_invoice_numbers", []), "排除票据")
    business = business_meal_numbers(data.get("business_meals", []))
    auto_entertainment = data.get("auto_entertainment", True)
    if type(auto_entertainment) is not bool:
        raise ValueError("自动计入业务招待须为布尔值")
    variant = data.get("report_variant", "")
    if not isinstance(variant, str) or len(variant) > 24:
        raise ValueError("报销版本名称须为不超过 24 字的文本")
    if set(excluded) & set(business):
        raise ValueError("同一张发票不能同时指定为业务招待和排除票据")
    return {**data, "city": city, "people": names, "start": start.isoformat(), "end": end.isoformat(),
            "auto_days": data.get("meal_days") is None, "auto_rate": "meal_rate" not in data,
            "meal_days": days, "meal_rate": money_cents(rate) / 100, "meal_mode": mode,
            "hotel": {name: money_cents(amount) for name, amount in hotel.items()}, "paper_taxi": paper_taxi,
            "business_meals": business, "excluded_invoice_numbers": excluded,
            "auto_entertainment": auto_entertainment, "report_variant": variant.strip()}


def meal_limit_per_person(config):
    # 一天三餐。先算人均扣减并四舍五入到分，再按人汇总，避免总额分摊误差。
    rate = money_cents(config["meal_rate"])
    deduction = (rate * len(config["business_meals"]) + 1) // 3
    return max(0, config["meal_days"] * rate - deduction)


def _digest(path):
    if path.stat().st_size > MAX_FILE:
        return ""
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _source_files(source):
    paths = []
    for folder, dirs, files in os.walk(source):
        dirs[:] = [d for d in dirs if not (Path(folder) / d).is_symlink()
                   and not (Path(folder) / d).is_junction()]
        for name in files:
            path = Path(folder) / name
            if path.suffix.lower() in FORMATS and not path.is_symlink() and path.is_file():
                paths.append(path)
            if len(paths) > 600:
                raise ValueError("一次最多处理 600 个票据文件，请按项目分批")
    return sorted(paths, key=lambda p: (RANK[p.suffix.lower()], p.relative_to(source).as_posix().casefold()))


def recognize(source, config, work, progress):
    files = _source_files(source)
    if not files and not config["paper_taxi"]:
        raise ValueError("所选目录中没有支持的票据文件")
    # 归档与 ZIP 同时暂存，限制同批源票据规模以控制磁盘占用。
    if sum(path.stat().st_size for path in files) > 2 * 1024 ** 3:
        raise ValueError("本批票据总大小超过 2 GB，请按项目分批")
    entries = []
    exact = {}
    overrides = config.get("overrides", {})
    unknown = set(overrides) - {path.relative_to(source).as_posix() for path in files}
    if unknown:
        raise ValueError(f"人工复核条目未找到源文件：{min(unknown)}")
    for index, path in enumerate(files, 1):
        relative = path.relative_to(source)
        digest = _digest(path)
        method = path.suffix[1:].upper()
        original = exact.get(digest)
        if original:
            entries.append(Entry(path, relative, digest, original.ticket, duplicate_of=original.relative.as_posix(),
                                 status="重复文件"))
            continue
        progress(f"识别票据 {index}/{len(files)}")
        try:
            if not digest:
                raise ValueError("票据大小超过 60 MB")
            raw = read_text(path)
            ticket = parse_ticket(raw, relative, method, config["people"])
            if ticket.amount is None and ticket.kind == "待识别" and not ticket.notes:
                images = render_ocr_images(path, work, index)
                try:
                    ocr = run_ocr(images)
                    if ocr:
                        words = "\n".join(ocr[image]["text"] for image in images)
                        ticket = parse_ticket(words, relative, method + " OCR", config["people"])
                        ticket.notes.extend(row["error"] for row in ocr.values() if row["error"])
                finally:
                    for image in images:
                        if image.parent == work:
                            image.unlink(missing_ok=True)
        except (OSError, ValueError, RuntimeError, BadZipFile, ET.ParseError, subprocess.TimeoutExpired) as exc:
            ticket = Ticket(REVIEW, "待识别", method, notes=[str(exc).splitlines()[0][:160]])
        entry = Entry(path, relative, digest, ticket)
        if digest:
            exact[digest] = entry
        if relative.as_posix() in overrides:
            _override(entry, overrides[relative.as_posix()], config["people"])
        entries.append(entry)
    return entries


def _override(entry, data, people):
    ticket = entry.ticket
    # 更正绑定原相对路径，明细中留人工来源，防止把未知金额默认为零。
    if data.get("category") is not None:
        if data["category"] not in CATEGORIES:
            raise ValueError("人工分类无效")
        ticket.category = data["category"]
    if data.get("amount") is not None:
        ticket.amount = money_cents(data["amount"])
    if data.get("person") is not None:
        if data["person"] not in people:
            raise ValueError("人工归属须为行程成员")
        ticket.person = data["person"]
    if data.get("number") is not None:
        if not re.fullmatch(r"[0-9]{8}|[0-9]{20}", data["number"]):
            raise ValueError("人工发票号码须为 8 或 20 位数字")
        ticket.number = data["number"]
    if data.get("issued") is not None:
        ticket.issued = date.fromisoformat(data["issued"]).isoformat()
    if data.get("include") is True:
        if ticket.kind in {"行程单", "订单凭证"} or ticket.amount is None:
            raise ValueError("行程单、订单凭证或金额空白的票据无法人工入账")
        ticket.kind = "发票"
    ticket.notes.append("人工复核：" + str(data.get("note", "见任务参数")))


def decide(entries, config):
    identified = {}
    for entry in entries:
        identity = entry.ticket.identity
        if not entry.duplicate_of and identity:
            identified.setdefault(identity, []).append(entry)
    for group in identified.values():
        if len(group) < 2:
            continue
        amounts = {entry.ticket.amount for entry in group}
        dates = {entry.ticket.issued for entry in group if entry.ticket.issued}
        bill_types = {entry.ticket.category for entry in group if entry.ticket.category != OTHER}
        if len(amounts) != 1 or None in amounts or len(dates) > 1 or len(bill_types) > 1:
            for entry in group:
                entry.status = "同号字段冲突"
            continue
        # 同票号且必要字段一致时优先保留已有文字层的文件，避免选中由截图生成的副本。
        first = min(group, key=lambda entry: "OCR" in entry.ticket.method)
        for entry in group:
            if entry is first:
                continue
            entry.duplicate_of = first.relative.as_posix()
            entry.status = "重复发票"
    excluded = set(config["excluded_invoice_numbers"])
    matched = {entry.ticket.number for entry in entries if entry.ticket.kind == "发票"}
    if missing := excluded - matched:
        raise ValueError(f"排除的发票号码未匹配到本批票据：{min(missing)}")
    for entry in entries:
        # 排除按票面号应用到所有副本，明细留痕，项目文件夹和 ZIP 不收录该票。
        if entry.ticket.kind == "发票" and entry.ticket.number in excluded:
            if not entry.duplicate_of:
                entry.status = "从项目排除"
            continue
        if entry.status:
            continue
        ticket = entry.ticket
        per_file = config.get("overrides", {}).get(entry.relative.as_posix(), {})
        if ticket.kind in {"行程单", "订单凭证"}:
            entry.status = "附件"
        elif per_file.get("include") is False:
            entry.status = "人工排除"
        elif ticket.category in {OTHER, REVIEW} or ticket.kind == "待识别" or ticket.amount is None:
            entry.status = "待复核"
        # 餐饮票以用户放入本项目为归属依据，消费日期与开票日期仅用于留痕。
        elif ticket.category != MEAL and ticket.service and not config["start"] <= ticket.service <= config["end"]:
            entry.status = "消费或乘车超期"
        elif (ticket.category != MEAL and not ticket.service and ticket.issued
              and ticket.issued < config["start"] and per_file.get("include") is not True):
            entry.status = "开票早于行程"
        elif ticket.category == DISTANCE and not ticket.person:
            entry.status = "待分配人员"
        elif ticket.category == HOTEL and ticket.person in config["hotel"]:
            entry.status = "住宿已有手录"
        elif ticket.category == HOTEL and not ticket.person:
            entry.status = "待分配人员"
        else:
            entry.status = "纳入"
            entry.included = ticket.amount
        if ticket.category != MEAL and ticket.issued and ticket.issued > config["end"]:
            ticket.notes.append("行程结束后开票")

    # 招待按已核验的唯一餐饮发票号选取，避免同额票和复本误计为招待。
    for number in config["business_meals"]:
        matches = [e for e in entries if e.status == "纳入" and e.ticket.category == MEAL
                   and e.ticket.number == number and e.included > 0]
        if len(matches) != 1:
            raise ValueError(f"指定业务招待票号 {number} 未匹配到唯一可计入的餐饮发票")
        matches[0].status = "业务招待"


def _safe_filename(value):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip(" .")[:95] or "报销"


def _archive(entries, stage):
    for entry in entries:
        if entry.duplicate_of or entry.path is None or entry.status == "从项目排除":
            continue
        ticket = entry.ticket
        category = REVIEW if entry.status == "同号字段冲突" or ticket.kind == "待识别" and ticket.category == OTHER else ticket.category
        folder = stage / category
        folder.mkdir(exist_ok=True)
        filename = _safe_filename(entry.path.stem) + entry.path.suffix.lower()
        target = folder / filename
        suffix = 2
        while target.exists():
            target = folder / f"{Path(filename).stem}_{suffix}{entry.path.suffix.lower()}"
            suffix += 1
        shutil.copyfile(entry.path, target)
        if entry.digest and _digest(target) != entry.digest:
            raise ValueError(f"复制时票据源文件发生变化：{entry.relative}")
        entry.archived = target.relative_to(stage).as_posix()


def _report_rows(entries):
    return [[e.relative.as_posix(), e.archived, e.ticket.category, e.ticket.kind,
             e.ticket.number, e.ticket.issued, e.ticket.service, e.ticket.person,
             None if e.ticket.amount is None else e.ticket.amount / 100,
             None if e.included is None else e.included / 100, e.status, e.ticket.method,
             "；".join(e.ticket.notes
                       + (["按一顿业务招待扣减每人餐标"] if e.status == "业务招待" else [])
                       + ([f"保留版本：{e.duplicate_of}"] if e.duplicate_of else []))]
            for e in entries]


def _windows_call(script_name, payload, timeout=120):
    process = subprocess.run(
        powershell_script(), encoding="utf-8", errors="replace", capture_output=True,
        input=json.dumps(payload, ensure_ascii=True), timeout=timeout,
        env={**os.environ, "INVOICE_SCRIPT": str(Path(__file__).with_name(script_name))},
        creationflags=subprocess.CREATE_NO_WINDOW, check=False,
    )
    if process.returncode:
        raise RuntimeError(process.stderr.strip() or process.stdout.strip() or f"{script_name} 执行失败")
    return process.stdout


def _verify_workbook(path, entries, config):
    # 发布前核对保存后的公式缓存与逐张票据金额，避免 COM 成功但少写明细时交付低估汇总。
    sums = {category: sum(e.included for e in entries if e.included is not None and e.ticket.category == category)
            for category in (DISTANCE, TRIP, HOTEL, MEAL)}
    cap = meal_limit_per_person(config) * len(config["people"])
    selected = sum(e.included for e in entries if e.status == "业务招待")
    regular = sums[MEAL] - selected
    meals = cap if config["meal_mode"] == "按标准发放" else min(cap, regular)
    # 无招待版本保留超额餐饮票的金额记录，汇总只计个人餐费上限。
    entertainment = selected
    if not config["business_meals"] and config["auto_entertainment"]:
        entertainment = max(0, regular - cap)
    lodging = sums[HOTEL] + sum(config["hotel"].values())
    total = len(config["people"]) + 3
    expected = {f"B{total}": sums[DISTANCE], f"C{total}": sums[TRIP], f"D{total}": lodging,
                f"E{total}": meals, "G3": entertainment,
                "H3": sums[DISTANCE] + sums[TRIP] + lodging + meals + entertainment}
    with ZipFile(path) as book:
        summary = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
        details = ET.fromstring(book.read("xl/worksheets/sheet2.xml"))
    saved = {c.get("r"): c for c in summary.findall(".//{*}c")}
    for address, amount in expected.items():
        found = saved.get(address)
        if (found is None or found.find("{*}f") is None or found.get("t") == "e"
                or money_cents(found.findtext("{*}v")) != amount):
            raise RuntimeError(f"WPS 工作簿汇总 {address} 与纳入票据金额不一致")
    written = [c for c in details.findall(".//{*}c")
               if c.get("r", "").startswith("A") and c.get("r") != "A1" and c.find("{*}v") is not None]
    if len(written) != len(entries):
        raise RuntimeError("WPS 工作簿票据明细写入不完整")


def _publish(stage, parent, title):
    # Windows 的 rename 不会替换既有目录，重复与并行运行各保留自己的版本。
    for index in range(1, 1000):
        target = parent / (title if index == 1 else f"{title}_{index}")
        try:
            return stage.rename(target)
        except FileExistsError:
            continue
    raise ValueError("同名整理版本已经过多")


def _recycle_duplicates(entries, root):
    # 发布成功后只回收逐字节相同且源文件未变化的副本，保留跨格式电子原件。
    deletable = []
    by_file = {e.relative.as_posix(): e for e in entries}
    for entry in entries:
        keeper = by_file.get(entry.duplicate_of)
        if entry.status != "重复文件" or entry.path is None or not keeper or keeper.path is None:
            continue
        if entry.path.is_symlink() or not entry.path.resolve().is_relative_to(root):
            continue
        if keeper.path.is_symlink() or not keeper.path.resolve().is_relative_to(root):
            continue
        try:
            if _digest(entry.path) == entry.digest and _digest(keeper.path) == entry.digest:
                deletable.append(str(entry.path))
        except OSError:
            continue
    if not deletable:
        return []
    return json.loads(_windows_call("recycle.ps1", deletable, timeout=60))


def run(source, output, data, *, recycle=False, progress=lambda message: None):
    config = settings(data)
    source, output = Path(source).resolve(), Path(output).resolve()
    if not source.is_dir() or output.is_relative_to(source):
        raise ValueError("请选择存在的票据目录，以及位于票据目录之外的输出位置")
    start, end = config["start"], config["end"]
    end_label = end[5:] if start[:4] == end[:4] else end
    title = f"{start.replace('-', '.')}-{end_label.replace('-', '.')}{config['city']}出差费用报销"
    if config["report_variant"]:
        # 文件夹、表名和 ZIP 使用同一个版本标识，避免两个口径在流转中混用。
        title = f"{title}（{config['report_variant']}）"
    basename = _safe_filename(title)
    parent = output / date.today().isoformat()
    parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".整理-", dir=parent) as temp:
        work = Path(temp)
        stage = work / "项目"
        stage.mkdir()
        entries = recognize(source, config, work, progress)
        decide(entries, config)
        if config["paper_taxi"]:
            # 纸质凭证只在明细和金额汇总占一行，归档文件列留空供核对原件。
            paper = Ticket(TRIP, "纸质出租车票", "手工录入", amount=config["paper_taxi"],
                           notes=["用户提供金额，纸质原件随报销交验。"])
            entries.append(Entry(None, Path("纸质出租车票"), "", paper, status="纳入",
                                 included=paper.amount))
        progress("归档并生成报销工作簿")
        _archive(entries, stage)
        workbook = stage / (basename + ".xlsx")
        payload = {**config, "path": str(workbook), "title": title,
                   "headers": LINES, "rows": _report_rows(entries)}
        _windows_call("workbook.ps1", payload)
        if not workbook.is_file():
            raise RuntimeError("WPS 未生成工作簿")
        _verify_workbook(workbook, entries, config)
        archive = work / (basename + ".zip")
        with ZipFile(archive, "w", compression=ZIP_DEFLATED, compresslevel=3) as bundle:
            for file in sorted(stage.rglob("*")):
                if file.is_file():
                    bundle.write(file, f"{basename}/{file.relative_to(stage).as_posix()}")
        with ZipFile(archive) as bundle:
            if bundle.testzip():
                raise RuntimeError("项目压缩包完整性检查失败")
        archive.rename(stage / archive.name)
        target = _publish(stage, parent, basename)
    recycle_results = []
    if recycle:
        try:
            recycle_results = _recycle_duplicates(entries, source)
        except (OSError, RuntimeError, ValueError, subprocess.TimeoutExpired) as exc:
            recycle_results = [{"error": str(exc)}]
    return target, entries, recycle_results
