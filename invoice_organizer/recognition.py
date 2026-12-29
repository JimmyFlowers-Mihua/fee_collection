"""从票面读取金额、票号和票据类型。"""

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, InvalidOperation
import json
import os
from pathlib import Path
import re
import subprocess
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pymupdf

FORMATS = {".pdf", ".jpg", ".jpeg", ".png", ".xml", ".ofd"}
TRIP, MEAL, DISTANCE, HOTEL, OTHER, REVIEW = "行程", "餐饮", "长途发票", "住宿", "其他", "待复核"
CATEGORIES = (TRIP, MEAL, DISTANCE, HOTEL, OTHER, REVIEW)
AMOUNT = r"(-?(?:\d{1,3}(?:,\d{3})+|\d{1,9})(?:\.\d{1,2})?)(?![\d.])"
DATE = r"(20\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?"
TICKET_ID = r"(?:发票号码|发票号)[:：,，·]*([0-9]{20}|[0-9]{8})(?!\d)"
INN_KEYS = r"住宿(?:费|服务)|旅馆住宿|宾馆住宿|酒店住宿|旅店服务|客房费"
LOCAL_KEYS = r"出租车|出租汽车|客运服务|网约车|打车|滴滴出行|高德出行|曹操出行|首汽约车|如祺出行"
LONG_KEYS = r"铁路电子客票|铁路客票|铁路电子发票|火车票|高铁票|航空运输电子客票|机票|飞机票|航空客运"
FOOD_KEYS = r"餐饮|餐费|餐食|送餐|咖啡|美团|三快智送|饿了么|奶茶|快餐|小吃|餐馆|蛋糕"
OCR_TIMEOUT = 100
MAX_FILE = 60 * 1024 ** 2
MAX_XML = 4 * 1024 ** 2


@dataclass
class Ticket:
    category: str
    kind: str
    method: str
    amount: int | None = None
    number: str = ""
    series: str = ""
    issued: str = ""
    service: str = ""
    person: str = ""
    notes: list[str] = field(default_factory=list)

    @property
    def identity(self):
        # 八位旧版号码需要发票代码限定，同额和同名无法证明票据相同。
        if self.kind != "发票":
            return None
        if len(self.number) == 20 or (len(self.number) == 8 and self.series):
            return self.series if len(self.number) == 8 else "", self.number
        return None


def money_cents(value):
    try:
        amount = Decimal(str(value).replace(",", ""))
        if not amount.is_finite() or abs(amount) > 999999999 or amount * 100 != (amount * 100).to_integral_value():
            raise ValueError
        return int(amount * 100)
    except (ValueError, InvalidOperation) as exc:
        raise ValueError("金额须为有限数值，且最多保留两位小数") from exc


def _date(match):
    if match:
        try:
            return date(*(int(part) for part in match.groups())).isoformat()
        except ValueError:
            pass
    return ""


def _compact(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def _money(pattern, text):
    return {money_cents(v) for v in re.findall(pattern, text)}


def _uppercase_money(text):
    # OCR 易漏掉小写分位，常见人民币大写作为独立金额来源。
    digits = dict(zip("零壹贰叁肆伍陆柒捌玖", range(10)))
    units = {"拾": 10, "佰": 100, "仟": 1000}
    amount = re.search(
        r"价税合计.{0,130}?(负?)([零壹贰叁肆伍陆柒捌玖拾佰仟万]+)[圆元]"
        r"(?:(?:([壹贰叁肆伍陆柒捌玖])角)?(?:零?([壹贰叁肆伍陆柒捌玖])分|整|正)|([壹贰叁肆伍陆柒捌玖])角)",
        text,
    )
    if not amount:
        return None
    total, section, number = 0, 0, 0
    for char in amount[2]:
        if char == "万":
            total += (section + number) * 10000
            section, number = 0, 0
        elif char in units:
            section += (number or int(char == "拾")) * units[char]
            number = 0
        else:
            number = digits[char]
    cents = ((total + section + number) * 100
             + digits.get(amount[3] or amount[5], 0) * 10 + digits.get(amount[4], 0))
    return -cents if amount[1] else cents


def parse_ticket(text, relative, method, names):
    normalized = unicodedata.normalize("NFKC", text)
    target = _compact(normalized)
    filename = relative.name
    ticket = Ticket(OTHER, "待识别", method)
    ids = set(re.findall(TICKET_ID, target))
    if len(ids) == 1:
        ticket.number = ids.pop()
    if len(ids) > 1:
        return Ticket(REVIEW, "待识别", method, notes=["同一文件出现多个发票号码"])
    series = re.search(r"发票代码:?([0-9]{10,12})(?!\d)", target)
    ticket.series = series[1] if series else ""
    ticket.issued = _date(re.search(r"开票日(?:期|为)?[:：,，]*" + DATE, target))
    if re.search(LONG_KEYS, target):
        ticket.category = DISTANCE
    elif re.search(r"行程单|行程报销单|TRIPTABLE", target, re.I) or "行程单" in filename or "行程报销单" in filename:
        ticket.category, ticket.kind = TRIP, "行程单"
    elif re.search(INN_KEYS, target):
        ticket.category = HOTEL
    elif re.search(FOOD_KEYS, target):
        ticket.category = MEAL
    elif re.search(LOCAL_KEYS, target):
        ticket.category = TRIP
    elif re.search(FOOD_KEYS, relative.as_posix()):
        ticket.category = MEAL
    elif re.search(r"高铁|火车票|飞机票|机票|[GDCZTK]\d{2,5}-", filename):
        ticket.category = DISTANCE
    elif re.search(LOCAL_KEYS, filename):
        ticket.category = TRIP

    # 票面含税小写与票价优先，订单支付金额、金额税额小计和文件名均不能入账。
    if ticket.kind == "行程单":
        amounts = _money(r"(?:合计|总金额)[:¥￥]*" + AMOUNT + "元", target)
    else:
        if "OCR" in method:
            amounts = _money(r"小写[)>〉]*[:¥￥YV]*(-?\d{1,9}\.\d{2})(?![\d.])", target)
            upper = _uppercase_money(target)
            if upper is not None:
                amounts.add(upper)
        else:
            amounts = _money(r"(?:小写\)|小写|价税合计)\s*[:：]?\s*[¥￥]?\s*" + AMOUNT, normalized)
            amounts |= _money(r"(?:小写\)|小写|价税合计)[:¥￥]*" + AMOUNT, target)
            amounts |= _money(r"(?:小写\)|价税合计)[^\d¥￥\n]{0,35}[¥￥]\s*" + AMOUNT, normalized)
        if ticket.category == DISTANCE and not amounts:
            if "航空" in target or "机票" in target:
                # 航空票价可能不含燃油费及税费，航空行程单优先读合计金额。
                amounts = _money(r"(?:实付金额|合计金额|总金额|合\s*计)\s*[:¥￥\s]*" + AMOUNT, normalized)
            else:
                amounts = _money(r"(?:票\s*价|实付金额|合计金额)\s*[:¥￥\s]*" + AMOUNT, normalized)
        if len(amounts) == 1:
            ticket.amount = amounts.pop()
            if ticket.number or re.search(r"电子发票|发票联|铁路电子客票|航空运输电子客票", target):
                ticket.kind = "发票"
    if len(amounts) == 1:
        ticket.amount = amounts.pop()
    elif len(amounts) > 1:
        ticket.notes.append("票面有多个金额候选")

    if ticket.category == DISTANCE:
        ticket.service = _date(re.search(DATE + r"\s*\d{1,2}:\d{2}", normalized))
        matches = [name for name in names if _compact(name) in target]
        if len(matches) == 1:
            ticket.person = matches[0]
    elif ticket.category == HOTEL:
        matches = [name for name in names if re.search(r"(?:入住人|住客姓名)[:：]*" + re.escape(_compact(name)), target)]
        if len(matches) == 1:
            ticket.person = matches[0]
    if ticket.kind == "行程单":
        ticket.service = _date(re.search(r"行程起止日期\s*[:：]?\s*" + DATE, normalized))
    if ticket.kind == "待识别" and re.search(r"订单详情|订单号码|订单编号|申请开票|实付|支付成功|交易成功|开票失败|开票中", target):
        ticket.kind = "订单凭证"
    return ticket


class _SafeTree(ET.TreeBuilder):
    def doctype(self, name, public_id, system_id):
        raise ValueError("不读取含 DTD 的票据 XML")


def _xml(content):
    if len(content) > MAX_XML:
        raise ValueError("票据 XML 超过大小上限")
    return ET.fromstring(content, parser=ET.XMLParser(target=_SafeTree()))


XML_FIELDS = {
    "einvnumber": "发票号码", "einvno": "发票号码", "invoicenumber": "发票号码",
    "invoiceno": "发票号码", "invoicecode": "发票代码", "issuetime": "开票日期",
    "invoicedate": "开票日期", "issuedate": "开票日期", "totalamttax": "价税合计",
    "totalamountwithtax": "价税合计", "totalamountincludingtax": "价税合计", "totalamtwithtax": "价税合计",
    "taxinclusiveamount": "价税合计", "invoicetotalamount": "价税合计",
    "issuetype": "发票类型", "invoicetypename": "发票类型",
}


def _structured(root):
    lines = []
    for node in root.iter():
        if len(node) or not node.text:
            continue
        label = node.tag.rsplit("}", 1)[-1]
        value = node.text.strip()
        translated = XML_FIELDS.get(label.lower().replace("_", ""))
        if translated:
            lines.append(f"{translated}：{value}")
        elif label in {"发票号码", "发票代码", "开票日期", "价税合计", "票价"}:
            lines.append(f"{label}：{value}")
        else:
            lines.append(value)
    return "\n".join(lines)[:180000]


def read_text(path):
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        with pymupdf.open(path) as doc:
            if doc.needs_pass or not 1 <= len(doc) <= 10:
                raise ValueError("PDF 加密、空白或超过 10 页")
            return "\n".join(page.get_text(sort=True)[:18000] for page in doc)
    if suffix == ".xml":
        with path.open("rb") as stream:
            return _structured(_xml(stream.read(MAX_XML + 1)))
    if suffix == ".ofd":
        # OFD 仅读符合约束的正文 XML 及内嵌票据数据，无需将 ZIP 路径解压到磁盘。
        with ZipFile(path) as archive:
            entries = archive.infolist()
            if len(entries) > 256:
                raise ValueError("OFD 内部文件过多")
            parts = [e for e in entries if e.filename.lower().endswith(".xml")]
            if sum(e.file_size for e in parts) > 2 * MAX_XML:
                raise ValueError("OFD XML 展开大小超限")
            if not any(e.filename.lower() == "ofd.xml" for e in parts):
                raise ValueError("OFD 缺少主文档描述")
            lines = []
            for entry in parts:
                if entry.file_size > MAX_XML:
                    raise ValueError("OFD XML 大小超限")
                root = _xml(archive.read(entry))
                labels = [n.text.strip() for n in root.iter() if n.tag.rsplit("}", 1)[-1] == "TextCode" and n.text]
                if labels:
                    lines.extend(labels)
                elif re.search(r"invoice|attach|发票", entry.filename, re.I):
                    lines.append(_structured(root))
            return "\n".join(lines)[:180000]
    return ""


def render_ocr_images(path, work, key):
    if path.suffix.lower() in {".jpg", ".jpeg", ".png"}:
        return [path]
    if path.suffix.lower() == ".ofd":
        # 图片版 OFD 保留原件，只读取受限大小的内嵌 JPEG/PNG 供离线 OCR。
        with ZipFile(path) as archive:
            images = [e for e in archive.infolist() if Path(e.filename).suffix.lower() in {".jpg", ".jpeg", ".png"}]
            if len(images) > 10 or sum(e.file_size for e in images) > MAX_FILE:
                raise ValueError("OFD 内嵌图像数量或大小超限")
            paths = []
            for index, entry in enumerate(images):
                target = work / f"{key}-{index}{Path(entry.filename).suffix.lower()}"
                target.write_bytes(archive.read(entry))
                paths.append(target)
            return paths
    if path.suffix.lower() != ".pdf":
        return []
    with pymupdf.open(path) as doc:
        paths = []
        for index, page in enumerate(doc):
            zoom = min(3.0, 2300 / max(page.rect.width, page.rect.height))
            target = work / f"{key}-{index}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), colorspace=pymupdf.csRGB).save(target)
            paths.append(target)
        return paths


def run_ocr(paths):
    if not paths:
        return {}
    result = subprocess.run(
        powershell_script(),
        env={**os.environ, "INVOICE_SCRIPT": str(Path(__file__).with_name("ocr.ps1"))},
        input=json.dumps([str(p) for p in paths]), encoding="utf-8", errors="replace",
        capture_output=True, timeout=OCR_TIMEOUT, check=False,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    if result.returncode:
        raise ValueError("Windows 中文 OCR 执行失败：" + result.stderr.strip()[-350:])
    return {Path(record["path"]): record for record in json.loads(result.stdout)}


def powershell_script():
    # Windows PowerShell 5.1 的 -File 会按系统代码页读取无 BOM 文件，显式 UTF-8 保留中文。
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    return [
        str(powershell), "-NoProfile", "-NonInteractive", "-Command",
        "& ([scriptblock]::Create([IO.File]::ReadAllText($env:INVOICE_SCRIPT)))",
    ]
