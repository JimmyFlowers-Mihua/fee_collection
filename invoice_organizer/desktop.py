"""Windows 桌面界面。票据识别、归档和计算由共用批处理服务完成。"""

import json
from pathlib import Path
import re
from threading import Thread

from PySide6.QtCore import QDate, QObject, Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices, QFont, QIcon
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDateEdit, QFileDialog, QFrame, QGridLayout,
    QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMainWindow, QMessageBox, QProgressBar,
    QPushButton, QScrollArea, QVBoxLayout, QWidget,
)

from .project import business_meal_numbers, meal_limit_per_person, run, settings

ASSETS = Path(__file__).with_name("assets")


class FolderField(QLineEdit):
    """允许从资源管理器拖入一个目录。"""

    def dragEnterEvent(self, event):
        urls = event.mimeData().urls()
        if len(urls) == 1 and urls[0].isLocalFile() and Path(urls[0].toLocalFile()).is_dir():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if len(urls) == 1 and urls[0].isLocalFile() and Path(urls[0].toLocalFile()).is_dir():
            self.setText(str(Path(urls[0].toLocalFile())))
            event.acceptProposedAction()
        else:
            event.ignore()


class WorkEvents(QObject):
    progress = Signal(str)
    completed = Signal(object, int, int, int)
    failed = Signal(str)


def caption(text, style="fieldLabel"):
    label = QLabel(text)
    label.setObjectName(style)
    label.setTextFormat(Qt.TextFormat.PlainText)
    return label


def button(text, action, style="secondary"):
    control = QPushButton(text)
    control.setObjectName(style)
    control.setCursor(Qt.CursorShape.PointingHandCursor)
    control.clicked.connect(action)
    return control


def section(title):
    frame = QFrame()
    frame.setObjectName("card")
    layout = QVBoxLayout(frame)
    layout.setContentsMargins(24, 22, 24, 24)
    layout.setSpacing(16)
    layout.addWidget(caption(title, "sectionTitle"))
    return frame, layout


def field(label, control, adornment=None):
    block = QWidget()
    stack = QVBoxLayout(block)
    stack.setContentsMargins(0, 0, 0, 0)
    stack.setSpacing(6)
    title = caption(label)
    title.setBuddy(control)
    control.setAccessibleName(label)
    stack.addWidget(title)
    row = QHBoxLayout()
    row.setSpacing(8)
    row.addWidget(control, 1)
    if adornment is not None:
        row.addWidget(adornment)
    stack.addLayout(row)
    return block


def line(placeholder=""):
    control = QLineEdit()
    control.setClearButtonEnabled(True)
    control.setPlaceholderText(placeholder)
    return control


def divider():
    panel = QFrame()
    panel.setObjectName("divider")
    panel.setFixedHeight(1)
    return panel


def date_field():
    control = QDateEdit(QDate.currentDate())
    control.setCalendarPopup(True)
    control.setDisplayFormat("yyyy-MM-dd")
    return control


class Window(QMainWindow):
    def __init__(self, root):
        super().__init__()
        self.root = root
        self.base_config = {}
        self.business_numbers = []
        self.latest = None
        self.running = False
        self.events = WorkEvents(self)
        self.events.progress.connect(self.show_progress)
        self.events.completed.connect(self.complete)
        self.events.failed.connect(self.fail)
        self.setWindowTitle("发票整理与差旅报销")
        self.setWindowIcon(QIcon(str(ASSETS / "invoice.ico")))
        self.resize(1080, 720)
        self.setMinimumSize(840, 620)
        self.build_window()
        self.update_meal()

    def build_window(self):
        shell = QWidget()
        shell.setObjectName("shell")
        self.setCentralWidget(shell)
        layout = QVBoxLayout(shell)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        top = QWidget()
        top.setObjectName("top")
        header = QHBoxLayout(top)
        header.setContentsMargins(32, 23, 32, 22)
        header.setSpacing(15)
        icon = QLabel()
        icon.setPixmap(self.windowIcon().pixmap(46, 46))
        header.addWidget(icon, 0, Qt.AlignmentFlag.AlignTop)
        text = QVBoxLayout()
        text.setSpacing(4)
        text.addWidget(caption("发票整理", "pageTitle"))
        text.addWidget(caption("在本机识别票据、归档并生成差旅报销表", "muted"))
        header.addLayout(text, 1)
        self.import_button = button("读取任务参数", self.load_config)
        header.addWidget(self.import_button)
        layout.addWidget(top)
        layout.addWidget(divider())

        scroll = QScrollArea()
        scroll.setObjectName("formScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        body = QWidget()
        body.setObjectName("formBody")
        body_layout = QHBoxLayout(body)
        body_layout.setContentsMargins(32, 24, 32, 26)
        body_layout.setSpacing(20)
        self.trip_card = self.build_trip()
        self.expense_card = self.build_expenses()
        body_layout.addWidget(self.trip_card, 58)
        body_layout.addWidget(self.expense_card, 42)
        scroll.setWidget(body)
        layout.addWidget(scroll, 1)
        layout.addWidget(divider())

        bottom = QWidget()
        bottom.setObjectName("bottom")
        footer = QVBoxLayout(bottom)
        footer.setContentsMargins(32, 14, 32, 18)
        footer.setSpacing(10)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress.setFixedHeight(5)
        footer.addWidget(self.progress)
        actions = QHBoxLayout()
        actions.setSpacing(10)
        self.status = caption("选择票据目录并填写行程后开始整理。", "status")
        self.status.setWordWrap(True)
        actions.addWidget(self.status, 1)
        self.open_button = button("打开结果", self.open_latest)
        self.open_button.setEnabled(False)
        actions.addWidget(self.open_button)
        self.start_button = button("开始整理", self.start, "primary")
        self.start_button.setMinimumWidth(126)
        actions.addWidget(self.start_button)
        footer.addLayout(actions)
        layout.addWidget(bottom)

        self.source.setFocus()
        for control in (self.city, self.names, self.meal_days, self.meal_rate):
            control.textChanged.connect(self.update_meal)
        self.start_date.dateChanged.connect(self.update_meal)
        self.end_date.dateChanged.connect(self.update_meal)

    def build_trip(self):
        card, area = section("票据与行程")
        self.source = FolderField()
        self.source.setAcceptDrops(True)
        self.source.setClearButtonEnabled(True)
        self.source.setPlaceholderText("选择或拖入本次票据目录")
        self.output = line()
        # 长路径可在输入框中横向编辑，悬停时显示项目的完整位置。
        self.source.textChanged.connect(self.source.setToolTip)
        self.output.textChanged.connect(self.output.setToolTip)
        self.output.setText(str(self.root / "outputs"))
        area.addWidget(field("票据目录", self.source, button("浏览", self.pick_source)))
        support = caption("支持 PDF、JPG/JPEG、PNG、XML 和 OFD，自动归类与去重。", "muted")
        support.setWordWrap(True)
        area.addWidget(support)
        area.addWidget(field("保存位置", self.output, button("浏览", self.pick_output)))
        area.addWidget(divider())
        grid = QGridLayout()
        grid.setHorizontalSpacing(14)
        grid.setVerticalSpacing(14)
        self.start_date = date_field()
        self.end_date = date_field()
        self.city = line("例如 南宁")
        self.names = line("用顿号或逗号分隔")
        grid.addWidget(field("开始日期", self.start_date), 0, 0)
        grid.addWidget(field("结束日期", self.end_date), 0, 1)
        grid.addWidget(field("出差地区", self.city), 1, 0)
        grid.addWidget(field("出差人员", self.names), 1, 1)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        area.addLayout(grid)
        area.addStretch(1)
        return card

    def build_expenses(self):
        card, area = section("报销设置")
        self.meal_days = line("按日期自动计算")
        self.meal_rate = line("按地区自动设置")
        self.paper_taxi = line("按纸票金额手工录入")
        self.business_button = button("填写发票号码", self.edit_business_meals)
        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(14)
        grid.addWidget(field("计餐天数", self.meal_days), 0, 0)
        grid.addWidget(field("每日每人餐标（元）", self.meal_rate), 0, 1)
        grid.addWidget(field("纸质出租车费（元）", self.paper_taxi), 1, 0)
        grid.addWidget(field("指定业务招待", self.business_button), 1, 1)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        area.addLayout(grid)
        self.meal_mode = QComboBox()
        self.meal_mode.addItems(["按实报销", "按标准发放"])
        area.addWidget(field("餐费计算方式", self.meal_mode))

        preview = QFrame()
        preview.setObjectName("preview")
        preview_layout = QVBoxLayout(preview)
        preview_layout.setContentsMargins(15, 12, 15, 12)
        preview_layout.setSpacing(4)
        self.cap = caption("全员餐费上限", "previewTitle")
        self.meal_description = caption("填写人员后计算", "muted")
        self.meal_description.setWordWrap(True)
        preview_layout.addWidget(self.cap)
        preview_layout.addWidget(self.meal_description)
        area.addWidget(preview)

        self.recycle = QCheckBox("归档成功后回收完全相同的源副本")
        self.recycle.setToolTip("字节完全相同且已成功归档时，才会将源副本送入 Windows 回收站。")
        area.addWidget(self.recycle)
        area.addStretch(1)
        return card

    def get_people(self):
        return [part.strip() for part in re.split(r"[，,、；;\n]+", self.names.text()) if part.strip()]

    def form_values(self):
        return {
            "city": self.city.text().strip(),
            "start": self.start_date.date().toString("yyyy-MM-dd"),
            "end": self.end_date.date().toString("yyyy-MM-dd"),
            "people": self.get_people(),
        }

    def meal_values(self):
        data = {"meal_days": int(self.meal_days.text()) if self.meal_days.text().strip() else None,
                "business_meals": self.business_numbers.copy()}
        rate = self.meal_rate.text().strip()
        if rate:
            data["meal_rate"] = rate
        return data

    def update_meal(self):
        try:
            inputs = settings({**self.form_values(), **self.meal_values()})
        except (ValueError, KeyError):
            self.cap.setText("全员餐费上限")
            self.meal_description.setText("根据地区、计餐天数和出差人数计算。")
            return
        days, count, rate = inputs["meal_days"], len(inputs["people"]), inputs["meal_rate"]
        per_person = meal_limit_per_person(inputs) / 100
        self.cap.setText(f"全员餐费上限  ¥{count * per_person:,.2f}")
        if self.business_numbers:
            self.meal_description.setText(f"{days} 天，扣 {len(self.business_numbers)} 顿后每人 {per_person:,.2f} 元")
        else:
            self.meal_description.setText(f"{count} 人 × {days} 天 × {rate:,.2f} 元")

    def edit_business_meals(self):
        # 界面只指定票号，出票金额和可纳入状态统一由整理流程核验。
        text, accepted = QInputDialog.getMultiLineText(
            self, "指定业务招待", "每行一个发票号码。每张票按一顿扣减每人餐标。",
            "\n".join(self.business_numbers),
        )
        if accepted:
            try:
                self.set_business_meals(business_meal_numbers(text.split()))
            except ValueError as exc:
                QMessageBox.warning(self, "检查业务招待票号", str(exc))

    def set_business_meals(self, numbers):
        self.business_numbers = numbers.copy()
        self.business_button.setText(f"已指定 {len(numbers)} 顿" if numbers else "填写发票号码")
        self.update_meal()

    def browse(self, target, hint, title):
        current = Path(target.text().strip())
        path = current if target.text().strip() and current.is_dir() else hint
        selected = QFileDialog.getExistingDirectory(self, title, str(path if path.is_dir() else self.root))
        if selected:
            target.setText(str(Path(selected)))

    def pick_source(self):
        self.browse(self.source, self.root / "input", "选择本次票据所在目录")

    def pick_output(self):
        self.browse(self.output, self.root, "选择报销项目的保存位置")

    def load_config(self):
        path, _ = QFileDialog.getOpenFileName(self, "读取任务参数", str(self.root), "任务参数 (*.json)")
        if path:
            self.read_config(Path(path))

    def read_config(self, path):
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
            normalized = settings(data)
        except (OSError, ValueError, KeyError, TypeError) as exc:
            QMessageBox.warning(self, "任务参数有误", str(exc))
            return
        self.base_config = data
        self.city.setText(normalized["city"])
        self.names.setText("、".join(normalized["people"]))
        for control, key in ((self.start_date, "start"), (self.end_date, "end")):
            control.setDate(QDate.fromString(data[key], "yyyy-MM-dd"))
        for control, key in ((self.meal_days, "meal_days"), (self.meal_rate, "meal_rate"),
                             (self.paper_taxi, "paper_taxi")):
            value = data.get(key)
            control.setText("" if value is None else str(value))
        self.meal_mode.setCurrentText(data.get("meal_mode", "按实报销"))
        self.set_business_meals(normalized["business_meals"])
        self.status.setText(f"已读取 {path.name}。")

    def start(self):
        source = self.source.text().strip().strip('"')
        output = self.output.text().strip().strip('"')
        try:
            if not source or not output:
                raise ValueError("请选择票据目录和保存位置。")
            data = {**self.base_config, **self.form_values()}
            data.pop("meal_rate", None)
            data.update(self.meal_values())
            if data["meal_days"] != self.base_config.get("meal_days"):
                data.pop("meal_days_note", None)
            data["paper_taxi"] = self.paper_taxi.text().strip() or None
            data["meal_mode"] = self.meal_mode.currentText()
            settings(data)
        except (ValueError, KeyError) as exc:
            QMessageBox.warning(self, "检查出差资料", str(exc))
            return
        self.set_running(True)
        self.show_progress("准备整理票据")
        # 后台复用同一业务入口，Qt 信号把更新交回界面线程。
        Thread(target=self.process, args=(source, output, data, self.recycle.isChecked()), daemon=True).start()

    def process(self, source, output, data, recycle):
        try:
            result, entries, recycled = run(source, output, data, recycle=recycle, progress=self.events.progress.emit)
            pending = sum(e.status not in {"纳入", "业务招待", "附件", "重复文件", "重复发票",
                                          "人工排除", "从项目排除"} for e in entries)
            archives = sum(bool(e.archived) for e in entries)
            errors = sum(bool(item.get("error")) for item in recycled)
            self.events.completed.emit(result, archives, pending, errors)
        except Exception as exc:
            self.events.failed.emit(str(exc))

    def set_running(self, running):
        self.running = running
        self.trip_card.setEnabled(not running)
        self.expense_card.setEnabled(not running)
        self.start_button.setEnabled(not running)
        self.import_button.setEnabled(not running)
        self.start_button.setText("整理中" if running else "开始整理")

    def show_progress(self, message):
        self.status.setText(message)
        match = re.fullmatch(r"识别票据 (\d+)/(\d+)", message)
        if match:
            self.progress.setRange(0, int(match[2]))
            self.progress.setValue(int(match[1]))
        else:
            self.progress.setRange(0, 0)

    def complete(self, path, archives, pending, errors):
        self.set_running(False)
        self.progress.setRange(0, 1)
        self.progress.setValue(1)
        self.latest = path
        self.open_button.setEnabled(True)
        suffix = f"；{errors} 项源副本未能回收" if errors else ""
        self.status.setText(f"已归档 {archives} 份文件，待复核 {pending} 份{suffix}。报销表和 ZIP 已保存。")

    def fail(self, message):
        self.set_running(False)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.status.setText("整理未完成，可核对后重试。")
        QMessageBox.critical(self, "整理失败", message)

    def open_latest(self):
        if self.latest:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.latest)))

    def closeEvent(self, event):
        if self.running:
            event.ignore()
            self.status.setText("正在整理，完成后即可关闭窗口。")
        else:
            super().closeEvent(event)


def application():
    app = QApplication([])
    app.setApplicationName("发票整理")
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei UI", 10))
    app.setWindowIcon(QIcon(str(ASSETS / "invoice.ico")))
    # 冻结后样式与图标同在解包目录，绝对路径也能处理中文 exe 所在路径。
    style = (ASSETS / "desktop.qss").read_text(encoding="utf-8")
    app.setStyleSheet(style.replace("@ASSETS@", ASSETS.as_posix()))
    return app


def launch(root):
    app = application()
    window = Window(root)
    window.show()
    return app.exec()
