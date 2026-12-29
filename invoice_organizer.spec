# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path

root = Path(SPECPATH).resolve()
package = root / "invoice_organizer"
assets = package / "assets"

# 显式打包应用资源和本机脚本，来件、报销成果和任务配置都留在设备工作目录。
data = [(str(assets / name), "invoice_organizer/assets")
        for name in ("desktop.qss", "invoice.ico", "chevron.png", "check.png")]
data.extend((str(package / name), "invoice_organizer")
            for name in ("ocr.ps1", "workbook.ps1", "recycle.ps1"))

analysis = Analysis(
    [str(root / "packaged_entry.py")],
    pathex=[str(root)],
    datas=data,
)
compiled = PYZ(analysis.pure)
exe = EXE(
    compiled,
    analysis.scripts,
    analysis.binaries,
    analysis.datas,
    [],
    name="发票整理",
    icon=str(assets / "invoice.ico"),
    version=str(assets / "file_version.txt"),
    console=False,
    upx=False,
)
