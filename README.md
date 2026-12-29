# 发票整理与差旅报销

一个在 Windows 上运行的桌面工具。把同一次出差的票据放进一个目录，填写行程和人员，工具会识别发票号码、日期和价税合计，完成分类、去重，并在本机生成 XLSX 报销表、票据归档和 ZIP。

## 快速开始

运行环境为 Windows 11 x64、Python 3.12 或更新版本，以及已注册自动化组件的 WPS 表格。图片和扫描件使用 Windows 中文 OCR。

```powershell
git clone https://github.com/JimmyFlowers-Mihua/fee_collection.git
cd fee_collection
.\启动发票整理.cmd
```

首次从源码启动会创建项目虚拟环境并安装依赖。窗口打开后，选择或拖入票据目录，填写起止日期、地区和人员，再点击「开始整理」。结果默认写入 `outputs/`，也可在窗口中更改保存位置。

### 构建单文件程序

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\build.ps1'
```

构建产物为 `dist/发票整理.exe`，内置 Python、Qt 和 PDF 组件。双击即可打开，出表使用本机 WPS。程序文件可单独复制到另一台满足系统条件的 Windows 电脑。

## 票据与报销规则

| 功能 | 处理方式 |
| --- | --- |
| 识别与分类 | 支持 PDF、JPG、JPEG、PNG、XML、OFD。归入「行程」「餐饮」「长途发票」「住宿」等目录。 |
| 去重与复核 | 完全相同的文件只归档一份。不同文件按票面发票号码核对，旧式发票同时核对发票代码。同金额、不同票号分别保留。同号字段冲突交由复核。 |
| 市内交通 | 打车发票计入费用，行程单随票归档作附件。纸质出租车费可手工录入。共同费用按人分摊到分。 |
| 餐费 | 餐饮票按任务所选目录计入，明细保留实际开票日期。默认计餐含首尾日，普通地区每天 100 元/人，北上广深 150 元/人。计餐天数和标准均可调整。 |
| 业务招待 | 可指定招待票号，每张票对应一顿，每顿扣减每人每天餐标的三分之一。可通过任务参数控制普通餐费超额是否自动转入业务招待。 |
| 报销与归档 | 工作簿含汇总、逐票明细和计算参数。识别失败或待核对的票据在明细标记。可选择在归档成功后将完全相同的源副本送入回收站。 |

## 试跑合成示例

示例包含两张同金额、不同票号的普通餐饮票，以及一张指定业务招待票。可在桌面窗口选择 `examples/receipts/`，通过「读取任务参数」加载配置，也可以在完成首次启动或构建后使用以下命令。

```powershell
& '.\.venv\Scripts\python.exe' -m invoice_organizer `
  --source '.\examples\receipts' `
  --config '.\examples\task.json'
```

示例报销总额为 **1,136.35 元**。配置和工作簿均使用合成数据。[示例任务参数](examples/task.json) · [示例输出工作簿](examples/expected/报销示例.xlsx)

### 常用任务参数

| 字段 | 用途 |
| --- | --- |
| `city`、`start`、`end`、`people` | 地区、起止日期、人员名单。日期格式为 `YYYY-MM-DD`。 |
| `meal_days`、`meal_rate`、`meal_mode` | 覆盖计餐天数、每日每人餐标，或选择「按实报销」「按标准发放」。 |
| `business_meals`、`auto_entertainment` | 指定招待发票号码列表，或控制普通餐费超额转入招待的行为。 |
| `excluded_invoice_numbers`、`report_variant` | 按票号排除文件和金额，为同一行程的不同版本添加名称。 |
| `paper_taxi`、`hotel`、`hotel_source` | 纸质出租车票金额、分人手录住宿费及来源。 |
| `overrides` | 以源目录内相对路径为键，记录人工补录的票号、日期、金额、分类、人员及备注。 |

个人配置可保存为 `*.local.json`。发票目录、任务参数、报销成果和构建缓存可在设备本地管理。

## 工程结构

| 路径 | 用途 |
| --- | --- |
| `invoice_organizer/recognition.py`、`ocr.ps1` | 读取票面和 XML/OFD，调用 Windows OCR。 |
| `invoice_organizer/project.py` | 票据判定、去重、费用核对和打包。 |
| `invoice_organizer/workbook.ps1` | 用本机 WPS 写入报销工作簿及计算公式。 |
| `invoice_organizer/desktop.py` | Qt 桌面界面。 |
| `examples/` | 合成输入、配置和导出示例。 |
| `build.ps1`、`invoice_organizer.spec` | Windows 单文件构建入口和资源清单。 |

项目源码采用 MIT 许可证。第三方组件遵循各自许可证。[LICENSE](LICENSE)
