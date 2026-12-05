# DropPrint · 拖放打印

给打印店/文印店用的 Windows 桌面小工具：**把文件拖到某一张方案卡片上，就直接按那格的纸张、彩色、单双面、份数打出来**，不弹窗、不确认、不用每次改设置。

自带一个离线 PDF 工具箱（合并/拆分/转图/水印/加密/压缩/旋转），另外可一键打开内置信创 PDF 工具箱（43 项）。

- 语言：Python 3 + tkinter
- 打包：PyInstaller（单文件 exe，客户机不用装 Python）
- 平台：Windows 10 / 11（64 位）

---

## 主要功能

**卡片墙式方案**
窗口中间是一格一格的大色块，一格 = 一个打印方案（「A4 黑白双面」「彩色单面」「A3 海报」「照片 6 寸」……）。文件拖到哪一格，就按那一格打；拖到格子外，按当前选中那格打。双击一格可以选文件打。窗口拉大格子自动变大。右键管卡片：编辑、复制、换颜色、前后挪、删除。

**每个方案可设**
纸张（A4/A3/A5/A6/B5/Letter/Legal/Tabloid/自定义毫米尺寸）、方向、黑白或彩色、单面或双面（长边/短边翻转）、份数、缩放方式、页码范围、纸盒，另有**自定义打印参数**可以自由增删，原样透传给打印引擎（`odd` 只打奇数页、`copies=3`、`paper=A5` 之类）。

**拖放直接打**
拖进来默认直接打印，不打断工作流。想打之前确认一下，在设置里关掉「拖进来直接打印」，就会先弹出确认框（几个文件、多少页、多少张纸）。

**格式支持**
| 类型 | 扩展名 | 处理方式 |
|---|---|---|
| PDF | `.pdf` | 读真实页数后直接打印 |
| 图片 | `.jpg .jpeg .png .bmp .tif .tiff .webp` | 一张图 = 一页 |
| Word | `.doc .docx .rtf` | 本机 WPS/Office 转 PDF 后打印 |
| Excel | `.xls .xlsx .csv` | 同上 |
| PPT | `.ppt .pptx` | 同上 |
| 文本 | `.txt` | 按行数折算纸页 |

Word/Excel/PPT 靠本机装的 WPS 或 Office 做转换，店里电脑一般都有 WPS 就够。

**打印队列与记录**
打印任务排队串行发送，避免多任务同时怼打印机。右上角「打印记录」保存每一单：几个文件、多少页、多少张纸、成功/失败原因。

**离线 PDF 工具箱**
全部本地处理，文件不外传：

- 合并多个 PDF（可调顺序）
- 拆分：每 N 页一个、每页一个；提取指定页；删除指定页
- 转图片：PNG/JPG，DPI 72–600
- 文字水印：字号、透明度、角度（任意角度，整页斜向平铺）
- 加密/解密：打开密码，可限制打印与复制
- 压缩、整篇旋转

**内置信创 PDF 工具箱**
`web/xcpdf.html` 是一个单文件版 PDF 工具箱（内含 pdf.js，43 项功能）。程序右上角蓝按钮「信创工具箱（内置）」会用默认浏览器打开它，不用另装任何东西。也可以在设置里指定外部独立程序的 exe，用外部版打开。

---

## 快速开始（已经有 exe 的话）

1. 双击 `DropPrint.exe`
2. 右上「⚙ 设置」→ 确认「打印引擎」是绿色 ✅（红色就点「浏览」选 `engine\SumatraPDF.exe`）
3. 右键任意一格 →「编辑这个方案」→ 选打印机、纸张、黑白彩色、单双面、份数 → 保存
4. 把文件拖到那格上，打出来了

> exe 必须和 `engine\SumatraPDF.exe` 放在同一层目录（`engine` 是打印引擎所在文件夹）。

---

## 从源码运行 / 构建

### 1. 装依赖

```bash
pip install -r requirements.txt
```

需要 Python 3.10+（开发用的是 3.12），Windows 上自带 tkinter。

### 2. 准备打印引擎

去 [SumatraPDF 官网](https://www.sumatrapdfreader.org/download-free-pdf-viewer) 下 **64 位便携版（portable）**，把 `SumatraPDF.exe` 放进 `engine/` 目录：

```
engine/SumatraPDF.exe
```

> 这个文件体积大、且有它自己的许可证（AGPLv3），所以不随仓库提供。

### 3. 直接跑源码

```bash
python app.py
```

拖放功能依赖 `tkinterdnd2`；没装也能启动，只是拖放不可用（会走「选文件打印」的兜底）。

### 4. 打包 exe

```bash
pyinstaller DropPrint.spec
```

产物：`dist/DropPrint.exe`（单文件，约 45–50 MB，含 Python 运行时和内置工具箱）。

另外两个 spec：

| 文件 | 用途 |
|---|---|
| `DropPrint.spec` | 单文件 exe，正式发布用 |
| `DropPrintDir.spec` | 目录版（启动快、方便改文件排查） |
| `DropPrintDbg.spec` | 目录版 + 控制台，能看报错堆栈，调试用 |

在非 Windows 环境（Wine）里打包时用 `python run_pyi.py DropPrint.spec`：PyInstaller 的 isolated 子进程在 Wine 下会挂，`run_pyi.py` 把它降级成同进程执行，产物一样。

### 5. 跑自测

```bash
python test_core.py
```

覆盖打印参数串生成、页数统计、张数换算、PDF 全部工具、配置读写，共 20 项。

---

## 目录结构

```
app.py            主程序：窗口、拖放、队列、卡片墙装配
ui_tiles.py       卡片墙（方案色块 + 右键菜单 + 拖放命中判断）
ui_preset.py      方案编辑窗口
ui_settings.py    设置窗口
ui_pdftools.py    PDF 工具箱界面
ui_common.py      配色、字体、控件封装、toast、窗口居中
printer.py        打印引擎：SumatraPDF 静默打印、Office 转 PDF、页数统计、张数换算
pdftools.py       PDF 操作实现（PyMuPDF + pypdf）
store.py          方案/设置/打印记录持久化（JSON）
winutil.py        平台相关：数据目录、打印机列表、内置资源定位
test_core.py      核心逻辑自测
run_pyi.py        Wine 下打包入口
assets/icon.ico   图标
web/xcpdf.html    内置信创 PDF 工具箱（单文件，43 项）
engine/           放 SumatraPDF.exe（不随仓库提供）
docs/使用说明.txt  给店里用的中文操作说明
```

用户配置和打印记录不写在程序目录，在：

```
%APPDATA%\DropPrint\config.json
```

设置窗口里有「打开配置与记录文件夹」。换电脑时把这个 json 一起拷过去，方案就搬过去了。

---

## 方案字段与打印参数对照

方案在 `config.json` 里长这样，最终会拼成 SumatraPDF 的 `-print-settings` 串：

| 字段 | 取值 | 说明 |
|---|---|---|
| `paper` | `A4` `A3` `A5` `A6` `B5` `Letter` `Legal` `Tabloid` `custom` | `custom` 时读 `paper_w` / `paper_h`（毫米），拼成 `paper=210x297mm` |
| `orientation` | `auto` `portrait` `landscape` | |
| `color` | `mono` `color` | 拼成 `monochrome` / `color` |
| `duplex` | `simplex` `duplexlong` `duplexshort` | |
| `scale` | `fit` `shrink` `noscale` | 适应页面 / 缩小到可打印 / 实际大小 |
| `copies` | 正整数 | 大于 1 才写入参数 |
| `pages` | 如 `1-3,5`，留空=全部 | 直接作为页范围参数 |
| `paperbin` | 如 `2`、`手动进纸` | 拼成 `bin=...` |
| `custom` | `[{"key":"odd","value":"","enabled":true}]` | 原样追加，`value` 空则只写 key |

例：`paper=A4,monochrome,duplexlong,fit,copies=2`

「需要几张纸」由 `paper_sheets()` 算：双面时 `ceil(页数/2)`，单面就是页数。

---

## 已知限制

- **能不能真双面 / 纸型对不对，取决于打印机驱动**。程序只保证把准确参数交给了打印引擎；打印机不支持自动双面、或驱动里有单独的纸盒设置，就得在 Windows 的「打印机属性」里配。出纸不符合预期时，先看驱动，再看方案。
- Word/Excel/PPT 依赖本机 WPS 或 Office 完成转 PDF。没装会报「文档转换失败」。
- 单文件 exe 每次启动要解包，首次打开约 2–4 秒；追求启动速度用目录版 spec。
- 目前只针对 Windows；界面用 tkinter 写的，理论上能跨平台跑，但打印链路（SumatraPDF 静默打印、驱动参数）是 Windows 专用。

---

## 第三方组件与许可

| 组件 | 用途 | 许可 |
|---|---|---|
| [SumatraPDF](https://www.sumatrapdfreader.org/) | 静默打印 PDF | AGPLv3，需自行下载，不随仓库分发 |
| [PyMuPDF](https://pymupdf.readthedocs.io/) | PDF 解析、转图、水印、旋转 | AGPLv3（或商业许可） |
| [pypdf](https://pypdf.readthedocs.io/) | 合并、拆分、加密、页数 | BSD-3-Clause |
| [tkinterdnd2](https://github.com/pmgagne/tkinterdnd2) | 文件拖放 | MIT |
| `web/xcpdf.html` | 内置信创 PDF 工具箱单文件版 | 由项目提供方授权使用，内含 pdf.js（Apache-2.0） |

> 注意：PyMuPDF 和 SumatraPDF 都是 AGPLv3。**如果要公开发布或商用分发，先确认这两个组件的许可要求**（商业场景可考虑 PyMuPDF 商业授权，或把 PDF 处理换成 pypdf + pdfium 之类的更宽松组合）。

---

## 用起来还缺什么

想加的功能可以直接在 issue 里提，比较常见的几个方向：快捷键批量打、打印前预览、按顾客文件夹自动归档、多台打印机分派、价目自动算钱。
