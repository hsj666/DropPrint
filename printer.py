# -*- coding: utf-8 -*-
"""打印引擎：SumatraPDF 静默打印 + Office/WPS 转 PDF + 页数统计。"""
import math
import os
import subprocess
import tempfile
import threading
import time

from winutil import (
    CREATE_NO_WINDOW,
    app_dir,
    default_printer,
    is_windows,
    resource_path,
    run_ps,
)

OFFICE_EXT = {
    ".doc", ".docx", ".docm", ".rtf",
    ".xls", ".xlsx", ".xlsm", ".csv",
    ".ppt", ".pptx", ".pps", ".ppsx",
}
IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
PDF_EXT = {".pdf"}
TEXT_EXT = {".txt", ".md", ".log"}
SUMATRA_EXT = OFFICE_EXT | IMAGE_EXT | PDF_EXT | TEXT_EXT | {".epub", ".cbz", ".djvu", ".xps"}

CANDIDATE_SUMATRA = [
    r"C:\Program Files\SumatraPDF\SumatraPDF.exe",
    r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe",
    r"C:\Program Files\DropPrint\SumatraPDF.exe",
]


# ---------------------------------------------------------------- 引擎定位
def find_sumatra(config=None) -> str:
    if config:
        p = config.data.get("sumatra_path") or ""
        if p and os.path.isfile(p):
            return p
    for rel in ("engine/SumatraPDF.exe", "SumatraPDF.exe", "engine/sumatrapdf.exe"):
        p = resource_path(rel)
        if os.path.isfile(p):
            return p
    p = os.path.join(app_dir(), "engine", "SumatraPDF.exe")
    if os.path.isfile(p):
        return p
    for p in CANDIDATE_SUMATRA:
        if os.path.isfile(p):
            return p
    return ""


# ---------------------------------------------------------------- 设置串
def build_print_settings(preset: dict) -> str:
    """把方案翻译成 SumatraPDF 的 -print-settings 串。"""
    parts = []

    # 纸张
    paper = preset.get("paper", "A4")
    if paper == "custom":
        w = preset.get("paper_w") or 210
        h = preset.get("paper_h") or 297
        parts.append(f"paper={w}x{h}mm")
    else:
        parts.append(f"paper={paper}")

    # 方向
    orient = preset.get("orientation", "auto")
    if orient == "landscape":
        parts.append("landscape")
    elif orient == "portrait":
        parts.append("portrait")

    # 彩色 / 黑白
    parts.append("color" if preset.get("color") == "color" else "monochrome")

    # 单双面
    duplex = preset.get("duplex", "simplex")
    if duplex in ("duplex", "duplexlong"):
        parts.append("duplexlong")
    elif duplex == "duplexshort":
        parts.append("duplexshort")
    else:
        parts.append("simplex")

    # 缩放
    scale = preset.get("scale", "fit")
    if scale == "noscale":
        parts.append("noscale")
    elif scale == "shrink":
        parts.append("shrink")
    else:
        parts.append("fit")

    # 份数
    try:
        copies = int(preset.get("copies", 1) or 1)
    except (TypeError, ValueError):
        copies = 1
    if copies > 1:
        parts.append(f"copies={copies}")

    # 页码范围
    pages = (preset.get("pages") or "").strip()
    if pages and pages.lower() not in ("all", "全部"):
        parts.append(pages)

    # 纸盒
    binv = (preset.get("paperbin") or "").strip()
    if binv:
        parts.append(f"bin={binv}")

    # 自定义参数（用户自己加的，原样透传）
    for item in preset.get("custom", []):
        if not item.get("enabled", True):
            continue
        key = (item.get("key") or "").strip()
        val = str(item.get("value") or "").strip()
        if not key:
            continue
        parts.append(f"{key}={val}" if val else key)

    return ",".join(parts)


def paper_sheets(pages: int, preset: dict) -> int:
    """需要多少张纸（双面折半）。"""
    if pages <= 0:
        return 0
    if preset.get("duplex", "simplex") in ("duplex", "duplexlong", "duplexshort"):
        return math.ceil(pages / 2)
    return pages


# ---------------------------------------------------------------- 页数
def count_pages(path: str) -> int:
    ext = os.path.splitext(path)[1].lower()
    if ext in PDF_EXT:
        return count_pdf_pages(path)
    if ext in IMAGE_EXT:
        return 1
    if ext in TEXT_EXT:
        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                lines = sum(1 for _ in f)
            return max(1, math.ceil(lines / 50))
        except Exception:  # noqa: BLE001
            return 1
    return 1


def count_pdf_pages(path: str) -> int:
    try:
        from pypdf import PdfReader

        r = PdfReader(path)
        if r.is_encrypted:
            try:
                r.decrypt("")
            except Exception:  # noqa: BLE001
                pass
        return len(r.pages)
    except Exception:  # noqa: BLE001
        pass
    try:
        import fitz  # PyMuPDF

        with fitz.open(path) as d:
            return d.page_count
    except Exception:  # noqa: BLE001
        return 0


# ---------------------------------------------------------------- Office 转 PDF
OFFICE_PS = r"""
$ErrorActionPreference = 'Stop'
$src = '{SRC}'
$out = '{OUT}'
$ext = [System.IO.Path]::GetExtension($src).ToLower()
$app = $null
try {{
  if ($ext -match '^\.(docx?|docm|rtf)$') {{
      $app = New-Object -ComObject Word.Application
      $app.Visible = $false
      $app.DisplayAlerts = 0
      $doc = $app.Documents.Open($src, $false, $true)
      $doc.SaveAs([ref]$out, [ref]17)
      $doc.Close($false)
  }} elseif ($ext -match '^\.(xlsx?|xlsm|csv)$') {{
      $app = New-Object -ComObject Excel.Application
      $app.Visible = $false
      $app.DisplayAlerts = $false
      $wb = $app.Workbooks.Open($src, 0, $true)
      $wb.ExportAsFixedFormat(0, $out)
      $wb.Close($false)
  }} elseif ($ext -match '^\.(pptx?|ppsx?)$') {{
      $app = New-Object -ComObject PowerPoint.Application
      $pres = $app.Presentations.Open($src, $true, $false, $false)
      $pres.SaveAs($out, 32)
      $pres.Close()
  }} else {{
      Write-Error 'unsupported'
      exit 2
  }}
  exit 0
}} catch {{
  Write-Error $_.Exception.Message
  exit 1
}} finally {{
  if ($app -ne $null) {{ try {{ $app.Quit() }} catch {{}} }}
}}
"""


def convert_office_to_pdf(path: str, timeout: int = 180):
    """用本机 WPS / Office 把文档转成 PDF，返回 (ok, pdf_path, err)。"""
    if not is_windows():
        return False, "", "非 Windows 环境"
    out_dir = tempfile.mkdtemp(prefix="dropprint_")
    base = os.path.splitext(os.path.basename(path))[0]
    out = os.path.join(out_dir, base + ".pdf")
    script = OFFICE_PS.format(
        SRC=path.replace("'", "''"), OUT=out.replace("'", "''")
    )
    code, _o, err = run_ps(script, timeout=timeout)
    if os.path.isfile(out) and os.path.getsize(out) > 0:
        return True, out, ""
    return False, "", (err or "转换失败，请确认已安装 WPS 或 Office").strip()


# ---------------------------------------------------------------- 打印执行
class PrintResult:
    def __init__(self, ok, msg="", pages=0, sheets=0, target=""):
        self.ok = ok
        self.msg = msg
        self.pages = pages
        self.sheets = sheets
        self.target = target

    def __repr__(self):
        return f"<PrintResult ok={self.ok} pages={self.pages} {self.msg}>"


def send_to_printer(
    file_path: str,
    preset: dict,
    sumatra: str,
    wait: bool = True,
    timeout: int = 300,
) -> PrintResult:
    """把单个文件交给打印引擎。"""
    if not os.path.isfile(file_path):
        return PrintResult(False, "文件不存在")

    ext = os.path.splitext(file_path)[1].lower()
    work_file = file_path
    temp_pdf = False
    pages = 0

    # Office 文档先转 PDF
    if ext in OFFICE_EXT:
        ok, pdf, err = convert_office_to_pdf(file_path)
        if not ok:
            return PrintResult(
                False,
                "文档转换失败（需要电脑上装 WPS 或 Office）：" + err[:120],
            )
        work_file = pdf
        temp_pdf = True
        pages = count_pdf_pages(pdf)
    else:
        pages = count_pages(work_file)

    sheets = paper_sheets(pages, preset) if pages else 0

    if not sumatra:
        return PrintResult(False, "没有找到打印引擎 SumatraPDF.exe")

    settings = build_print_settings(preset)
    printer = (preset.get("printer") or "").strip()

    cmd = [sumatra]
    if printer:
        cmd += ["-print-to", printer]
    else:
        cmd.append("-print-to-default")
    if settings:
        cmd += ["-print-settings", settings]
    cmd += ["-silent", "-exit-when-done", work_file]

    try:
        if wait:
            p = subprocess.run(
                cmd,
                capture_output=True,
                timeout=timeout,
                creationflags=CREATE_NO_WINDOW if is_windows() else 0,
            )
            if p.returncode != 0:
                err = (p.stderr or b"").decode("utf-8", "replace").strip()
                # SumatraPDF 打印成功时有时也返回非 0，按无输出算成功
                if err and "error" in err.lower():
                    return PrintResult(False, "打印引擎报错：" + err[:160], pages, sheets)
        else:
            subprocess.Popen(
                cmd,
                creationflags=CREATE_NO_WINDOW if is_windows() else 0,
            )
        return PrintResult(True, "已发送到打印机", pages, sheets, printer)
    except subprocess.TimeoutExpired:
        return PrintResult(True, "已发送（等待超时，任务可能仍在打印）", pages, sheets)
    except Exception as e:  # noqa: BLE001
        return PrintResult(False, f"调用打印引擎失败：{e}", pages, sheets)
    finally:
        if temp_pdf:
            def _clean():
                time.sleep(8)
                try:
                    os.remove(work_file)
                    os.rmdir(os.path.dirname(work_file))
                except Exception:  # noqa: BLE001
                    pass

            threading.Thread(target=_clean, daemon=True).start()


def fallback_shell_print(file_path: str) -> PrintResult:
    """没有 SumatraPDF 时的兜底：交给系统默认「打印」动作。"""
    if not is_windows():
        return PrintResult(False, "非 Windows 环境")
    safe = file_path.replace("'", "''")
    ps = f"Start-Process -FilePath '{safe}' -Verb Print"
    code, _o, err = run_ps(ps, timeout=60)
    if code == 0:
        return PrintResult(True, "已交给系统打印")
    return PrintResult(False, "系统打印失败：" + (err or "")[:120])


class PrintQueue:
    """后台串行打印队列，界面不卡。"""

    def __init__(self):
        self._jobs = []
        self._lock = threading.Lock()
        self._worker = None

    def add(self, file_path, preset, sumatra, on_done):
        with self._lock:
            self._jobs.append((file_path, dict(preset), sumatra, on_done))
            if self._worker is None or not self._worker.is_alive():
                self._worker = threading.Thread(target=self._run, daemon=True)
                self._worker.start()

    def _run(self):
        while True:
            with self._lock:
                if not self._jobs:
                    return
                path, preset, sumatra, on_done = self._jobs.pop(0)
            res = send_to_printer(path, preset, sumatra)
            try:
                on_done(path, res)
            except Exception:  # noqa: BLE001
                pass
