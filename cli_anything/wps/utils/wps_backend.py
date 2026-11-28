"""Office COM 后端 —— 通过 COM 自动化接口操控 WPS Office 或 Microsoft Office。

本模块是 CLI 与办公套件之间的桥梁。两套套件的对象模型几乎一致，差别只在
ProgID 和少数方法名，因此这里做一层后端抽象：

- 文档的创建、打开和保存
- 内容编辑（文字、表格、演示文稿）
- 格式导出（PDF、DOCX、XLSX、PPTX 等）

要求：Windows 系统 + WPS Office 或 Microsoft Office（已安装）+ pywin32

后端 ProgID:
  后端          writer              calc                impress
  WPS           KWPS.Application    KET.Application     KWPP.Application
  MS Office     Word.Application    Excel.Application   PowerPoint.Application

用环境变量 CLI_ANYTHING_OFFICE_BACKEND 选择：auto（默认）/ wps / office。
auto 按「WPS 优先，其次 MS Office」的顺序检查注册表里是否存在该 ProgID。
"""

import os
import sys
import time
import subprocess
from typing import Optional, Tuple

# COM 常量 —— 与 Microsoft Office 兼容
wdFormatDocumentDefault = 16      # .docx（默认）
wdFormatPDF = 17                  # .pdf
wdFormatTemplate = 1              # .dot
wdFormatText = 2                  # .txt
wdFormatTextLineBreaks = 3        # .txt（带换行）
wdFormatDOSText = 4               # .txt（DOS）
wdFormatDOSTextLineBreaks = 5     # .txt（DOS 带换行）
wdFormatRTF = 6                   # .rtf
wdFormatHTML = 8                  # .html（Office 2000+）
wdFormatWebArchive = 9            # .mhtml
wdFormatFilteredHTML = 10         # .html（过滤后）
wdFormatXML = 11                  # .xml
wdFormatDocument97 = 0            # .doc（97-2003）
wdFormatXMLDocument = 12          # .docx（XML）
wdFormatFlatXML = 19              # .xml（Flat OPC）
wdFormatOpenDocumentText = 23     # .odt
wdFormatXPS = 18                  # .xps

# Excel 格式常量
xlOpenXMLWorkbook = 51            # .xlsx
xlWorkbookDefault = 51            # .xlsx
xlCSV = 6                         # .csv
xlCSVUTF8 = 62                    # .csv（UTF-8）
xlCSVMSDOS = 24                   # .csv（MS-DOS）
xlHtml = 44                       # .html
xlTextPrinter = 36                # .prn
xlExcel9795 = 43                  # .xls（95）
xlWorkbookNormal = -4143          # .xls（97-2003）
xlPDF = 0                         # PDF

# PPT 格式常量（PpSaveAsFileType）
# 注意：1 是 ppSaveAsPresentation，在 PowerPoint 里得到的是 97-2003 的 .ppt，
# 而且会把后缀写成 "<名字>.pptx.ppt"。真正的 Open XML 演示文稿是 24。
ppSaveAsPresentation = 1          # .ppt（97-2003 兼容）
ppSaveAsOpenXMLPresentation = 24  # .pptx（唯一的 Open XML 演示文稿值）
ppSaveAsOpenXMLShow = 28          # .ppsx
ppSaveAsPowerPoint7 = 2           # .ppt（95）
ppSaveAsPowerPoint4 = 3           # .ppt（4.0）
ppSaveAsPowerPoint3 = 4           # .ppt（3.0）
ppSaveAsPDF = 32                  # .pdf
ppSaveAsHTML = 12                 # .html

# COM ProgID 表：按后端 + 文档类型索引
PROGID_TABLE = {
    "wps": {
        "writer": "KWPS.Application",
        "calc": "KET.Application",
        "impress": "KWPP.Application",
    },
    "office": {
        "writer": "Word.Application",
        "calc": "Excel.Application",
        "impress": "PowerPoint.Application",
    },
}

# 文档类型别名
DOC_TYPE_ALIASES = {
    "writer": "writer", "wps": "writer", "word": "writer", "doc": "writer",
    "calc": "calc", "et": "calc", "excel": "calc", "xls": "calc",
    "impress": "impress", "wpp": "impress", "ppt": "impress",
    "powerpoint": "impress",
}

# 兼容旧代码：默认后端的扁平映射，运行时由 active_progid_map() 计算
PROGID_MAP = {
    "writer": "KWPS.Application",
    "wps": "KWPS.Application",
    "calc": "KET.Application",
    "et": "KET.Application",
    "impress": "KWPP.Application",
    "wpp": "KWPP.Application",
}

# 后端偏好：auto / wps / office
BACKEND_ENV = "CLI_ANYTHING_OFFICE_BACKEND"

# 各后端的进程名，用于清理残留
BACKEND_PROCESSES = {
    "wps": ["wps.exe", "et.exe", "wpp.exe", "wpscloudsvr.exe"],
    "office": ["WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE"],
}

# WPS 可执行文件搜索路径
WPS_PATHS = [
    os.path.join(os.environ.get("LOCALAPPDATA", ""),
                 r"Kingsoft\WPS Office"),
    os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
                 r"Kingsoft\WPS Office"),
    os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"),
                 r"Kingsoft\WPS Office"),
    r"C:\Program Files (x86)\Kingsoft\WPS Office",
    r"C:\Program Files\Kingsoft\WPS Office",
]

# 格式映射表
FORMAT_SAVEAS_MAP = {
    "writer": {
        "docx": wdFormatDocumentDefault,
        "doc": wdFormatDocument97,
        "pdf": wdFormatPDF,
        "txt": wdFormatDOSTextLineBreaks,
        "html": wdFormatFilteredHTML,
        "rtf": wdFormatRTF,
        "xml": wdFormatXMLDocument,
        "odt": wdFormatOpenDocumentText,
        "xps": wdFormatXPS,
    },
    "calc": {
        "xlsx": xlOpenXMLWorkbook,
        "xls": xlWorkbookNormal,
        "csv": xlCSVUTF8,
        "html": xlHtml,
        "pdf": xlPDF,
    },
    "impress": {
        "pptx": ppSaveAsOpenXMLPresentation,
        "ppt": ppSaveAsPowerPoint7,
        "pdf": ppSaveAsPDF,
        "html": ppSaveAsHTML,
    },
}


def _normalize_doc_type(app_type: str) -> str:
    """把 "writer"/"word"/"wps"/"calc"/"et"/"impress"/"wpp" 归一为三种文档类型。"""
    doc_type = DOC_TYPE_ALIASES.get(str(app_type).lower())
    if not doc_type:
        raise ValueError(
            f"不支持的文档类型: {app_type}。有效值: "
            f"{', '.join(sorted(DOC_TYPE_ALIASES.keys()))}"
        )
    return doc_type


def progid_registered(progid: str) -> bool:
    """检查 COM ProgID 是否注册（即对应套件是否装在本机）。

    失败一律视为「未注册」：这只是探测，不应该因为注册表读取异常而中断。
    """
    try:
        import winreg
    except ImportError:
        return False
    for root in (winreg.HKEY_CLASSES_ROOT,):
        try:
            with winreg.OpenKey(root, progid + r"\CLSID"):
                return True
        except OSError:
            continue
    return False


def backend_available(backend: str) -> bool:
    """判断某个后端的三件套是否至少有一个注册可用。"""
    table = PROGID_TABLE.get(backend)
    if not table:
        return False
    return any(progid_registered(progid) for progid in table.values())


def resolve_backend(app_type: str = "writer", preferred: str = None) -> str:
    """决定这次调用使用哪个后端。

    顺序：显式参数 > CLI_ANYTHING_OFFICE_BACKEND 环境变量 > auto。
    auto 下优先 WPS，其次 MS Office；两者都没有时返回 wps，
    让后续 Dispatch 抛出带清晰信息的 RuntimeError。

    Args:
        app_type: 文档类型，用于判断该类型对应的 ProgID 是否可用
        preferred: 调用方显式指定的后端名，可为 None

    Returns:
        "wps" 或 "office"
    """
    doc_type = _normalize_doc_type(app_type)

    choice = (preferred or os.environ.get(BACKEND_ENV) or "auto").strip().lower()
    if choice in ("wps", "office"):
        return choice
    if choice not in ("auto", ""):
        raise ValueError(
            f"无效的 {BACKEND_ENV}={choice}。有效值: auto / wps / office"
        )

    # auto：先看本类型 ProgID 精确匹配，再看整体可用性
    for backend in ("wps", "office"):
        if progid_registered(PROGID_TABLE[backend][doc_type]):
            return backend
    for backend in ("wps", "office"):
        if backend_available(backend):
            return backend
    return "wps"


def active_backend(app_type: str = "writer") -> str:
    """当前生效的后端名（wps / office）。"""
    return resolve_backend(app_type)


def active_progid_map(app_type: str = "writer") -> dict:
    """当前后端下「文档类型 -> ProgID」的映射，含别名，保持旧接口形状。"""
    backend = resolve_backend(app_type)
    table = PROGID_TABLE[backend]
    mapping = {}
    for alias, doc_type in DOC_TYPE_ALIASES.items():
        mapping[alias] = table[doc_type]
    return mapping


def find_wps_executable() -> str:
    """查找 WPS 可执行文件路径。

    遍历已知安装目录，返回最新版本 wps.exe 路径；找不到时返回 "wps.exe"。
    本函数只用于 WPS 后端，MS Office 后端不依赖它。
    """
    candidates = []
    for base in WPS_PATHS:
        if not os.path.isdir(base):
            continue
        for item in os.listdir(base):
            item_path = os.path.join(base, item)
            if not os.path.isdir(item_path):
                continue
            wps_exe = os.path.join(item_path, "office6", "wps.exe")
            if os.path.isfile(wps_exe):
                candidates.append(wps_exe)

    if candidates:
        candidates.sort(reverse=True)
        return candidates[0]

    # 搜索 PATH
    for name in ("wps.exe", "wps"):
        import shutil
        path = shutil.which(name)
        if path:
            return path

    return "wps.exe"


def find_wps(app_type: str = "writer", backend: str = None):
    """获取办公套件的 COM Application 对象。

    后端由 resolve_backend 决定（auto 时 WPS 优先、MS Office 兜底），
    也可以用 backend 参数或 CLI_ANYTHING_OFFICE_BACKEND 环境变量强制指定。
    函数名保留为 find_wps 以兼容既有调用点。

    Args:
        app_type: 文档类型 —— "writer" / "calc" / "impress"（含别名）
        backend: 可选，"wps" 或 "office"；None 表示按环境自动决定

    Returns:
        win32com COM Dispatch 对象

    Raises:
        RuntimeError: 无法创建 COM 对象（对应套件未安装或未注册）
        ValueError: 不支持的文档类型或后端名
    """
    doc_type = _normalize_doc_type(app_type)
    chosen = resolve_backend(doc_type, preferred=backend)
    progid = PROGID_TABLE[chosen][doc_type]

    try:
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        # DispatchEx 每次都新建独立进程实例；Dispatch 会附着到已在运行的实例，
        # 而那个实例可能正处在退出过程中（上一次导出刚 Quit），
        # 此时拿到的代理对象会丢失类型信息，表现为 "<unknown>.Add" 这类 AttributeError。
        app = win32com.client.DispatchEx(progid)
        return app
    except ImportError:
        raise RuntimeError(
            "缺少 pywin32 库。请运行: pip install pywin32"
        )
    except Exception as e:
        suites = "WPS Office 或 Microsoft Office"
        raise RuntimeError(
            f"无法创建 {doc_type} COM 对象 ({progid})。"
            f"请确认 {suites} 已正确安装，且该后端已注册。"
            f"当前后端: {chosen}（可用 {BACKEND_ENV}=wps|office 强制指定）。"
            f"错误: {e}"
        )


def get_version(app=None) -> str:
    """获取当前后端的版本号。

    Args:
        app: COM Application 对象（可选，如未提供则创建临时对象）

    Returns:
        版本号字符串（如 "12.0" / "16.0"）
    """
    if app is None:
        app = find_wps("writer")
        try:
            return app.Version
        finally:
            quit_app(app)
    return app.Version


def create_document(app, doc_type: str = "writer"):
    """在办公套件中创建新文档。

    Args:
        app: COM Application 对象（WPS 或 MS Office 均可）
        doc_type: 文档类型 —— "writer" / "calc" / "impress"（含别名）

    Returns:
        COM Document 对象
    """
    kind = _normalize_doc_type(doc_type)
    if kind == "writer":
        return app.Documents.Add()
    if kind == "calc":
        return app.Workbooks.Add()
    return app.Presentations.Add()


def open_document(app, path: str):
    """打开现有文档。

    Args:
        app: COM Application 对象（WPS 或 MS Office 均可）
        path: 文件路径

    Returns:
        COM Document 对象
    """
    abs_path = os.path.abspath(path)
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"文件不存在: {abs_path}")

    ext = os.path.splitext(abs_path)[1].lower()
    if ext in (".doc", ".docx", ".wps", ".wpt", ".rtf", ".txt", ".dot", ".dotx"):
        return app.Documents.Open(abs_path)
    elif ext in (".xls", ".xlsx", ".et", ".csv", ".xlt", ".xltx"):
        return app.Workbooks.Open(abs_path)
    elif ext in (".ppt", ".pptx", ".dps", ".dpt", ".pot", ".potx"):
        return app.Presentations.Open(abs_path)
    else:
        raise ValueError(f"不支持的文件格式: {ext}")


def save_as(doc, path: str, doc_type: str = "writer", format_name: str = None):
    """另存为指定格式。

    Args:
        doc: COM Document 对象
        path: 输出路径
        doc_type: 文档类型
        format_name: 格式名称（docx/pdf/xlsx/pptx/csv 等），
                     为 None 时根据扩展名自动判断

    Returns:
        保存的绝对路径
    """
    abs_path = os.path.abspath(path)
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)

    kind = _normalize_doc_type(doc_type)

    if format_name is None:
        ext = os.path.splitext(abs_path)[1].lower().lstrip(".")
        format_name = ext

    formats = FORMAT_SAVEAS_MAP.get(kind, {})
    fmt_const = formats.get(format_name)

    # 方法名按套件区分：Word 文档有 SaveAs2，Excel 工作簿只有 SaveAs，
    # PowerPoint 演示文稿只有 SaveAs。这里按类型分发，避免 AttributeError。
    if kind == "writer":
        def do_save(path, fmt):
            if fmt is None:
                doc.SaveAs2(path)
            else:
                doc.SaveAs2(path, FileFormat=fmt)
    else:
        def do_save(path, fmt):
            if fmt is None:
                doc.SaveAs(path)
            else:
                doc.SaveAs(path, fmt)

    if fmt_const is None:
        # 格式不在映射表中，尝试直接保存
        do_save(abs_path, None)
        return abs_path

    do_save(abs_path, fmt_const)
    return abs_path


def export_pdf(doc, output_path: str, doc_type: str = "writer"):
    """导出为 PDF。

    Writer 用 ExportAsFixedFormat，Calc 用 ExportAsFixedFormat(0, path)，
    Impress 用 SaveAs(..., 32)。两套套件在这些调用上行为一致。

    Args:
        doc: COM Document 对象
        output_path: 输出 PDF 路径
        doc_type: 文档类型

    Returns:
        输出的绝对路径
    """
    abs_path = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)

    kind = _normalize_doc_type(doc_type)

    if kind == "impress":
        doc.SaveAs(abs_path, ppSaveAsPDF)
    elif kind == "calc":
        doc.ExportAsFixedFormat(0, abs_path)  # 0 = xlTypePDF
    else:
        doc.ExportAsFixedFormat(OutputFileName=abs_path, ExportFormat=17)  # 17 = wdFormatPDF
    return abs_path


def close_document(doc, save: bool = False):
    """关闭文档。

    必须显式传入「是否保存」：不带参数的 Close() 会让 Word 在文档有未保存
    修改时弹出模态对话框，而 Visible=False 时该对话框不可见，
    调用方会永久挂起。

    Args:
        doc: COM Document / Workbook / Presentation 对象
        save: 是否在关闭前保存
    """
    # wdDoNotSaveChanges = 0, wdSaveChanges = -1（Word）
    # xlDoNotSaveChanges = False, xlSaveChanges = True（Excel）
    # ppDoNotSaveChanges = 1, ppSaveChanges = -1（PowerPoint）
    attempts = []
    if save:
        try:
            doc.Save()
        except Exception:
            pass
        attempts = [(-1,), (True,), ()]
    else:
        attempts = [(0,), (False,), (1,), ()]

    for args in attempts:
        try:
            doc.Close(*args)
            return
        except Exception:
            continue

    # 所有形式都失败时不再抛错：文档可能已经被套件自行关闭


def quit_app(app, force: bool = False):
    """退出办公套件应用程序。

    PowerPoint 的 Application 对象没有 Quit 方法（进程随演示文稿关闭自然退出），
    因此这里对「属性不存在」的失败保持静默。

    Args:
        app: COM Application 对象
        force: 是否强制退出（不提示保存）
    """
    try:
        if force:
            app.DisplayAlerts = False
    except Exception:
        pass

    for method in ("Quit", "quit"):
        try:
            getattr(app, method)()
            return
        except AttributeError:
            continue  # 该套件没有此方法，尝试下一个
        except Exception:
            return  # 已退出或不接受调用，视为完成


def kill_all_wps_processes(backend: str = None):
    """终止办公套件残留进程（用于清理被占用的文件锁）。

    Args:
        backend: "wps" / "office"；None 表示按当前自动探测结果清理，
                 传 "all" 则两套都清。
    """
    if backend == "all":
        names = BACKEND_PROCESSES["wps"] + BACKEND_PROCESSES["office"]
    elif backend in BACKEND_PROCESSES:
        names = BACKEND_PROCESSES[backend]
    else:
        try:
            names = BACKEND_PROCESSES[resolve_backend("writer")]
        except ValueError:
            names = BACKEND_PROCESSES["wps"]

    for name in names:
        try:
            subprocess.run(
                ["taskkill", "/F", "/IM", name, "/T"],
                capture_output=True, text=True,
            )
        except Exception:
            pass


def is_wps_running(backend: str = None) -> bool:
    """检查办公套件进程是否在运行。

    Args:
        backend: "wps" / "office"；None 表示按当前自动探测结果检查。
    """
    if backend in BACKEND_PROCESSES:
        names = BACKEND_PROCESSES[backend]
    else:
        try:
            names = BACKEND_PROCESSES[resolve_backend("writer")]
        except ValueError:
            names = BACKEND_PROCESSES["wps"]

    try:
        result = subprocess.run(
            ["tasklist"],
            capture_output=True, text=True,
        )
        stdout = result.stdout.lower()
        return any(name.lower() in stdout for name in names)
    except Exception:
        return False


def get_doc_type_from_ext(path: str) -> str:
    """根据文件扩展名判断文档类型。

    Returns:
        "writer" / "calc" / "impress"
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in (".doc", ".docx", ".wps", ".rtf", ".txt", ".odt"):
        return "writer"
    elif ext in (".xls", ".xlsx", ".et", ".csv"):
        return "calc"
    elif ext in (".ppt", ".pptx", ".dps"):
        return "impress"
    return "writer"


def read_document_content(doc, doc_type: str = "writer") -> str:
    """读取文档全部文字内容。

    Args:
        doc: COM Document 对象
        doc_type: 文档类型

    Returns:
        文档的全部文字内容
    """
    if doc_type == "writer":
        return doc.Content.Text
    elif doc_type == "calc":
        # 读取所有工作表的全部已使用范围
        texts = []
        for ws in doc.Worksheets:
            try:
                used = ws.UsedRange
                texts.append(str(used.Value))
            except Exception:
                pass
        return "\n".join(texts)
    elif doc_type == "impress":
        texts = []
        for slide in doc.Slides:
            for shape in slide.Shapes:
                if hasattr(shape, "TextFrame") and shape.TextFrame.HasText:
                    texts.append(shape.TextFrame.TextRange.Text)
        return "\n".join(texts)
    return ""


def get_document_properties(doc) -> dict:
    """提取文档属性。

    Returns:
        包含文档基本属性的字典
    """
    info = {}
    try:
        info["name"] = doc.Name
    except Exception:
        pass
    try:
        info["path"] = doc.FullName
    except Exception:
        pass
    try:
        info["saved"] = doc.Saved
    except Exception:
        pass
    return info
