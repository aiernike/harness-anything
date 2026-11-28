# -*- coding: utf-8 -*-
"""Illustrator export operations.

实现说明
--------
Illustrator 的 COM 对象模型对 `Document.Export(path, type, options)` 支持很不完整：
它的 type 不是一组稳定的整数枚举，且 options 必须是真正的 COM 选项对象，
传空字典会直接 Illegal Argument。这里统一走 JSX（`app.DoJavaScript`），
它才是 Illustrator 官方可靠、跨版本一致的导出入口。
"""

import os

# 各格式的 JSX 导出类型常量与选项构造语句。
#
# 重要：哪些格式能用 exportFile、哪些只能用 saveAs，是 Illustrator 定死的，
# 不能互换（实测 2022 / 26.3.1）：
#   exportFile 接受 ExportType.*：PNG24 / JPEG / SVG / TIFF
#   saveAs     接受 SaveOptions.*：PDF / EPS
# 两次踩过坑：TIFF 走 saveAs 报 Error 1220，EPS 走 exportFile 报 Error 1320。
_JSX_EXPORT = {
    "PNG": ("ExportType.PNG24", "new ExportOptionsPNG24()"),
    "JPG": ("ExportType.JPEG", "new ExportOptionsJPEG()"),
    "SVG": ("ExportType.SVG", "new ExportOptionsSVG()"),
    "TIFF": ("ExportType.TIFF", "new ExportOptionsTIFF()"),
}

# PDF/EPS 走 saveAs：JSX 的 saveAs(file, options) 第二个参数就是选项对象，
# 不需要（也不接受）额外的枚举值。
_JSX_SAVEAS = {
    "PDF": "new PDFSaveOptions()",
    "EPS": "new EPSSaveOptions()",
}

# SVG 的默认值会灾难性放大文件：Illustrator 默认 fontType=SVGFONT 且
# fontSubsetting=ALLGLYPHS，只要文档里有文字就把整套字体内嵌进 SVG。
# 实测一个 3 图形 + 1 行文字的文档：默认 49,030,108 B（49 MB）；
# fontSubsetting=GLYPHSUSED 后 4,225 B；fontType=OUTLINEFONT 后 5,412 B。
# 这里默认按「只嵌入用到的字形」处理，需要保留可编辑文字时通过 options 覆盖。
_SVG_SAFE_DEFAULTS = {
    "fontSubsetting": "SVGFontSubsetting.GLYPHSUSED",
    "coordinatePrecision": "3",
}


def _jsx_path(path: str) -> str:
    """JSX 字符串里的 Windows 路径必须用正斜杠。"""
    return path.replace("\\", "/").replace('"', '\\"')


def export_as(app, output_path: str, file_type: str = "PNG",
              options: dict = None) -> dict:
    """Export the active document to various formats.

    Args:
        app: Illustrator COM application
        output_path: Full output file path
        file_type: One of "PNG", "JPG", "SVG", "PDF", "TIFF", "EPS"
        options: Extra JSX option assignments, e.g. {"artBoardClipping": "true"}

    Returns:
        dict with output / format / size_bytes
    """
    file_type = file_type.upper()
    known = set(_JSX_EXPORT) | set(_JSX_SAVEAS)
    if file_type not in known:
        raise ValueError(
            f"Unsupported export format: {file_type}. "
            f"Choose from {sorted(known)}"
        )

    abs_path = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(abs_path) or ".", exist_ok=True)

    export_type, opts_ctor = _JSX_EXPORT.get(file_type, (None, None))
    extra = "".join(f"opts.{k} = {v};" for k, v in (options or {}).items())

    if file_type in _JSX_SAVEAS:
        save_ctor = _JSX_SAVEAS[file_type]
        js = f"""
        var doc = app.activeDocument;
        var opts = {save_ctor};
        {extra}
        doc.saveAs(new File("{_jsx_path(abs_path)}"), opts);
        """
    else:
        # SVG 先套安全默认值，再用调用方给的 options 覆盖
        safe = ""
        if file_type == "SVG":
            safe = "".join(f"opts.{k} = {v};" for k, v in _SVG_SAFE_DEFAULTS.items())
        js = f"""
        var doc = app.activeDocument;
        var opts = {opts_ctor};
        try {{ opts.artBoardClipping = true; }} catch (e) {{}}
        {safe}
        {extra}
        doc.exportFile(new File("{_jsx_path(abs_path)}"), {export_type}, opts);
        """

    app.DoJavaScript(js)

    if not os.path.exists(abs_path):
        raise RuntimeError(f"Export produced no file: {abs_path}")

    return {
        "output": abs_path,
        "format": file_type,
        "size_bytes": os.path.getsize(abs_path),
    }


def save_as_ai(app, output_path: str) -> dict:
    """Save as .ai file."""
    abs_path = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(abs_path) or ".", exist_ok=True)
    js = f"""
    var doc = app.activeDocument;
    doc.saveAs(new File("{_jsx_path(abs_path)}"));
    """
    app.DoJavaScript(js)
    return {
        "output": abs_path,
        "format": "AI",
        "size_bytes": os.path.getsize(abs_path) if os.path.exists(abs_path) else 0,
    }


def export_artboards(app, output_dir: str, file_type: str = "PNG") -> list[dict]:
    """Export each artboard as a separate file."""
    results = []
    doc = app.ActiveDocument
    name_base = os.path.splitext(doc.Name)[0] if doc.Name else "artboard"
    os.makedirs(output_dir, exist_ok=True)

    for i in range(1, doc.Artboards.Count + 1):
        doc.Artboards[i].Active = True
        output_path = os.path.join(
            output_dir, f"{name_base}_artboard_{i}.{file_type.lower()}"
        )
        results.append(export_as(app, output_path, file_type))

    return results
