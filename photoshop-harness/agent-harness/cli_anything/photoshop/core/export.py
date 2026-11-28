# -*- coding: utf-8 -*-
"""导出模块 —— 将 PSD 导出为 PNG、JPEG、BMP、GIF、TIFF、PDF。

实现说明
--------
旧实现走 `doc.Export(path, 2, ExportOptionsSaveForWeb)`，并假定
`Format` 枚举是 png=2 / jpg=1。在 Photoshop 2022（23.x）上实测：
SaveForWeb 的 Format 是 `PNGSaveType` 之外的另一套枚举，写 1/2 得到的都是
GIF 内容，只是文件名后缀是 .png/.jpg —— 用文件头判断就能看到 `GIF89a`。

因此这里改为 `doc.SaveAs(path, <Format>SaveOptions, True)`，每条路径都由
对应的选项对象决定编码，导出的字节与实际格式一致。
"""
import os

import win32com.client

from ..utils.com_bridge import get_bridge


# 各格式的选项对象 ProgID
OPTION_PROGIDS = {
    "png": "Photoshop.PNGSaveOptions",
    "jpg": "Photoshop.JPEGSaveOptions",
    "gif": "Photoshop.GIFSaveOptions",
    "bmp": "Photoshop.BMPSaveOptions",
    "tiff": "Photoshop.TiffSaveOptions",
    "pdf": "Photoshop.PDFSaveOptions",
}

# 扩展名归一
EXT_ALIASES = {
    "jpeg": "jpg",
    "tif": "tiff",
}


def export(path: str, fmt: str = None, quality: int = 90,
           width: int = None, height: int = None) -> dict:
    """导出文档为指定格式。

    Args:
        path: 输出路径（扩展名会用于推断格式）
        fmt: 显式格式名，为空时按 path 的扩展名推断
        quality: JPEG 质量 0-100（仅 jpg 生效）
        width / height: 目标像素尺寸，给出时会先复制文档再缩放，
                        原文档保持不变

    Returns:
        含 exported / format / size_bytes / status 的字典
    """
    bridge = get_bridge()
    doc = bridge.require_document()

    abs_path = os.path.abspath(path)
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)

    ext = (fmt or os.path.splitext(abs_path)[1]).lstrip(".").lower()
    ext = EXT_ALIASES.get(ext, ext)
    if ext not in OPTION_PROGIDS:
        raise ValueError(
            f"不支持的导出格式: {ext}，可选: {sorted(OPTION_PROGIDS)}"
        )

    source_doc = doc
    temp_doc = None
    if width or height:
        w = width or int(doc.Width)
        h = height or int(doc.Height)
        temp_doc = doc.Duplicate()
        temp_doc.ResizeImage(w, h, doc.Resolution)
        source_doc = temp_doc

    try:
        _save_as_format(source_doc, abs_path, ext, quality)
    finally:
        if temp_doc is not None:
            try:
                temp_doc.Close(3)  # psDoNotSaveChanges
            except Exception:
                pass

    file_size = os.path.getsize(abs_path) if os.path.exists(abs_path) else 0
    if not file_size:
        raise RuntimeError(f"导出未产生文件: {abs_path}")

    return {
        "exported": abs_path,
        "format": ext.upper(),
        "size_bytes": file_size,
        "status": "ok",
    }


def _save_as_format(doc, path: str, ext: str, quality: int) -> None:
    """用 SaveAs + 对应格式的选项对象写出文件。"""
    options = win32com.client.Dispatch(OPTION_PROGIDS[ext])

    if ext == "jpg":
        # JPEGSaveOptions.Quality 取值 0-12，界面上的 0-100 需要折算
        options.Quality = max(0, min(12, round(quality / 100 * 12)))
    elif ext == "png":
        # 保留透明通道，除非文档本身没有 alpha
        try:
            options.Transparency = True
        except Exception:
            pass
        try:
            options.Interlaced = False
        except Exception:
            pass

    doc.SaveAs(path, options, True)


def save_as_jpeg(path: str, quality: int = 90) -> dict:
    """保存为 JPEG 格式。"""
    return export(path, "jpg", quality)


def save_as_png(path: str) -> dict:
    """保存为 PNG 格式。"""
    return export(path, "png")
