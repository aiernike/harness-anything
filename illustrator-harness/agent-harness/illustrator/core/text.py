# -*- coding: utf-8 -*-
"""Illustrator text operations.

两个实测坑：

1. `textFonts.getByName()` 要的是 **PostScript 名**，不是显示名。
   "Arial" 会报 Error 1302: No such element，必须写 "ArialMT"；
   "Microsoft YaHei" 同理要用 "MicrosoftYaHei"。
2. 旧实现把「建框 + 写字 + 设字体」放在同一个 try 里，字体名一旦报错就整体失败，
   然后 except 分支又调 `doc.TextFrames.Add()` 建了第二个框 ——
   结果是文档里多一个空文本框（默认落在画板外），文字也重复。
   现在改为：JSX 里字体属性各自 try，即使设不了字体也不会中断，更不会重复建框。
"""

# 显示名 -> PostScript 名的候选回退链
FONT_ALIASES = {
    "arial": ["ArialMT", "Arial-BoldMT"],
    "helvetica": ["Helvetica", "HelveticaNeue"],
    "microsoft yahei": ["MicrosoftYaHei", "MicrosoftYaHei-Bold"],
    "微软雅黑": ["MicrosoftYaHei"],
    "simhei": ["SimHei"],
    "黑体": ["SimHei"],
    "simsun": ["SimSun"],
    "宋体": ["SimSun"],
    "times new roman": ["TimesNewRomanPSMT", "Times-Roman"],
}


def _font_candidates(font_name: str) -> list:
    """把用户给的字体名展开成 PostScript 名的候选列表。"""
    candidates = [font_name]
    alias = FONT_ALIASES.get(font_name.strip().lower())
    if alias:
        candidates = alias + [font_name]
    return candidates


def _jsx_font_block(font_name: str, var: str = "tf") -> str:
    """生成「按候选顺序尝试设置字体」的 JSX 片段，全部失败也不抛错。"""
    lines = []
    for name in _font_candidates(font_name):
        safe = name.replace('"', '\\"')
        lines.append(
            f'try {{ {var}.textRange.characterAttributes.textFont = '
            f'textFonts.getByName("{safe}"); }} catch (e) {{}}'
        )
    return "\n    ".join(lines)


def add_text(app, text: str, x: float = 100, y: float = 100,
             font_size: float = 24, font_name: str = "Arial",
             color_rgb: tuple = (0, 0, 0)) -> dict:
    """Add a text frame to the active document."""
    js = f"""
    var doc = app.activeDocument;
    var tf = doc.textFrames.add();
    tf.contents = {repr(text)};
    tf.position = [{x}, {y}];
    tf.textRange.characterAttributes.size = {font_size};
    {_jsx_font_block(font_name)}
    try {{
        var c = new RGBColor();
        c.red = {color_rgb[0]};
        c.green = {color_rgb[1]};
        c.blue = {color_rgb[2]};
        tf.textRange.characterAttributes.fillColor = c;
    }} catch (e) {{}}
    """
    # 这里不再设 fallback：JSX 已经逐项容错，重复 Add 只会制造多余的空文本框。
    app.DoJavaScript(js)
    return {
        "text": text[:80],
        "position": [x, y],
        "font_size": font_size,
        "font_name": font_name,
    }


def add_point_text(app, text: str, x: float = 100, y: float = 100,
                   font_size: float = 24, font_name: str = "ArialMT") -> dict:
    """Add point text (not area text) at a specific position."""
    js = f"""
    var doc = app.activeDocument;
    var pt = doc.textFrames.pointText([{x}, {y}]);
    pt.contents = {repr(text)};
    pt.textRange.characterAttributes.size = {font_size};
    {_jsx_font_block(font_name, "pt")}
    """
    app.DoJavaScript(js)
    return {"text": text[:80], "position": [x, y], "type": "point_text"}


def add_area_text(app, text: str, x: float = 100, y: float = 100,
                  w: float = 300, h: float = 200, font_size: float = 14,
                  font_name: str = "Arial") -> dict:
    """Add area text within a rectangle boundary.

    注意：pathItems.rectangle 的签名是 (top, left, width, height)，
    即 top = y + h。这里沿用这个语义：x/y 是文本框左下角。
    """
    js = f"""
    var doc = app.activeDocument;
    var rect = doc.pathItems.rectangle({y + h}, {x}, {w}, {h});
    var at = doc.textFrames.areaText(rect);
    at.contents = {repr(text)};
    at.textRange.characterAttributes.size = {font_size};
    {_jsx_font_block(font_name, "at")}
    """
    app.DoJavaScript(js)
    return {"text": text[:80], "bounds": [x, y, w, h], "type": "area_text"}


def list_text_frames(app) -> list[dict]:
    """List all text frames in the active document."""
    doc = app.ActiveDocument
    frames = []
    for i in range(1, doc.TextFrames.Count + 1):
        tf = doc.TextFrames[i]
        frames.append({
            "index": i,
            "contents": tf.Contents[:100] if tf.Contents else "",
            "char_count": len(tf.Contents) if tf.Contents else 0,
        })
    return frames
