# -*- coding: utf-8 -*-
"""review_deck 降噪：文字框的 bbox 比文字本身大得多（标题占位符 1.18in 高、正文框 1.05in 高），
直接做矩形相交会把"框压到图"误报成"字压到图"。改为按"文字实际高度"估算再判。

估算：行数 = ceil(字数 / (宽度 / 0.55*字号))；高度 = 行数 * 字号 * 行距 / 72，且不超过框高。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\review_deck.py"
s = io.open(P, encoding="utf-8").read()

HELPER = '''
def text_extent(sh):
    """按文字实际渲染尺寸估算 bbox（顶对齐），避免把空白的框高算成遮挡。"""
    x, y, w, h = rect(sh)
    try:
        txt = sh.text_frame.text
    except Exception:
        return (x, y, x + w, y + h)
    lines, size, spacing = 0, 22.0, 1.4
    for p in sh.text_frame.paragraphs:
        pt = None
        for r in p.runs:
            if r.font.size is not None:
                pt = float(r.font.size.pt)
                break
        pt = pt or 22.0
        size = max(size, pt) if lines else pt
        spacing = float(p.line_spacing or 1.4) if p.line_spacing else 1.4
        chars_per_line = max(1.0, (w / 914400.0) / (pt * 0.0185))
        lines += max(1, int(-(-len(p.text) // int(chars_per_line))))
    if lines == 0:
        return (x, y, x + w, y + h)
    est_h = min(h, int(lines * size * spacing / 72.0 * 914400))
    return (x, y, x + w, y + est_h)


def rect_ink(sh):
    if sh.has_text_frame and sh.text_frame.text.strip():
        return text_extent(sh)
    return rect(sh)


'''

s = s.replace("def review(pptx):", HELPER + "def review(pptx):", 1)

# 几何检查改用 ink 矩形
s = s.replace('''        for a in pics + tables:
            for b in texts:
                ov = overlap(rect(a), rect(b))''',
              '''        for a in pics + tables:
            for b in texts:
                ov = overlap(rect(a), text_extent(b))''', 1)

s = s.replace('''            for a in pics:
                for b in texts:
                    ra, rb = rect(a), rect(b)''',
              '''            for a in pics:
                for b in texts:
                    ra, rb = rect(a), text_extent(b)''', 1)

s = s.replace('''            for d in deco:
                ov = overlap(rect(ts), rect(d))''',
              '''            for d in deco:
                ov = overlap(text_extent(ts), rect(d))''', 1)

io.open(P, "w", encoding="utf-8").write(s)
print("review_deck denoised")
