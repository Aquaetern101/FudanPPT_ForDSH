# -*- coding: utf-8 -*-
"""给 extract_figures.py 增加 --auto：用大位图 + 大矢量簇的并集自动框出图区。"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\extract_figures.py"
s = io.open(P, encoding="utf-8").read()

OLD_ARG = '    ap.add_argument("--trim", action="store_true")'
NEW_ARG = (
    '    ap.add_argument("--trim", action="store_true")\n'
    '    ap.add_argument("--auto", action="store_true",\n'
    '                    help="用页面上的大位图与矢量图形簇自动框出图区（避开正文栏）")'
)
assert OLD_ARG in s
s = s.replace(OLD_ARG, NEW_ARG, 1)

FUNC = '''def auto_figure_rect(page, min_px=200, min_frac=0.01, pad=4.0):
    """用大位图 + 大矢量簇的并集框出图区；找不到返回 None。"""
    pr = page.rect
    rects = []
    for img in page.get_images(full=True):
        if img[2] >= min_px and img[3] >= min_px:
            for r in page.get_image_rects(img[0]):
                if r.width > 40 and r.height > 40:
                    rects.append(r)
    for c in cluster_boxes([d["rect"] for d in page.get_drawings()]):
        r = fitz.Rect(c)
        if (r.width * r.height) >= min_frac * pr.width * pr.height:
            rects.append(r)
    if not rects:
        return None
    x0 = min(r.x0 for r in rects) - pad
    y0 = min(r.y0 for r in rects) - pad
    x1 = max(r.x1 for r in rects) + pad
    y1 = max(r.y1 for r in rects) + pad
    return fitz.Rect(max(pr.x0, x0), max(pr.y0, y0), min(pr.x1, x1), min(pr.y1, y1))


def render(doc, page_no, rect, dpi):'''

s = s.replace("def render(doc, page_no, rect, dpi):", FUNC, 1)

OLD_BASE = ('    base = frac_box(pr, [float(v) for v in args.box.split(",")]) '
            'if args.box else pr')
NEW_BASE = OLD_BASE + '''
    if args.auto:
        auto = auto_figure_rect(page)
        if auto is None:
            raise SystemExit("--auto 没找到图区，请改用 --box 手工框")
        base = (base & auto) if args.box else auto'''
assert OLD_BASE in s
s = s.replace(OLD_BASE, NEW_BASE, 1)

io.open(P, "w", encoding="utf-8").write(s)
print("auto added:", s.count("auto_figure_rect"))
