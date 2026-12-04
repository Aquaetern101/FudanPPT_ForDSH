# -*- coding: utf-8 -*-
"""review_deck：把"图片填充的形状"（layout 里的整幅背景矩形）也算成背景。

第二批的金秋银杏 / 绿意灵动 等模板，封面背景是 layout 上一个 100 sq.in 的矩形，
填充为图片而不是实心色 —— 原来的对比门只看 solid fill，于是"全过"却看不见文字。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\review_deck.py"
s = io.open(P, encoding="utf-8").read()

HELPER = '''
def shape_fill_rgb(sh):
    """实心色 → 直接返回；图片填充 → 取图片平均色；其余 None。"""
    try:
        if sh.fill.type == 1:
            c = sh.fill.fore_color.rgb
            return (c[0], c[1], c[2])
    except Exception:
        pass
    # 图片填充
    try:
        from pptx.oxml.ns import qn
        blip = sh._element.find(".//" + qn("a:blip"))
        if blip is None:
            return None
        rid = blip.get(qn("r:embed"))
        if not rid:
            return None
        part = sh.part.related_part(rid)
        import io as _io
        from PIL import Image
        im = Image.open(_io.BytesIO(part.blob)).convert("RGB")
        im.thumbnail((64, 64))
        px = list(im.getdata())
        n = len(px)
        return (sum(p[0] for p in px) / n, sum(p[1] for p in px) / n, sum(p[2] for p in px) / n)
    except Exception:
        return None


'''

s = s.replace("def review(pptx):", HELPER + "def review(pptx):", 1)

# deco 纳入 layout 形状，并改用 shape_fill_rgb
OLD = '''        deco = [sh for sh in s.shapes if not sh.has_text_frame and shape_rgb(sh)]'''
NEW = '''        deco = [sh for sh in list(s.shapes) + list(s.slide_layout.shapes)
                if not sh.has_text_frame and shape_fill_rgb(sh)]'''
assert OLD in s
s = s.replace(OLD, NEW, 1)

s = s.replace('''                bg = shape_rgb(d)
                if not bg:
                    continue''', '''                bg = shape_fill_rgb(d)
                if not bg:
                    continue''', 1)

io.open(P, "w", encoding="utf-8").write(s)
print("picture-fill shapes included")
