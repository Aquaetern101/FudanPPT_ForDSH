# -*- coding: utf-8 -*-
"""review_deck 补一道：整幅背景图上的文字对比度。

现象：第二批里 10-5 金秋银杏 的封面/封底 ink 99.9%——整页被背景图盖住，
四道校验全过，因为原来的对比门只看"实心色块"，看不到图片。
现在：图片覆盖 >70% 版面时，取图片平均亮度当背景色，与文字色算对比度。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\review_deck.py"
s = io.open(P, encoding="utf-8").read()

HELPER = '''
def image_mean_rgb(sh):
    """取图片平均色（用于估算背景图上的文字对比度）。"""
    try:
        import io as _io
        from PIL import Image
        im = Image.open(_io.BytesIO(sh.image.blob)).convert("RGB")
        im.thumbnail((64, 64))
        px = list(im.getdata())
        n = len(px)
        return (sum(p[0] for p in px) / n, sum(p[1] for p in px) / n, sum(p[2] for p in px) / n)
    except Exception:
        return None


'''

s = s.replace("def review(pptx):", HELPER + "def review(pptx):", 1)

OLD = '''        # 4 对比'''
NEW = '''        # 3.5 整幅背景图
        sw_, sh_ = prs.slide_width, prs.slide_height
        for pic in pics:
            ra = rect(pic)
            cover_ratio = ((min(ra[2], sw_) - max(ra[0], 0)) * (min(ra[3], sh_) - max(ra[1], 0))) / float(sw_ * sh_)
            if cover_ratio < 0.70:
                continue
            bg = image_mean_rgb(pic)
            if not bg:
                continue
            for ts in texts:
                fg = text_rgb(ts)
                if not fg:
                    continue
                ratio = contrast(fg, tuple(int(v) for v in bg))
                if ratio < 3.0:
                    add(i, "对比", "文字压在整幅背景图上（背景均色 #%02X%02X%02X，对比 %.1f:1）"
                        % (int(bg[0]), int(bg[1]), int(bg[2]), ratio),
                        "换白/深色文字，或给文字加半透明底；需人工看预览确认")

        # 4 对比'''

assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("bg-image contrast added")
