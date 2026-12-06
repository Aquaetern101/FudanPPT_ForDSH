# -*- coding: utf-8 -*-
"""出稿后的四道校验 —— **建议模式**。

按你的要求：成品正常交付，校验只返回「下一步修改意见」，不阻断、不自动改。
（避免"校验不过 → 越改越奇怪"的死循环。）

四道：
  1 来源：配图是否来自 PDF 裁切（MD5 比对 figures.json）
  2 几何：图/表与文字是否重叠；图文是否只按左右或上下排布
  3 排版：字号是否在档、标题字数、重复文本、支撑句是否超过两行
  4 对比：文字压在装饰/色块上时的对比度

用法：
  python review_deck.py <pptx>            # 建议模式，永远 exit 0
  python review_deck.py <pptx> --strict   # CI 用：有问题 exit 2
"""
import hashlib
import io
import json
import re as _re
import os
import sys

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Emu

FONT_SCALE = {11, 13, 16, 22, 28, 32, 34, 40, 48, 54}
PICTURE = 13
TABLE = 19

HERE = os.path.dirname(os.path.abspath(__file__))
MANIFEST = os.path.join(os.path.dirname(HERE), "02-build", "fig-crop", "figures.json")


def md5(b):
    return hashlib.md5(b).hexdigest()


def load_crop_index(path):
    if not os.path.exists(path):
        return {}
    with io.open(path, encoding="utf-8-sig") as f:
        m = json.load(f)
    idx = {}
    for e in m.get("entries", []):
        p = e.get("file")
        if p and os.path.exists(p):
            with open(p, "rb") as fh:
                idx[md5(fh.read())] = e
    return idx


def rect(sh):
    return (sh.left, sh.top, sh.left + sh.width, sh.top + sh.height)


def overlap(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    return (w * h) / 914400.0 / 914400.0


def luminance(rgb):
    def ch(v):
        v = v / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


# -*- coding: utf-8 -*-
"""出稿后的四道校验 —— **建议模式**。

按你的要求：成品正常交付，校验只返回「下一步修改意见」，不阻断、不自动改。
（避免"校验不过 → 越改越奇怪"的死循环。）

四道：
  1 来源：配图是否来自 PDF 裁切（MD5 比对 figures.json）
  2 几何：图/表与文字是否重叠；图文是否只按左右或上下排布
  3 排版：字号是否在档、标题字数、重复文本、支撑句是否超过两行
  4 对比：文字压在装饰/色块上时的对比度

用法：
  python review_deck.py <pptx>            # 建议模式，永远 exit 0
  python review_deck.py <pptx> --strict   # CI 用：有问题 exit 2
"""
import hashlib
import io
import json
import os
import sys

from pptx import Presentation
from pptx.util import Emu

FONT_SCALE = {11, 13, 16, 22, 28, 32, 34, 40, 48, 54}
PICTURE = 13
TABLE = 19

HERE = os.path.dirname(os.path.abspath(__file__))
MANIFEST = os.path.join(os.path.dirname(HERE), "02-build", "fig-crop", "figures.json")

_IMG_CACHE = {}
PNG_DIR = ""
MAX_TITLE_CHARS = 0   # 0 = 不检查；母版模式由插件传 --max-title-chars 9


def _page_img(png_dir, page):
    if not png_dir:
        return None
    if page in _IMG_CACHE:
        return _IMG_CACHE[page]
    try:
        from PIL import Image
        fn = os.path.join(png_dir, "p%02d.PNG" % page)
        if not os.path.exists(fn):
            fn = os.path.join(png_dir, "p%02d.png" % page)
        im = Image.open(fn).convert("RGB") if os.path.exists(fn) else None
    except Exception:
        im = None
    _IMG_CACHE[page] = im
    return im


def measured_contrast(png_dir, page, shape, fg):
    """用渲染图实测文字与底色的对比度，比按形状填充色估算可靠。

    形状的纯色填充会被透明叠加、渐变、艺术字遮住，估出来的 1.9:1 常常是假的；
    直接取该文字框范围内的像素，把接近文字色的像素剔掉，剩下的中位色当底色。
    """
    im = _page_img(png_dir, page)
    if im is None:
        return None
    try:
        x1, y1, x2, y2 = text_extent(shape)
        W, H = im.size
        sw, sh = W / 13.333, H / 7.5          # 渲染图是按 1600x900 出的
        box = (max(0, int(x1 / 914400 * sw)), max(0, int(y1 / 914400 * sh)),
               min(W, int(x2 / 914400 * sw)), min(H, int(y2 / 914400 * sh)))
        if box[2] - box[0] < 4 or box[3] - box[1] < 4:
            return None
        crop = im.crop(box)
        px = list(crop.getdata())
        def far(c):
            return abs(c[0] - fg[0]) + abs(c[1] - fg[1]) + abs(c[2] - fg[2]) > 150
        bg = [c for c in px if far(c)]
        if len(bg) < 30:
            return None
        bg.sort(key=lambda c: c[0] + c[1] + c[2])
        med = bg[len(bg) // 2]
        return contrast(fg, med)
    except Exception:
        return None




def md5(b):
    return hashlib.md5(b).hexdigest()


def load_crop_index(path):
    if not os.path.exists(path):
        return {}
    with io.open(path, encoding="utf-8-sig") as f:
        m = json.load(f)
    idx = {}
    for e in m.get("entries", []):
        p = e.get("file")
        if p and os.path.exists(p):
            with open(p, "rb") as fh:
                idx[md5(fh.read())] = e
    return idx


def rect(sh):
    return (sh.left, sh.top, sh.left + sh.width, sh.top + sh.height)


def overlap(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    return (w * h) / 914400.0 / 914400.0


def luminance(rgb):
    def ch(v):
        v = v / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(c1, c2):
    l1, l2 = luminance(c1), luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def shape_rgb(sh):
    try:
        if sh.fill.type == 1:  # solid
            c = sh.fill.fore_color.rgb
            return (c[0], c[1], c[2])
    except Exception:
        pass
    return None


def text_rgb(sh):
    try:
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.text.strip() and r.font.color and r.font.color.type is not None:
                    c = r.font.color.rgb
                    return (c[0], c[1], c[2])
    except Exception:
        pass
    return None



def text_extent(sh):
    """按文字实际渲染尺寸估算 bbox（顶对齐），避免把空白的框高算成遮挡。

    rect() 返回的是 (x1, y1, x2, y2)，这里必须按两点解包；早先当成 (x, y, w, h) 解，
    会把右边界算成 x1+x2，凭空多出一倍宽，于是「图文重叠」全是误报。
    """
    x, y, x2, y2 = rect(sh)
    w, h = x2 - x, y2 - y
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
    return (x, y, x2, y + est_h)


def rect_ink(sh):
    if sh.has_text_frame and sh.text_frame.text.strip():
        return text_extent(sh)
    return rect(sh)



def image_mean_rgb(sh):
    """取图片平均色（用于估算背景图上的文字对比度）。"""
    try:
        import io as _io
        from PIL import Image
        import numpy as np
        im = Image.open(_io.BytesIO(sh.image.blob)).convert("RGB")
        im.thumbnail((64, 64))
        a = np.asarray(im, dtype=float).reshape(-1, 3)
        m = a.mean(axis=0)
        return (float(m[0]), float(m[1]), float(m[2]))
    except Exception:
        return None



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
        import numpy as np
        im = Image.open(_io.BytesIO(part.blob)).convert("RGB")
        im.thumbnail((64, 64))
        a = np.asarray(im, dtype=float).reshape(-1, 3)
        m = a.mean(axis=0)
        return (float(m[0]), float(m[1]), float(m[2]))
    except Exception:
        return None


def review(pptx):
    prs = Presentation(pptx)
    idx = load_crop_index(MANIFEST)
    items = []

    def add(page, gate, msg, fix):
        items.append({"page": page, "gate": gate, "msg": msg, "fix": fix})

    # 非 13.333 画布的稿子，字号被 K 缩放；比较档位表前先还原设计字号
    k = (prs.slide_width / 914400.0) / 13.333
    if abs(k - 1.0) < 0.02:
        k = 1.0

    # 页眉小标签、页脚题名这类固定 chrome 会在每页重复出现，不能算「重复文本」。
    # 判定：同一段文字在 ≥3 页出现，且 bbox 位置几乎一致。
    _occ = {}
    for _i, _s in enumerate(prs.slides, 1):
        for _sh in _s.shapes:
            if not _sh.has_text_frame:
                continue
            _t = _sh.text_frame.text.strip()
            if not _t:
                continue
            _b = (round(_sh.left / 91440), round(_sh.top / 91440))
            _occ.setdefault(_t, []).append((_i, _b))
    chrome_text = set()
    for _t, _lst in _occ.items():
        # 页眉/页脚这类 chrome 常常只跨两页（同一章节的两三页），2 页也按 chrome 处理，
        # 但要求 bbox 完全一致，避免把真正的重复正文放过
        if len(_lst) >= 2:
            _xs = [b[0] for _, b in _lst]
            _ys = [b[1] for _, b in _lst]
            if max(_xs) - min(_xs) <= 2 and max(_ys) - min(_ys) <= 2:
                chrome_text.add(_t)

    seen_text = {}
    for i, s in enumerate(prs.slides, 1):
        pics = [sh for sh in s.shapes if sh.shape_type == PICTURE]
        tables = [sh for sh in s.shapes if getattr(sh, "has_table", False)]
        texts = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]

        # 1 来源
        for sh in pics:
            h = md5(sh.image.blob)
            if idx and h not in idx:
                add(i, "来源", "配图不是 PDF 裁切（%dx%d）" % sh.image.size,
                    "用 dppt_figures 从原文裁，或确认它是官方补充材料")

        # 2 几何
        for a in pics + tables:
            for b in texts:
                ov = overlap(rect(a), text_extent(b))
                if ov > 0.01:
                    add(i, "几何", "图/表与文字重叠 %.2f in²" % ov,
                        "把文字移到图的上方或下方，或缩图")
        if pics and texts:
            for a in pics:
                for b in texts:
                    ra, rb = rect(a), text_extent(b)
                    h_ok = ra[2] <= rb[0] or rb[2] <= ra[0]
                    v_ok = ra[3] <= rb[1] or rb[3] <= ra[1]
                    if not h_ok and not v_ok and overlap(ra, rb) <= 0.01:
                        add(i, "几何", "图文既非左右也非上下", "改成左图右文，或上图下文")

        # 3 排版
        all_sizes = [r.font.size.pt / k for sh in texts
                     for p in sh.text_frame.paragraphs for r in p.runs if r.font.size is not None]
        slide_max = max(all_sizes) if all_sizes else 0
        for sh in texts:
            t = sh.text_frame.text.strip()
            # 单个数字、单个符号不参与重复判定：P6 的「4」（4 个因子）
            # 与 P8 的「4」（第 4 阶段）不是一回事
            bare = t.replace(",", "").replace(".", "").replace("，", "").strip()
            if len(bare) < 2 or bare.isdigit() or t in chrome_text:
                pass
            elif t in seen_text:
                add(i, "排版", "与第 %d 页重复：「%s」" % (seen_text[t], t[:18]), "删掉重复文本")
            else:
                seen_text[t] = i
            # 小标题控制在 9 字内（正文页标题、章节页标题都算）
            # 只查「整页最大的那档字」＝小标题；正文段与封面主标题都不受 9 字限制
            big = [r for p in sh.text_frame.paragraphs for r in p.runs
                   if r.font.size is not None and abs(r.font.size.pt / k - slide_max) < 0.5
                   and 24 <= r.font.size.pt / k < 40]
            if big:
                body = "".join(r.text for r in big)
                stripped = "".join(ch for ch in body if ch.strip() and not ch.isdigit())
                if MAX_TITLE_CHARS and len(stripped) > MAX_TITLE_CHARS:
                    add(i, "排版", "小标题 %d 字，超过 %d 字：" % (len(stripped), MAX_TITLE_CHARS)
                        + body[:14], "压到 %d 字内，长句放正文首句" % MAX_TITLE_CHARS)
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size is None:
                        continue
                    pt = int(round(r.font.size.pt / k))
                    # 非 13.333in 画布要把字号折算回设计档位，折算会有不到 2pt 的取整误差
                    if pt < 60 and min(abs(pt - f) for f in FONT_SCALE) > 2:
                        add(i, "排版", "字号 %dpt 不在档位表" % pt, "回落到 11/13/16/22/28/32/48/54")
            if sh.is_placeholder and sh.placeholder_format.type in (1, 3) and len(t) > 34:
                add(i, "排版", "标题 %d 字，超出 34 字上限" % len(t), "压成名词短语，或拆两页")
            # 支撑句行数估算：22pt / 22.5 字每英寸（实测经验值）
            if t and not sh.is_placeholder:
                est_lines = max(1, int(len(t) / 22.5 / max(sh.width / 914400.0, 1)) + 1)
                if est_lines > 2:
                    add(i, "排版", "文本约 %d 行（%d 字）" % (est_lines, len(t)),
                        "按 A2：论证超过两句就拆页")

        # 3.4 有图却整页没有一句解释：给图配一句能直接读出的结论（跨学科通用）
        if pics:
            _content = [sh for sh in texts
                        if not (sh.is_placeholder and sh.placeholder_format.type
                                in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE))
                        and len(sh.text_frame.text.strip()) > 3]
            if not _content:
                add(i, "排版", "本页只有图，没有一句解释",
                    "图下/图旁补一句能在现场直接读出的结论（自然人数表述更佳）")

        # 3.5 整幅背景图（版式里的图也算：封面/封底图通常放在 layout 上）
        sw_, sh_ = prs.slide_width, prs.slide_height
        bg_pics = list(pics) + [sh for sh in s.slide_layout.shapes if sh.shape_type == PICTURE]
        for pic in bg_pics:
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

        # 4 对比
        deco = [sh for sh in list(s.shapes) + list(s.slide_layout.shapes)
                if (not sh.has_text_frame or not sh.text_frame.text.strip()) and shape_fill_rgb(sh)]
        for ts in texts:
            fg = text_rgb(ts)
            if not fg:
                continue
            for d in deco:
                ov = overlap(text_extent(ts), rect(d))
                if ov <= 0.01:
                    continue
                bg = shape_fill_rgb(d)
                if not bg:
                    continue
                ratio = contrast(fg, bg)
                real = measured_contrast(PNG_DIR, i, ts, fg)
                if real is not None:
                    ratio = real              # 渲染图实测优先，避免按形状填充色误判
                if ratio < 3.0:
                    add(i, "对比", "文字压「%s」仅 %.1f:1" % (d.name, ratio),
                        "文字收进白底，或改白色文字（≥4.5:1）")
    # 5 页码连续性：多数页有页码、少数页缺 → 提示补齐
    _pn_missing = []
    for _i, _s in enumerate(prs.slides, 1):
        _has = False
        for _sh in _s.shapes:
            try:
                if _sh.is_placeholder and _sh.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER:
                    _has = True
            except Exception:
                pass
            if _sh.has_text_frame:
                _t = _sh.text_frame.text.strip()
                if _t.isdigit() or _re.match(r"^\d{1,3}\s*/\s*\d{1,3}$", _t):
                    _has = True
                # 原生页码字段（a:fld type=slidenum）
                if _sh._element.findall(".//" + qn("a:fld[@type='slidenum']")):
                    _has = True
        if not _has and 1 < _i < len(prs.slides):
            _pn_missing.append(_i)
    if _pn_missing and 0 < len(_pn_missing) < len(prs.slides):
        add(_pn_missing[0], "排版", "缺页码的页：%s" % _pn_missing,
            "每页右下角连续显示页码（封面、过渡页、附录都算）")

    return items


def main():
    if len(sys.argv) < 2:
        sys.exit("用法：python review_deck.py <pptx> [--strict]")
    pptx = sys.argv[1]
    strict = "--strict" in sys.argv
    global PNG_DIR
    if "--png" in sys.argv:
        PNG_DIR = sys.argv[sys.argv.index("--png") + 1]
    global MAX_TITLE_CHARS
    if "--max-title-chars" in sys.argv:
        MAX_TITLE_CHARS = int(sys.argv[sys.argv.index("--max-title-chars") + 1])
    items = review(pptx)
    print("=" * 60)
    print("校验结果：%s" % os.path.basename(pptx))
    print("=" * 60)
    if not items:
        print("四道全过：来源 / 几何 / 排版 / 对比。")
        return
    print("成品照常交付；以下仅作下一步修改意见（%d 条）\n" % len(items))
    for k, it in enumerate(items, 1):
        print("%2d. [%s] p%02d  %s" % (k, it["gate"], it["page"], it["msg"]))
        print("      建议：%s" % it["fix"])
    if strict:
        sys.exit(2)


if __name__ == "__main__":
    main()
