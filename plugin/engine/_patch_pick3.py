# -*- coding: utf-8 -*-
"""正文源改为"装饰最丰富的那页"。

数据（probe_body_sources.py）：现在的选法经常选到素页 —— 例如 Series8-1 选了 p9，
而 p24 有 21 个装饰形状；棕色选了 p3，p6 有 8 个。
新规则：候选需 2–6 个文字块、标题带 <0.35H、装饰形状 6–30 个；取 装饰数 + 2*图片数 最大者。
不在区间时退回原"第一个合格页"。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()
start = s.index("def pick_sources(prs):")
end = s.index("def build_prepared(")

NEW = '''def pick_sources(prs):
    """封面源 = 第 0 页；正文源 = 装饰最丰富且留得住文字的那页。"""
    sh = prs.slide_height / 914400
    cover_i = 0
    body_i = 1 if len(prs.slides) > 1 else 0
    first_ok = None
    best, best_score = None, -1.0
    for i, s in enumerate(prs.slides):
        if i == 0:
            continue
        zs = text_zones(s)
        if not 2 <= len(zs) <= 6:
            continue
        if min(z[1] for z in zs) >= 0.35 * sh:
            continue
        if max(z[3] for z in zs) >= 0.18 * sh:
            continue
        if first_ok is None:
            first_ok = i
        deco = sum(1 for x in s.shapes if shape_text(x) == "" and is_copyable(x))
        pics = sum(1 for x in s.shapes if str(x.shape_type).startswith("PICTURE"))
        if not 6 <= deco <= 30:
            continue
        score = deco + 2 * pics
        if score > best_score:
            best, best_score = i, score
    if best is not None:
        body_i = best
    elif first_ok is not None:
        body_i = first_ok
    return cover_i, body_i


'''
io.open(P, "w", encoding="utf-8").write(s[:start] + NEW + s[end:])
print("pick_sources: richest decoration")
