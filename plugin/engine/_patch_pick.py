# -*- coding: utf-8 -*-
"""改 pick_sources：封面取第 0 页，正文取第 1 页起、2-6 个文字块且无超大标题的一页。"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()
start = s.index("def pick_sources(prs):")
end = s.index("def build_prepared(")

NEW = '''def pick_sources(prs):
    """封面源 = 第 0 页；正文源 = 第 1 页起，文字块 2-6 个、且没有超大标题的一页。"""
    sh = prs.slide_height / 914400
    cover_i = 0
    body_i = 1 if len(prs.slides) > 1 else 0
    for i, s in enumerate(prs.slides):
        if i == 0:
            continue
        zs = text_zones(s)
        if not 2 <= len(zs) <= 6:
            continue
        if max(z[3] for z in zs) < 0.18 * sh:
            body_i = i
            break
    return cover_i, body_i


'''
io.open(P, "w", encoding="utf-8").write(s[:start] + NEW + s[end:])
print("pick_sources replaced")
