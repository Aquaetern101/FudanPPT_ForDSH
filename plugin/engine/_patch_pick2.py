# -*- coding: utf-8 -*-
"""正文源再收紧：标题带必须靠近顶部（min top < 0.35*H），避免选到章节页/金句页。

现象：深蓝模板选到的正文源是居中金句页（title_zone y=5.66/11.25），
把这种页当正文母版，标题会被搬到页面中间。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()
start = s.index("def pick_sources(prs):")
end = s.index("def build_prepared(")

NEW = '''def pick_sources(prs):
    """封面源 = 第 0 页；正文源 = 第 1 页起、2-6 个文字块、标题带靠上（<0.35H）、无超大标题。"""
    sh = prs.slide_height / 914400
    cover_i = 0
    body_i = 1 if len(prs.slides) > 1 else 0
    fallback = None
    for i, s in enumerate(prs.slides):
        if i == 0:
            continue
        zs = text_zones(s)
        if not 2 <= len(zs) <= 6:
            continue
        top = min(z[1] for z in zs)
        if max(z[3] for z in zs) >= 0.18 * sh:
            continue
        if top < 0.35 * sh:
            body_i = i
            break
        if fallback is None:
            fallback = i
    else:
        if fallback is not None:
            body_i = fallback
    return cover_i, body_i


'''
io.open(P, "w", encoding="utf-8").write(s[:start] + NEW + s[end:])
print("pick_sources tightened")
