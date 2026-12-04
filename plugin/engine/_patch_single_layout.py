# -*- coding: utf-8 -*-
"""单版式模板（党政校-红/蓝、活泼：layouts=1，BLANK 且空）不能用"版式承载设计"。

prepare 的约定是版式 0=封面、1=正文；这些模板只有一个版式，两套设计会挤在同一版式里，
结果正文页套上了封面设计。

改法：
- prepare：layouts < 2 时不往版式里搬，只记 meta["single_layout"]=True + 源页号；
- build：这类模板在生成完 13 页后，把封面/正文设计**逐页贴到幻灯片最底层**（spTree 索引 2 之后），
  既保留设计，也不依赖版式。
"""
import io

PREP = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
BUILD = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"

# ---------- prepare ----------
s = io.open(PREP, encoding="utf-8").read()
OLD = '''    for lay, src_i in ((lay_cover, cover_i), (lay_body, body_i)):'''
NEW = '''    single = len(layouts) < 2
    meta["single_layout"] = single
    for lay, src_i in (() if single else ((lay_cover, cover_i), (lay_body, body_i))):'''
assert OLD in s
s = s.replace(OLD, NEW, 1)

# 单版式也要量标题区/内容区
OLD2 = '''    os.makedirs(os.path.dirname(out), exist_ok=True)'''
NEW2 = '''    if single:
        zs = sorted(text_zones(prs.slides[body_i]), key=lambda z: z[1])
        if zs:
            meta["title_zone"] = list(zs[0][:4])
        rest = zs[1:]
        if rest:
            x0 = min(z[0] for z in rest)
            y0 = min(z[1] for z in rest)
            x1 = max(z[0] + z[2] for z in rest)
            y1 = max(z[1] + z[3] for z in rest)
            meta["content_zone"] = [round(x0, 2), round(y0, 2), round(x1 - x0, 2), round(y1 - y0, 2)]

    os.makedirs(os.path.dirname(out), exist_ok=True)'''
assert OLD2 in s
s = s.replace(OLD2, NEW2, 1)
io.open(PREP, "w", encoding="utf-8").write(s)
print("prepare: single-layout branch added")

# ---------- build ----------
b = io.open(BUILD, encoding="utf-8").read()

HELPER = '''
def stamp_design(prs, raw_path, cover_i, body_i):
    """把原始模板的封面/正文设计逐页贴到底层（单版式模板用）。"""
    import copy as _copy
    raw = Presentation(raw_path)
    cover = raw.slides[cover_i]
    body = raw.slides[body_i]
    for idx, slide in enumerate(prs.slides):
        src = cover if idx == 0 else body
        spTree = slide.shapes._spTree
        pos = 2
        for shp in src.shapes:
            if not prepare_template_is_deco(shp):
                continue
            try:
                el = _copy.deepcopy(shp._element)
                for node in list(el.iter()):
                    for attr in list(node.attrib.keys()):
                        if not attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                            continue
                        rid = node.get(attr)
                        try:
                            rel = src.part.rels[rid]
                            new_rid = slide.part.relate_to(rel.target_part, rel.reltype)
                            node.set(attr, new_rid)
                        except Exception:
                            node.attrib.pop(attr, None)
                spTree.insert(pos, el)
                pos += 1
            except Exception:
                pass


def prepare_template_is_deco(shp):
    try:
        txt = shp.text_frame.text.strip() if shp.has_text_frame else ""
    except Exception:
        txt = ""
    if txt and len(txt) > 4:
        return False
    xml = shp._element.xml[:4000]
    for bad in ("}graphicFrame", "}oleObj", "}media", "a:graphicData"):
        if bad in xml:
            return False
    return True


'''

if "def stamp_design(" not in b:
    b = b.replace("def main():", HELPER + "def main():", 1)

OLD3 = '''    prs = Presentation(prof["template"])'''
NEW3 = '''    prs = Presentation(prof["template"])'''
# 记录需要逐页贴设计的场景
OLD4 = '''        if meta:
            # prepare 的约定：版式 0 = 封面设计，版式 1 = 正文设计'''
NEW4 = '''        if meta and meta.get("single_layout"):
            globals()["STAMP"] = (args.template, meta.get("cover_slide", 0), meta.get("body_slide", 0))
        if meta:
            # prepare 的约定：版式 0 = 封面设计，版式 1 = 正文设计'''
assert OLD4 in b
b = b.replace(OLD4, NEW4, 1)

# 保存前贴设计
OLD5 = '''    prs.save(OUT)'''
NEW5 = '''    if globals().get("STAMP"):
        stamp_design(prs, *STAMP)
    prs.save(OUT)'''
assert OLD5 in b
b = b.replace(OLD5, NEW5, 1)
io.open(BUILD, "w", encoding="utf-8").write(b)
print("build: stamp_design wired")
