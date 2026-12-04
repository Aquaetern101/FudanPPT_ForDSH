# -*- coding: utf-8 -*-
"""修三处会让 PowerPoint 打不开的写法：
1) 背景 XML 里的 a:blip r:embed 属于"源幻灯片"的关系，搬到版式后 rId 不存在 → 打开即崩。
   → 复制背景时同样重绑关系；重绑失败则放弃背景（装饰形状已经搬够了）。
2) 复制形状会带重复 cNvPr/@id → 统一重编号。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()

# 1) 背景重绑
OLD_BG = '''def slide_bg_xml(slide):
    bg = slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
    return copy.deepcopy(bg) if bg is not None else None'''
NEW_BG = '''NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def slide_bg_xml(slide, dst_part=None):
    """复制幻灯片背景；带图片填充时把 rId 重绑到目标 part，失败就返回 None。"""
    bg = slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
    if bg is None:
        return None
    bg = copy.deepcopy(bg)
    for node in bg.iter():
        rid = node.get(NS_R + "embed") or node.get(NS_R + "id") or node.get(NS_R + "link")
        if not rid:
            continue
        if dst_part is None:
            return None
        try:
            part = slide.part.related_part(rid)
            new_rid = dst_part.relate_to(part, RT.IMAGE)
            for attr in ("embed", "id", "link"):
                if node.get(NS_R + attr):
                    node.set(NS_R + attr, new_rid)
        except Exception:
            return None
    return bg'''
assert OLD_BG in s
s = s.replace(OLD_BG, NEW_BG, 1)

# 2) 调用处传 dst_part
s = s.replace('''        bg = slide_bg_xml(slide)
        if bg is not None:
            lay._element.insert(0, bg)''',
              '''        bg = slide_bg_xml(slide, lay.part)
        if bg is not None:
            lay._element.insert(0, bg)''', 1)

# 3) 形状 id 去重：追加后统一重编号
OLD_COPY = '''    spTree.append(el)'''
NEW_COPY = '''    spTree.append(el)
    # 统一重编号，避免与版式原有形状撞 id
    used = set()
    for node in spTree.iter():
        if node.tag.endswith("}cNvPr"):
            try:
                used.add(int(node.get("id")))
            except Exception:
                pass
    nid = max(used) + 1 if used else 1
    for node in el.iter():
        if node.tag.endswith("}cNvPr"):
            node.set("id", str(nid))
            nid += 1'''
assert OLD_COPY in s
s = s.replace(OLD_COPY, NEW_COPY, 1)

io.open(P, "w", encoding="utf-8").write(s)
print("prepare_template hardened")
