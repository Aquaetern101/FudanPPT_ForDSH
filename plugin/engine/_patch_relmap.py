# -*- coding: utf-8 -*-
"""copy_shape 的通用关系重绑。

真凶：`<p:custDataLst><p:tags r:id="rId1"/></p:custDataLst>`
—— iSlide 的 "PA_矩形" 带着 tags part 的关系 id，照搬 XML 到版式后 rId1 在版式里不存在，
PowerPoint 直接拒绝打开（E_FAIL）。原来只重绑了 a:blip 的 r:embed，漏了 r: 命名空间下的其他属性。

改法：遍历所有 r:* 属性，按源 slide 的关系表重绑到目标 part；外部关系或无对应 part 的直接删掉。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()

start = s.index("def copy_shape(")
end = s.index("def slide_bg_xml(")

NEW = '''def copy_shape(src_slide, dst_part, spTree, sh):
    el = copy.deepcopy(sh._element)
    for node in list(el.iter()):
        for attr in list(node.attrib.keys()):
            if not attr.startswith(NS_R):
                continue
            rid = node.get(attr)
            new_rid = None
            try:
                rel = src_slide.part.rels[rid]
                if rel.is_external:
                    new_rid = None
                else:
                    new_rid = dst_part.relate_to(rel.target_part, rel.reltype)
            except Exception:
                new_rid = None
            if new_rid:
                node.set(attr, new_rid)
            else:
                node.attrib.pop(attr, None)
    spTree.append(el)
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
            nid += 1


'''
io.open(P, "w", encoding="utf-8").write(s[:start] + NEW + s[end:])
print("copy_shape rewritten")
