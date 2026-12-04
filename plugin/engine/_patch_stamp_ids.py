# -*- coding: utf-8 -*-
"""stamp_design 的两个修补：
1) 逐页贴设计时，复制过来的形状 id 会和正文文本框撞号 → PowerPoint 打不开；
   做法：整段 id 平移（cNvPr 与连接符的 stCxn/endCxn 同步加同一个 offset），
   保持组内相对关系不变。
2) 单版式模板的 prepared 只需给出 meta，不再在版式里堆设计（prepare 已改）。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''            try:
                el = _copy.deepcopy(shp._element)'''
NEW = '''            try:
                el = _copy.deepcopy(shp._element)
                base = 0
                for node in spTree.iter():
                    if node.tag.endswith("}cNvPr"):
                        try:
                            base = max(base, int(node.get("id") or 0))
                        except Exception:
                            pass
                if base:
                    for node in el.iter():
                        tag = node.tag.split("}")[-1]
                        if tag in ("cNvPr", "stCxn", "endCxn"):
                            try:
                                node.set("id", str(int(node.get("id") or 0) + base))
                            except Exception:
                                pass'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("stamp_design id offset added")
