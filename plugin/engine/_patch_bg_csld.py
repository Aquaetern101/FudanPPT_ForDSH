# -*- coding: utf-8 -*-
"""真正的开不开原因：p:bg 必须是 p:cSld 的子元素，我把它插到了版式根节点下 → 架构非法。

只影响"源幻灯片带显式背景"的模板（04/09/11/15），其余 14 套没背景所以没事。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''        bg = slide_bg_xml(slide, lay.part)
        if bg is not None:
            lay._element.insert(0, bg)'''
NEW = '''        bg = slide_bg_xml(slide, lay.part)
        if bg is not None:
            csld = lay._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld")
            if csld is not None:
                old_bg = csld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
                if old_bg is not None:
                    csld.remove(old_bg)
                csld.insert(0, bg)'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("bg inserted into cSld")
