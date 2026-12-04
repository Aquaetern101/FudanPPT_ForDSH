# -*- coding: utf-8 -*-
"""只复制"纯形状"：图形框架（图表 / SmartArt / 表格 / OLE / 媒体）带着自己的 part，
复制 XML 而不搬 part 会让 PowerPoint 打不开 —— 04/09/11/15 就是这样挂的。

跳过规则：p:graphicFrame、p:oleObj、p:media、以及含这些的组合。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()

HELPER = '''
_FRAME_TAGS = ("}graphicFrame", "}oleObj", "}media", "}video", "}audio")


def is_copyable(sh):
    """只搬 autoshape / picture / connector / 纯形状组合。"""
    xml = sh._element.xml[:4000]
    if any(t in xml for t in _FRAME_TAGS):
        return False
    if any(t in xml for t in (":diagram", "dgm:", "a:graphicData")):
        return False
    return True


'''

s = s.replace("def copy_shape(", HELPER + "def copy_shape(", 1)

OLD = '''            if is_decoration(shp) and shape_text(shp) == "":'''
NEW = '''            if is_decoration(shp) and shape_text(shp) == "" and is_copyable(shp):'''
assert OLD in s
s = s.replace(OLD, NEW, 1)

io.open(P, "w", encoding="utf-8").write(s)
print("graphicFrame shapes skipped")
