# -*- coding: utf-8 -*-
"""贴设计时，图片改走 add_picture，不再手工搬 XML + 重绑关系。

党政校-蓝 / 活泼 上哪怕只搬一张图片也会让 PowerPoint 打不开（连单页测试都 E_FAIL），
而 add_picture 由 python-pptx 负责建 part、分配 rId，不会破坏 slideLayout 的 rId1。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''            try:
                el = _copy.deepcopy(shp._element)'''
NEW = '''            if str(shp.shape_type).startswith("PICTURE"):
                try:
                    pic = slide.shapes.add_picture(io.BytesIO(shp.image.blob),
                                                   shp.left, shp.top, shp.width, shp.height)
                    bf = shp._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect")
                    if bf is not None:
                        for side in ("l", "t", "r", "b"):
                            v = bf.get(side)
                            if v:
                                setattr(pic, "crop_" + {"l": "left", "t": "top", "r": "right", "b": "bottom"}[side],
                                        int(v) / 100000.0)
                except Exception:
                    pass
                continue
            try:
                el = _copy.deepcopy(shp._element)'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("pictures via add_picture")
