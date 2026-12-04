# -*- coding: utf-8 -*-
"""把 NS_R 常量放回模块级（上一步切片时被吞掉了）。"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
s = io.open(P, encoding="utf-8").read()
NS_LINE = 'NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"'
if NS_LINE not in s:
    s = s.replace("def copy_shape(", NS_LINE + "\n\n\ndef copy_shape(", 1)
io.open(P, "w", encoding="utf-8").write(s)
print("has NS_R:", NS_LINE in s)
