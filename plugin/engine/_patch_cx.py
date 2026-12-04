# -*- coding: utf-8 -*-
"""auto_profile 的 CX/CW 要除以 K 还原成"设计英寸"。

原因：layout 占位符几何是画布英寸（20in 画布上 17.1in），而 build 里 Inches() 会乘 K，
于是 17.1*1.5=25.66in，标题溢出画布。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''    if cx is None or cw < 0.60 * sw:      # 标题占位符过窄时退回整幅内容区
        cx, cw = 0.06 * sw, 0.88 * sw'''
NEW = '''    _k = sw / 13.333
    if cx is None or cw < 0.60 * sw:      # 标题占位符过窄时退回整幅内容区
        cx, cw = 0.06 * 13.333, 0.88 * 13.333
    else:
        cx, cw = cx / _k, cw / _k          # 画布英寸 → 设计英寸（build 里还要乘 K）'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("cx/cw normalised")
