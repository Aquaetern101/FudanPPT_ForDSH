# -*- coding: utf-8 -*-
"""auto 分支里，只要走过 prepare，就必须钉死 body_layout=1 / cover_layout=0。

原因：prepare 把封面设计搬进版式 0、正文设计搬进版式 1；而 auto_profile 按"占位符多少"挑版式，
在 08/16/17/18 这类模板上挑到了 0 —— 正文页于是套的是封面设计，正文版式白搬一场。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''        if meta:
            _k = prof["canvas"][0] / 13.333'''
NEW = '''        if meta:
            # prepare 的约定：版式 0 = 封面设计，版式 1 = 正文设计
            prof["cover_layout"] = 0
            prof["body_layout"] = 1
            prof["thanks_layout"] = 0
            _k = prof["canvas"][0] / 13.333'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("body_layout pinned to 1 when prepared")
