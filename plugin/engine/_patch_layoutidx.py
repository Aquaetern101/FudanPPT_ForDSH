# -*- coding: utf-8 -*-
"""单版式模板只有 layout 0，pin 到 1 会越界；改为按 single_layout 决定。"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"
s = io.open(P, encoding="utf-8").read()
OLD = '''            prof["cover_layout"] = 0
            prof["body_layout"] = 1
            prof["thanks_layout"] = 0'''
NEW = '''            prof["cover_layout"] = 0
            prof["body_layout"] = 0 if meta.get("single_layout") else 1
            prof["thanks_layout"] = 0'''
assert OLD in s
s = s.replace(OLD, NEW, 1)
io.open(P, "w", encoding="utf-8").write(s)
print("body_layout fixed for single-layout")
