# -*- coding: utf-8 -*-
"""probe 输出太吵（几十个 3×2 的碎片），改成只报有意义的图块并去重。"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\extract_figures.py"
s = io.open(P, encoding="utf-8").read()

OLD = '''        images = []
        for img in page.get_images(full=True):
            xref = img[0]
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            for r in rects:
                images.append({'''
NEW = '''        images = []
        seen = set()
        for img in page.get_images(full=True):
            xref = img[0]
            if min(img[2], img[3]) < 100:      # 3x2 这类是被拆碎的符号，直接忽略
                continue
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            for r in rects:
                if r.width < 20 or r.height < 20:
                    continue
                key = (round(r.x0), round(r.y0), round(r.x1), round(r.y1))
                if key in seen:
                    continue
                seen.add(key)
                images.append({'''
assert OLD in s
s = s.replace(OLD, NEW, 1)

# images 截断到 12 条、groups 到 8 条
s = s.replace('''            "images": images,''', '''            "images": images[:12],''', 1)
s = s.replace('''            } for c in clusters][:20],''', '''            } for c in clusters][:8],''', 1)

io.open(P, "w", encoding="utf-8").write(s)
print("probe tidied")
