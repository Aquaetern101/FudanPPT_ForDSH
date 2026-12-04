# -*- coding: utf-8 -*-
"""--auto 全面化：遇到"空版式"模板先自动补母版，再按模板标题带定位。

三件事：
1) ensure_design()：版式里没有一个非占位符形状 → 调 prepare_template.build_prepared
   生成临时模板（再把设计搬进版式 0/1），然后照常出稿。第二批 18 套都走这条路。
2) 标题位置 TITLE_TOP 用 prepared 量到的 title_zone（除以 K）。
3) 正文区整体下移 BODY_DY = content_zone.top/K - 1.45，让图/支撑句落在模板留白里。
"""
import io

TARGETS = [
    r"D:\dsh-wx\dppt-plugin\engine\build_deck.py",
    r"D:\dsh-wx\fudan-ppt\02-build\build_deck.py",
]

FUNC = '''
def ensure_design(path):
    """版式里若没有装饰形状（设计全画在幻灯片上），先把它搬进版式再出稿。"""
    try:
        prs = Presentation(path)
        deco = sum(1 for lay in prs.slide_layouts for sh in lay.shapes if not sh.is_placeholder)
        if deco > 0:
            return path, None
        import tempfile
        import prepare_template as PT
        out = os.path.join(tempfile.gettempdir(), "dppt-prepared-%d.pptx" % (abs(hash(path)) % 10 ** 8))
        meta = PT.build_prepared(path, out)
        return out, meta
    except Exception:
        return path, None


'''

for p in TARGETS:
    s = io.open(p, encoding="utf-8").read()
    if "def ensure_design(" not in s:
        s = s.replace("def main():", FUNC + "def main():", 1)

    # main：auto 分支里先补母版
    OLD = '''        prof = auto_profile(args.template)
        prof_name = "auto"'''
    NEW = '''        tpl_path, meta = ensure_design(args.template)
        if meta:
            print("检测到空版式：已把设计搬进版式（封面取 p%d，正文取 p%d）"
                  % (meta.get("cover_slide", 0) + 1, meta.get("body_slide", 0) + 1))
            args.template = tpl_path
        prof = auto_profile(tpl_path)
        prof_name = "auto"
        if meta:
            _k = prof["canvas"][0] / 13.333
            if meta.get("title_zone"):
                prof["title_top"] = round(meta["title_zone"][1] / _k, 3)
            if meta.get("content_zone"):
                prof["body_dy"] = round(meta["content_zone"][1] / _k - 1.45, 3)'''
    if OLD in s:
        s = s.replace(OLD, NEW, 1)

    # BODY_DY 全局与 BY()
    if "BODY_DY" not in s:
        s = s.replace('K = 1.0', 'K = 1.0\nBODY_DY = 0.0', 1)
        s = s.replace('''def Inches(v):  # noqa: N802
    return Emu(int(_BASE_INCHES(v) * K))''',
                      '''def Inches(v):  # noqa: N802
    return Emu(int(_BASE_INCHES(v) * K))


def BY(v):
    """正文纵向带：按模板内容区整体下移。"""
    return Emu(int(_BASE_INCHES(v + BODY_DY) * K))''', 1)

    for a, b in [("Inches(1.45), zone_h", "BY(1.45), zone_h"),
                 ("Inches(4.55)", "BY(4.55)"),
                 ("Inches(4.86)", "BY(4.86)"),
                 ("Inches(5.92)", "BY(5.92)"),
                 ("Inches(6.05)", "BY(6.05)")]:
        s = s.replace(a, b)

    # main 里把 BODY_DY 写进 globals
    if 'globals()["BODY_DY"]' not in s:
        s = s.replace('    globals()["THANKS_TEXT"] = prof.get("thanks_text", "致谢")',
                      '    globals()["THANKS_TEXT"] = prof.get("thanks_text", "致谢")\n'
                      '    globals()["BODY_DY"] = float(prof.get("body_dy", 0.0) or 0.0)', 1)

    io.open(p, "w", encoding="utf-8").write(s)
    print("patched", p)
