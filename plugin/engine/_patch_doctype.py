# -*- coding: utf-8 -*-
"""C2 补丁：给 make_outline.py 加文档类型判断。

论文 → 背景/方法/结果/局限
会议记录/纪要 → 基本信息 / 议程 / 通报事项 / 表决与结果 / 后续安排
其他 → 通用三段

理由：骨架页名不能写死成"研究背景"，否则会议记录会被套成论文腔。
"""
import io

P = r"D:\dsh-wx\dppt-plugin\engine\make_outline.py"
s = io.open(P, encoding="utf-8").read()

DETECT = '''
MEETING_KW = ("会议记录", "会议纪要", "纪要", "议程", "主持人", "签到", "表决", "选民小组")
PAPER_KW = ("摘要", "Abstract", "关键词", "Methods", "参考文献", "Results", "Discussion")


def doc_type(text):
    if sum(1 for k in MEETING_KW if k in text) >= 3:
        return "meeting"
    if sum(1 for k in PAPER_KW if k in text) >= 3:
        return "paper"
    return "generic"


def _lines(blocks_text):
    out = []
    for line in blocks_text.split("\\n"):
        line = norm(line)
        if len(line) >= 6:
            out.append(line)
    return out


def _hits(lines, kws, maxn=3, limit=42):
    got = []
    for ln in lines:
        if any(k in ln for k in kws):
            got.append(ln[:limit])
        if len(got) >= maxn:
            break
    return got


def build_meeting(path, blocks, title):
    text = "\\n".join(blocks)
    lines = _lines(text)
    slides = []
    n = 1
    slides.append({"n": n, "kind": "cover", "layout": "cover", "purpose": title,
                   "sub": "会议记录", "notes": "由 make_outline.py 生成（meeting 分支）。"})
    n += 1

    basic = _hits(lines, ("时间", "地点", "主持", "记录人", "应到", "实到", "出席"), 3, 46)
    slides.append({"n": n, "kind": "bullets", "layout": "bullets-3",
                   "purpose": "会议基本信息",
                   "bullets": basic or ["（记录未写时间地点）"],
                   "conclusion": "会议要素齐备，程序有效。", "notes": "骨架自动生成"})
    n += 1

    agenda = _hits(lines, ("议程", "议题", "会议开始", "宣布"), 3, 46)
    slides.append({"n": n, "kind": "bullets", "layout": "bullets-3",
                   "purpose": "会议议程",
                   "bullets": agenda or ["（记录未列议程）"],
                   "conclusion": "议程经主持人说明后依次进行。", "notes": "骨架自动生成"})
    n += 1

    report = _hits(lines, ("通报", "说明", "介绍", "汇报", "产生情况"), 3, 46)
    slides.append({"n": n, "kind": "bullets", "layout": "bullets-3",
                   "purpose": "主要通报事项",
                   "bullets": report or ["（无通报事项）"],
                   "conclusion": "情况通报构成讨论的基础。", "notes": "骨架自动生成；数字需回原文核对"})
    n += 1

    vote = _hits(lines, ("表决", "通过", "同意", "反对", "弃权", "选举", "推选"), 3, 46)
    slides.append({"n": n, "kind": "bullets", "layout": "bullets-3",
                   "purpose": "表决与结果",
                   "bullets": vote or ["（记录未载表决）"],
                   "conclusion": "表决结果按记录载明。", "notes": "骨架自动生成"})
    n += 1

    nxt = _hits(lines, ("下一步", "要求", "安排", "将于", "后续"), 3, 46)
    slides.append({"n": n, "kind": "bullets", "layout": "bullets-3",
                   "purpose": "后续安排",
                   "bullets": nxt or ["（无后续安排记录）"],
                   "conclusion": "事项按分工推进。", "notes": "骨架自动生成"})
    n += 1

    slides.append({"n": n, "kind": "thanks", "layout": "thanks", "purpose": "谢谢聆听", "notes": ""})
    return {"deck": {"title": title, "source": "meeting", "cite_style": "auto"}, "slides": slides}

'''

s = s.replace("def build(path):", DETECT + "\ndef build(path):", 1)

OLD_TAIL = '''    blocks = blocks_of(path)
    sections = split_sections(blocks)
    title = title_of_doc(path, sections)
'''
NEW_TAIL = '''    blocks = blocks_of(path)
    sections = split_sections(blocks)
    title = title_of_doc(path, sections)
    kind = doc_type("\\n".join(blocks))
    if kind == "meeting":
        d = build_meeting(path, blocks, title)
        d["deck"]["doc_type"] = "meeting"
        return d
'''
assert OLD_TAIL in s
s = s.replace(OLD_TAIL, NEW_TAIL, 1)
s = s.replace('''    return {"deck": {"title": title, "source": os.path.abspath(path), "cite_style": "auto"},''',
              '''    return {"deck": {"title": title, "source": os.path.abspath(path), "cite_style": "auto",
                     "doc_type": kind},''', 1)

io.open(P, "w", encoding="utf-8").write(s)
print("doc_type added")
