# -*- coding: utf-8 -*-
"""母版模式出稿器 v2：按"每套一份配置"排 13 页。

配置放 engine/master_cfg/<模板文件名>.json：
{
  "layouts": {"cover": 0, "toc": 1, "sect": 2, "body": 4, "ending": 3},
  "font": "思源黑体 CN",
  "title_pt": 46, "sect_pt": 44, "toc_pt": 40, "body_pt": 36, "meta_pt": 14,
  "cover": {"title_idx": 0, "extra": {"13": "汇报人：XXX", "14": "2026.11"}},
  "toc": {"x": 0.12, "y": 0.44, "w": 0.66, "step": 0.115, "h": 0.10},
  "sect": {"title_idx": 0, "part_idx": 13},
  "body": {"title_idx": 0, "text_idx": 1, "text_w": 0.48,
           "fig_x": 0.54, "fig_y": 2.55, "fig_w": 0.40},
  "ending": {"text": false},
  "plan": ["cover","toc","sect","body","body","sect","body","body","sect","body","body","body","ending"]
}
比例字段都是占画布的比值（x/w 对宽，y/h/step/fig_y 对高，fig_x/fig_w 对宽）。

没配置时报错，并在提示里给出该写哪个文件——不再猜。
"""
import argparse
import json
import os
import sys

from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
HERE = os.path.dirname(os.path.abspath(__file__))
CFG_DIR = os.path.join(HERE, "master_cfg")

TOC = ["研究起点", "建库流程", "筛选结果", "适用边界"]
SECTS = ["研究起点", "建库流程", "筛选结果"]
BODY = [
    ("相似性搜索的边界", "BLAST 只命中 85 条，够不着远缘组合。",
     "组合空间达 10¹⁴，同源索引在这里失效；深度突变扫描能给出逐位点功能分数，可以拿它排序。", None),
    ("逐位点功能分数", "1660 个单点替换的深度突变扫描。",
     "实验只覆盖单点，组合效应测不到；把单点分数作位置先验、跨菌取最大适应度，才能外推到组合位点。", "fig_p3.png"),
    ("用功能排序空间", "按 seed score 排序，高分位点建 6mer/10mer 查询。",
     "同源检索按 identity 排序，与功能无关；高分位点落在外环与朝外 β 片层，与已知侵染决定区吻合。", "fig_p5.png"),
    ("四步建库闭环", "把 10¹⁴ 的组合空间压到可合成的规模。",
     "穷举不可行，只能按功能先验剪枝：61,017 个结构蛋白检索 3,411,506 个 6mer 与 166,210 个 10mer，得 19,109 条基序。", "fig_p6.png"),
    ("一万九千条基序", "15,561 条 6mer 与 3,549 条 10mer，平均 5.28 个突变。",
     "候选与天然序列差得远、功能未知；芯片合成整库、植入 T7 实测，才把「像不像」换成「能不能用」。", "fig_p7.png"),
    ("实测筛出功能集", "92.3% 可检出，24.5% 至少在一个宿主有活性。",
     "活性依赖宿主与条件；20 个宿主并行筛选，O121 在 0–2% NaCl 下可被救活。", "fig_p9.png"),
    ("依赖实验底座", "功能先验把搜索从相似性推向可设计性。",
     "没有逐位点功能分数，种子无从谈起；每换一个体系都要重建底座，迁移成本是主要约束。", None),
]


def set_font(run, size, bold=False, font=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    if font:
        run.font.name = font
        rPr = run._r.get_or_add_rPr()
        for tag in ("ea", "cs"):
            el = rPr.find(A + tag)
            if el is None:
                el = etree.SubElement(rPr, A + tag)
            el.set("typeface", font)


def rgb(v):
    if not v:
        return None
    v = str(v).lstrip("#").upper()
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def put(shape, lines, pt, bold=False, font=None, color=None):
    if isinstance(lines, str):
        lines = lines.split("\n")
    tf = shape.text_frame
    tf.word_wrap = True
    for p in list(tf.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    for i, s in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        for r in list(para.runs):            # 先清掉原有 run，否则重复写会拼在一起
            r._r.getparent().remove(r._r)
        run = para.add_run()
        run.text = s
        set_font(run, pt, bold, font)
        if color is not None:
            run.font.color.rgb = color


def set_box(shape, x, y, w, h):
    shape.left, shape.top = Emu(int(x * 914400)), Emu(int(y * 914400))
    shape.width, shape.height = Emu(int(w * 914400)), Emu(int(h * 914400))


def tbox(slide, x, y, w, h):
    return slide.shapes.add_textbox(Emu(int(x * 914400)), Emu(int(y * 914400)),
                                    Emu(int(w * 914400)), Emu(int(h * 914400)))


def drop_empty(slide):
    for s in list(slide.shapes):
        if s.is_placeholder and not (s.has_text_frame and s.text_frame.text.strip()) \
                and s._element.find(".//" + A + "blip") is None \
                and not str(s.shape_type).startswith("PICTURE"):
            s._element.getparent().remove(s._element)


def ph_by_idx(slide, idx):
    for s in slide.shapes:
        if s.is_placeholder and s.placeholder_format.idx == idx:
            return s
    return None


def cfg_path(template):
    stem = os.path.splitext(os.path.basename(template))[0]
    return os.path.join(CFG_DIR, stem + ".json")


def build(template, out, slides_json=None, figdir=None):
    figdir = figdir or os.path.join(HERE, "figs")
    p = cfg_path(template)
    if not os.path.exists(p):
        raise SystemExit("这套模板还没有配置，请写：%s" % p)
    cfg = json.load(open(p, encoding="utf-8-sig"))

    prs = Presentation(template)
    W, H = prs.slide_width / 914400, prs.slide_height / 914400
    lays = list(prs.slide_layouts)
    for sld in list(prs.slides._sldIdLst):
        rid = sld.get(RID)
        if rid:
            prs.part.drop_rel(rid)
        prs.slides._sldIdLst.remove(sld)

    L = cfg["layouts"]
    # 版式里写死的文字（如节标题里的静态「01」）先清空，否则每页都长一样
    for key, texts in (cfg.get("clear_layout_texts") or {}).items():
        lay = lays[L[key]]
        for shp in lay.shapes:
            if shp.has_text_frame and shp.text_frame.text.strip() in texts:
                for para in shp.text_frame.paragraphs:
                    for run in para.runs:
                        run.text = ""
    plan = cfg.get("plan") or ["cover", "toc", "sect", "body", "ending"]

    # 母版模式目前只认模板内置的示例结构（TOC / SECTS / BODY 常量 + cfg.plan）。
    # 以前传进来的 --slides 只取 deck.title，页数和内容全被忽略，却照样报成功 ——
    # 那是把错误内容当成果交付，比失败更糟，这里直接失败。
    sample = os.path.abspath(os.path.join(HERE, "slides-sciadv.json"))
    if slides_json and os.path.exists(slides_json) and os.path.abspath(slides_json) != sample:
        try:
            _n = len(json.load(open(slides_json, encoding="utf-8-sig")).get("slides") or [])
        except Exception:
            _n = 0
        raise SystemExit(
            "母版模式（profile=master）暂不支持自定义大纲。\n"
            "你给的大纲有 %d 页，这套模板只会按内置的 %d 页示例结构生成（内容来自插件里的 Science Advances 示例），"
            "与你的大纲无关。\n"
            "要么改用第一批模板（build_deck，走 slides[]），要么等母版 dispatcher 上线。\n"
            "为避免交付错误内容，本次已中止，不生成 pptx。" % (_n, len(plan)))
    title = "深度突变扫描引导的宏基因组基序挖掘"
    if slides_json and os.path.exists(slides_json):
        try:
            title = json.load(open(slides_json, encoding="utf-8-sig")).get("deck", {}).get("title") or title
        except Exception:
            pass

    font = cfg.get("font")
    sec = bi = 0
    for kind in plan:
        s = prs.slides.add_slide(lays[L[kind]])

        if kind == "cover":
            cv = cfg.get("cover", {})
            t = ph_by_idx(s, cv.get("title_idx", 0))
            if t is not None:
                put(t, title, cfg["title_pt"], True, font, rgb(cv.get("color")))
            if cv.get("subtitle") and cv.get("subtitle_idx") is not None:
                sub = ph_by_idx(s, cv["subtitle_idx"])
                if sub is not None:
                    put(sub, cv["subtitle"], cv.get("subtitle_pt", 20), False, font,
                        rgb(cv.get("subtitle_color") or cv.get("color")))
            for idx, txt in (cfg.get("cover", {}).get("extra") or {}).items():
                shp = ph_by_idx(s, int(idx))
                if shp is not None:
                    put(shp, txt, cfg.get("meta_pt", 14), False, font)

        elif kind == "toc":
            toc = cfg["toc"]
            for k, item in enumerate(TOC):
                put(tbox(s, toc["x"] * W, (toc["y"] + k * toc["step"]) * H,
                         toc["w"] * W, toc["h"] * H),
                    "%02d    %s" % (k + 1, item), cfg["toc_pt"], False, font,
                    rgb((cfg.get("toc") or {}).get("color")))

        elif kind == "sect":
            name = SECTS[min(sec, len(SECTS) - 1)]
            sc = cfg.get("sect", {})
            t = ph_by_idx(s, sc.get("title_idx", 0))
            if t is not None:
                if sc.get("number_in_title") and sc.get("part_idx") is None and not sc.get("part_box"):
                    pass
                put(t, name, cfg["sect_pt"], True, font, rgb(sc.get("color")))
                if sc.get("title_dy"):                      # 只做竖直偏移，水平仍由版式决定
                    set_box(t, t.left / 914400, t.top / 914400 + sc["title_dy"] * H,
                            t.width / 914400, t.height / 914400)
            pidx = cfg.get("sect", {}).get("part_idx")
            if pidx is not None:
                part = ph_by_idx(s, pidx)
                if part is not None:
                    put(part, str(sec + 1), cfg["sect_pt"], True, font, rgb(sc.get("color")))
            elif cfg.get("sect", {}).get("part_box"):
                pb = cfg["sect"]["part_box"]
                shp = tbox(s, pb["x"] * W, pb["y"] * H, pb["w"] * W, pb["h"] * H)
                put(shp, "%02d" % (sec + 1), pb.get("pt", cfg["sect_pt"]), True, font,
                    rgb(sc.get("color")))
                if pb.get("center"):
                    from pptx.enum.text import PP_ALIGN
                    for para in shp.text_frame.paragraphs:
                        para.alignment = PP_ALIGN.CENTER
            elif cfg.get("sect", {}).get("number_in_title") and t is not None:
                put(t, "%02d   %s" % (sec + 1, name), cfg["sect_pt"], True, font,
                    rgb(sc.get("color")))
            sec += 1

        elif kind == "body":
            head, lead, para, fig = BODY[min(bi, len(BODY) - 1)]
            bi += 1
            b = cfg["body"]
            if b.get("mode") == "custom":
                # 版式没有可用的标题/正文占位符时，按配置比例自建三块文字
                tw = b.get("text_w", 0.46) if fig else b.get("text_w_no_fig", 0.86)
                col = rgb(b.get("color"))
                for key, text, pt, bold in (("title_box", head, b.get("title_pt", cfg["title_pt"]), True),
                                            ("lead_box", lead, b.get("lead_pt", 17), True),
                                            ("rest_box", [para], b.get("rest_pt", 15), False)):
                    bb = b[key]
                    shp = tbox(s, bb["x"] * W, bb["y"] * H, tw * W, bb["h"] * H)
                    put(shp, text, pt, bold, font, rgb(b.get("title_color")) if bold else col)
                if fig and figdir:
                    fp = os.path.join(figdir, fig)
                    if os.path.exists(fp):
                        from PIL import Image as _Img
                        iw, ih = _Img.open(fp).size
                        fw = b["fig_w"] * W
                        fh = fw * ih / iw
                        room = H - b["fig_y"] * H - 0.25
                        if fh > room:
                            fh = room
                            fw = fh * iw / ih
                        s.shapes.add_picture(fp, Emu(int(b["fig_x"] * W * 914400)),
                                             Emu(int(b["fig_y"] * H * 914400)),
                                             Emu(int(fw * 914400)), Emu(int(fh * 914400)))
                drop_empty(s)
                continue
            t = ph_by_idx(s, b["title_idx"])
            if t is not None:
                put(t, head, b.get("title_pt", cfg["title_pt"] * 0.8), True, font)
            body = ph_by_idx(s, b["text_idx"])
            if body is not None:
                x, y = body.left / 914400, body.top / 914400
                w, h = body.width / 914400, body.height / 914400
                new_w = b.get("text_w", 0.48) * W if fig else w
                new_h = min(h, b["text_bottom"] * H - y) if b.get("text_bottom") else h
                if (new_w, new_h) != (w, h):
                    set_box(body, x, y, new_w, new_h)
                put(body, [lead, "", para], cfg["body_pt"], False, font)
            if fig and figdir:
                fp = os.path.join(figdir, fig)
                if os.path.exists(fp):
                    from PIL import Image as _Img
                    iw, ih = _Img.open(fp).size
                    fw = b["fig_w"] * W
                    fh = fw * ih / iw
                    room = H - b["fig_y"] * H - 0.45      # 底部留白
                    if fh > room:                          # 超高就按高度缩，不裁图
                        fh = room
                        fw = fh * iw / ih
                    s.shapes.add_picture(fp, Emu(int(b["fig_x"] * W * 914400)),
                                         Emu(int(b["fig_y"] * H * 914400)),
                                         Emu(int(fw * 914400)), Emu(int(fh * 914400)))

        else:
            e = cfg.get("ending", {})
            ph = ph_by_idx(s, e.get("title_idx", 0))
            if e.get("phrase") and ph is not None:          # 用版式自带标题占位符
                put(ph, e["phrase"], e.get("pt", cfg["sect_pt"]), True, font)
            elif e.get("text"):
                put(tbox(s, 0.2 * W, 0.42 * H, 0.6 * W, 0.14 * H), "敬请批评指正",
                    cfg["title_pt"] * 0.8, True, font)

        drop_empty(s)

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    prs.save(out)
    print("saved %s slides %d (cfg %s)" % (out, len(prs.slides), os.path.basename(p)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--slides")
    ap.add_argument("--figdir")
    a = ap.parse_args()
    build(a.template, a.out, a.slides, a.figdir)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
