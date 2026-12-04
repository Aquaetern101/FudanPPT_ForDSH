# -*- coding: utf-8 -*-
"""真凶：封面那几个字（复/旦/大/学…）是"文字填充图片"——`<a:rPr><a:blipFill><a:blip r:embed="gradientImg1"/>`。
源关系 id 叫 `gradientImg1`（不规范，且只存在于源幻灯片的 rels 里）。复制到新幻灯片时，
如果重绑失败就把 r:embed 删了，留下一个没有 embed 的 `<a:blip/>` → 架构非法 → 打不开。

修法：重绑失败后做一次悬挂清理：
- `<a:blip>` 没有 r:embed → 删掉它的父 `<a:blipFill>`；
- `<p:tags>` 没有 r:id → 删掉它的父 `<p:custDataLst>`。
"""
import io

PREP = r"D:\dsh-wx\dppt-plugin\engine\prepare_template.py"
BUILD = r"D:\dsh-wx\dppt-plugin\engine\build_deck.py"

CLEAN = '''

def cleanup_dangling(el):
    """删掉因关系重绑失败而变成非法的空引用。"""
    def _drop(node, parent_tag):
        parent = node.getparent()
        if parent is not None and parent.tag.split("}")[-1] == parent_tag:
            gp = parent.getparent()
            if gp is not None:
                gp.remove(parent)

    for node in list(el.iter()):
        tag = node.tag.split("}")[-1]
        if tag == "blip":
            if not node.get("r:embed") and not any(k.endswith("}embed") for k in node.attrib):
                _drop(node, "blipFill")
        elif tag == "tags":
            if not any(k.endswith("}id") for k in node.attrib):
                _drop(node, "custDataLst")
'''

# ---------- prepare_template ----------
s = io.open(PREP, encoding="utf-8").read()
if "def cleanup_dangling(" not in s:
    s = s.replace("\ndef copy_shape(", CLEAN + "\ndef copy_shape(", 1)
    s = s.replace('''            if new_rid:
                node.set(attr, new_rid)
            else:
                node.attrib.pop(attr, None)
    spTree.append(el)''', '''            if new_rid:
                node.set(attr, new_rid)
            else:
                node.attrib.pop(attr, None)
    cleanup_dangling(el)
    spTree.append(el)''', 1)
    io.open(PREP, "w", encoding="utf-8").write(s)
    print("prepare cleaned")

# ---------- build_deck ----------
b = io.open(BUILD, encoding="utf-8").read()
if "def cleanup_dangling(" not in b:
    b = b.replace("\ndef stamp_design(", CLEAN + "\ndef stamp_design(", 1)
    b = b.replace('''                        except Exception:
                            node.attrib.pop(attr, None)
                spTree.insert(pos, el)''', '''                        except Exception:
                            node.attrib.pop(attr, None)
                cleanup_dangling(el)
                spTree.insert(pos, el)''', 1)
    io.open(BUILD, "w", encoding="utf-8").write(b)
    print("build cleaned")
