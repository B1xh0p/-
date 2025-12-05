# export_json_from_output.py
# 功能：把 output/formatted_thesis.docx 解析成和「新建 文本文档.json」同结构的 JSON
# 版本：不依赖 docxlatex，公式用 OMML(XML)，图片用 Base64

import re
import json
import base64
from pathlib import Path
from collections import defaultdict, Counter

from docx import Document
from docx.oxml.ns import qn


def generate_json_from_docx(docx_path, json_path):
    docx_path = Path(docx_path)
    doc = Document(str(docx_path))

    # ---------- 1. 预处理：每个段落里的 图片(Base64) / 公式(OMML XML) ----------

    images_by_para = defaultdict(list)     # para_idx -> [data_url,...]
    equations_by_para = defaultdict(list)  # para_idx -> [omml_xml,...]

    for i, para in enumerate(doc.paragraphs):
        # ---- 图片：转成 Base64 data URL ----
        for run in para.runs:
            blips = run._element.xpath(".//*[local-name()='blip']")
            for blip in blips:
                rId = blip.get(qn("r:embed"))
                if not rId:
                    continue
                rel = doc.part.rels.get(rId)
                if not rel:
                    continue
                image_part = rel.target_part
                mime = image_part.content_type or "image/png"
                b64 = base64.b64encode(image_part.blob).decode("ascii")
                data_url = f"data:{mime};base64,{b64}"
                images_by_para[i].append(data_url)

        # ---- 公式：保留 Word 原生 OMML 的 XML ----
        omaths = para._element.xpath(".//*[local-name()='oMath']")
        for om in omaths:
            xml = getattr(om, "xml", None)
            if xml is None:
                # 兜底序列化（大部分情况下用不到）
                try:
                    from lxml import etree
                    xml = etree.tostring(om, encoding="unicode")
                except Exception:
                    xml = "<oMath/>"
            equations_by_para[i].append(xml)

    # ---------- 2. 把整篇文档拆成按顺序的“块”：段落 / 表格 ----------

    body = doc.element.body
    para_idx = 0
    tbl_idx = 0
    blocks = []  # [(kind, idx)], kind: 'p' or 'tbl'

    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            blocks.append(("p", para_idx))
            para_idx += 1
        elif child.tag.endswith("}tbl"):
            blocks.append(("tbl", tbl_idx))
            tbl_idx += 1

    print("总段落数:", len(doc.paragraphs),
          "总表格数:", len(doc.tables),
          "块统计:", Counter(k for k, _ in blocks))

    # ---------- 3. 树节点定义：章节 / 小节 / 小小节 ----------

    class Node:
        def __init__(self, level, title):
            self.level = level          # 1 / 2 / 3
            self.title = title          # 标题文本
            self.children = []          # 子节点
            self.blocks = []            # 属于该节点的 (kind, idx) 块

    def heading_level(style_name: str):
        """根据样式名判断是几级标题：Heading 1/2/3 或 标题 1/2/3"""
        m = re.match(r"Heading (\d+)", style_name)
        if m:
            return int(m.group(1))
        m = re.match(r"标题\s*(\d+)", style_name)
        if m:
            return int(m.group(1))
        return None

    chapters_all = []                 # 所有一级标题节点
    current = {1: None, 2: None, 3: None}  # 当前所在 1/2/3 级标题

    # ---------- 4. 一遍扫描：建树 + 把段落/表格挂到对应节点 ----------

    for kind, idx in blocks:
        if kind == "p":
            para = doc.paragraphs[idx]
            text = (para.text or "").strip()
            style_name = para.style.name or ""
            lvl = heading_level(style_name)

            if lvl is not None and text:
                # 标题段
                node = Node(lvl, text)

                if lvl == 1:
                    chapters_all.append(node)
                else:
                    parent = current.get(lvl - 1)
                    if parent is None:
                        chapters_all.append(node)
                    else:
                        parent.children.append(node)

                current[lvl] = node
                for k in list(current.keys()):
                    if k > lvl:
                        current[k] = None
            else:
                # 普通正文块，挂到“当前最深”的标题下面
                target = current.get(3) or current.get(2) or current.get(1)
                if target is not None and (
                    text or images_by_para[idx] or equations_by_para[idx]
                ):
                    target.blocks.append((kind, idx))

        elif kind == "tbl":
            target = current.get(3) or current.get(2) or current.get(1)
            if target is not None:
                target.blocks.append((kind, idx))

    # ---------- 5. 只保留真正的“第X章 …” ----------
    real_chapters = []
    for chap in chapters_all:
        name = chap.title.strip()
        if re.match(r"第[一二三四五六七八九十]+章", name):
            real_chapters.append(chap)

    # ---------- 6. 把树结构转换成目标 JSON 结构 ----------
    result = []

    for chap_idx, chap in enumerate(real_chapters):
        chap_obj = {
            "name": chap.title,   # 例如 "第一章 ……"
            "outline": []
        }

        # 二级小节（1.1 / 1.2 / …）
        sections = chap.children or []
        for sec_idx, sec in enumerate(sections):
            sec_obj = {
                "name": sec.title,
                "id": f"id_{chap_idx + 2}_{sec_idx}",  # 模仿示例里的 id_2_0 / id_3_1 ...
                "form": "0",
                "formula": "0",
                "code": "0",
                "picture": "0",
                "outline": [],
            }

            # 有三级标题就用三级做叶子；没有就让二级自己做叶子
            subsecs = sec.children or [sec]

            for sub in subsecs:
                has_table = False
                has_picture = False
                has_formula = False

                sentences = []      # 对应示例里的 sentence 数组
                content_parts = []  # 拼接成 content 文本

                for kind, idx in sub.blocks:
                    if kind == "p":
                        para = doc.paragraphs[idx]
                        text = (para.text or "").strip()
                        if text:
                            sentences.append({"type": "0", "list": [text]})
                            content_parts.append(text)

                        # 公式：type = "2"，list 里放 OMML XML
                        if equations_by_para[idx]:
                            has_formula = True
                            for xml in equations_by_para[idx]:
                                sentences.append({
                                    "type": "2",
                                    "list": [xml]    # 这里是真实公式内容
                                })

                        # 图片：type = "4"，list 里是 dataURL(Base64)
                        if images_by_para[idx]:
                            has_picture = True
                            sentences.append({
                                "type": "4",
                                "list": images_by_para[idx]
                            })

                    elif kind == "tbl":
                        table = doc.tables[idx]

                        rows = []
                        for row in table.rows:
                            cells = [(c.text or "").strip() for c in row.cells]
                            rows.append(cells)

                        if rows:
                            has_table = True

                            header = rows[0]
                            rest = rows[1:]

                            def make_line(cells):
                                return "| " + " | ".join(cells) + " |"

                            header_line = make_line(header)
                            seps = ["-" * max(3, len(c)) for c in header]
                            sep_line = "| " + " | ".join(seps) + " |"
                            row_lines = [make_line(r) for r in rest]

                            md_table = "\n".join(
                                [header_line, sep_line] + row_lines
                            )

                            sentences.append({
                                "type": "1",
                                "list": [md_table],
                                "content": rows
                            })

                            content_parts.append(header_line)

                if not sentences:
                    continue

                content_str = "\n\n".join(content_parts).strip()
                leaf_obj = {
                    "sentence": sentences,
                    "code": "0",
                    "form": "1" if has_table else "0",
                    "wordCount": len(content_str),
                    "name": sub.title,
                    "formula": "1" if has_formula else "0",
                    "picture": "1" if has_picture else "0",
                    "content": content_str + "\n\n",
                }

                sec_obj["outline"].append(leaf_obj)

                # 把小节里的标记往上一层“或”一下
                if has_table:
                    sec_obj["form"] = "1"
                if has_formula:
                    sec_obj["formula"] = "1"
                if has_picture:
                    sec_obj["picture"] = "1"

            chap_obj["outline"].append(sec_obj)

        result.append(chap_obj)

    # ---------- 7. 写出 JSON ----------
    json_path = Path(json_path)
    json_path.parent.mkdir(parents=True, exist_ok=True)

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"JSON 已生成: {json_path}")
    return result


if __name__ == "__main__":
    base = Path(__file__).resolve().parent
    # 默认用排好版后的 output 文件
    docx_path = base / "output" / "formatted_thesis.docx"
    json_path = base / "output" / "formatted_thesis.json"

    generate_json_from_docx(docx_path, json_path)
