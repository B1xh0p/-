"""
论文自动排版系统 - 核心实现（完整版，支持图片/表格/Claude）

功能：
1. 解析原始 docx：段落、标题层级、图片、表格、公式等
2. 结构识别：
   - 规则 + （可选）Claude AI 结合
   - 识别标题、摘要、关键词、章节、结论、参考文献位置
3. 模板映射：
   - 按原文顺序把段落写入学校模板
   - 自动套用标题 / 正文 / 参考文献等样式
   - 清空模板自带正文和表格，只保留节/页眉页脚/样式
4. 回填元素：
   - 图片：按原段落位置插入，复制 <w:drawing> 保持大小和环绕
   - 表格：按原段落位置插入，复制 <w:tbl> 保持格式
   - 公式：复制 OMML 节点
"""

from __future__ import annotations

import io
import json
import os
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches


# ============================================================
# 1. 文档解析：把原始 docx 拆成结构化数据
# ============================================================


class DocumentParser:
    def __init__(self, docx_path: str):
        self.docx_path = docx_path
        self.doc = Document(docx_path)

    # ---------- 对外入口 ----------

    def parse(self) -> Dict[str, Any]:
        """统一的解析结果入口"""

        return {
            "metadata": self._extract_metadata(),
            "structure": self._extract_structure(),
            "content": self._extract_content(),
            "images": self._extract_images(),
            "tables": self._extract_tables(),
            "equations": self._extract_equations(),
            "footnotes": self._extract_footnotes(),
        }

    # ---------- 元数据 ----------

    def _extract_metadata(self) -> Dict[str, Any]:
        core = self.doc.core_properties
        return {
            "title": core.title,
            "author": core.author,
            "subject": core.subject,
            "created": core.created,
        }

    # ---------- 标题大纲（Heading 1/2/3 …） ----------

    def _extract_structure(self) -> List[Dict[str, Any]]:
        structure: List[Dict[str, Any]] = []
        for i, para in enumerate(self.doc.paragraphs):
            name = para.style.name or ""
            if name.startswith("Heading"):
                try:
                    level = int(name.split()[-1])
                except ValueError:
                    level = 1
                structure.append(
                    {
                        "index": i,
                        "level": level,
                        "text": para.text.strip(),
                    }
                )
        return structure

    # ---------- 段落内容 ----------

    def _extract_content(self) -> List[Dict[str, Any]]:
        content: List[Dict[str, Any]] = []
        for i, para in enumerate(self.doc.paragraphs):
            runs_info = []
            for run in para.runs:
                runs_info.append(
                    {
                        "text": run.text,
                        "bold": run.bold,
                        "italic": run.italic,
                        "underline": run.underline,
                    }
                )
            content.append(
                {
                    "index": i,
                    "text": para.text,
                    "style": para.style.name if para.style else "",
                    "runs": runs_info,
                }
            )
        return content

    # ---------- 图片 ----------

    def _extract_images(self) -> List[Dict[str, Any]]:
        """
        提取图片:
        - blob: 图片二进制
        - paragraph_index: 图片所在段落序号
        - width/height: 备用宽高 (英寸)
        - drawing: 原始 <w:drawing> 节点, 用来 1:1 还原格式
        """
        images: List[Dict[str, Any]] = []

        # 建立 rId -> image part 的映射
        rel_map: Dict[str, Any] = {}
        for rel in self.doc.part.rels.values():
            try:
                if "image" in rel.target_ref:
                    rel_map[rel.rId] = rel.target_part
            except Exception:
                continue

        # 按段落顺序扫描所有 blip, 每遇到一次就生成一条图片记录
        for i, para in enumerate(self.doc.paragraphs):
            for run in para.runs:
                blips = run._element.xpath(".//*[local-name()='blip']")
                for blip in blips:
                    rId = blip.get(qn("r:embed"))
                    if not rId:
                        continue
                    part = rel_map.get(rId)
                    if part is None:
                        continue

                    width = None
                    height = None
                    try:
                        extent_nodes = blip.xpath(
                            "ancestor::*[local-name()='inline' or local-name()='anchor'][1]"
                            "/*[local-name()='extent']"
                        )
                        if extent_nodes:
                            ex = extent_nodes[0]
                            width = int(ex.get("cx")) / 914400.0  # EMU -> inch
                            height = int(ex.get("cy")) / 914400.0
                    except Exception:
                        pass

                    # 保存原始的 <w:drawing> 整个节点, 后面直接搬过去
                    drawing_el = None
                    try:
                        drawing_anc = blip.xpath("ancestor::*[local-name()='drawing'][1]")
                        if drawing_anc:
                            drawing_el = deepcopy(drawing_anc[0])
                    except Exception:
                        drawing_el = None

                    images.append(
                        {
                            "rId": rId,
                            "content_type": part.content_type,
                            "file_name": str(part.partname),
                            "blob": part.blob,
                            "paragraph_index": i,
                            "width": width,
                            "height": height,
                            "drawing": drawing_el,
                        }
                    )

        return images

    # ---------- 表格：记录表格出现在第几个段落之后 + 原始 <w:tbl> ----------

    def _extract_tables(self) -> List[Dict[str, Any]]:
        """
        返回列表，每个元素：
        {
            "index": 表格在 Document.tables 中的索引,
            "rows": 行数,
            "cols": 列数,
            "anchor_paragraph_index": 表格前面的段落 index（caption 通常在这里）,
            "tbl_element": <w:tbl> 的深拷贝
        }
        """
        tables: List[Dict[str, Any]] = []

        body = self.doc.element.body
        para_idx = -1  # 当前走到了第几个段落（对应 self.doc.paragraphs 的索引）
        tbl_idx = 0

        for child in body.iterchildren():
            tag = child.tag
            if tag.endswith("}p"):  # Paragraph
                para_idx += 1
            elif tag.endswith("}tbl"):  # Table
                if tbl_idx < len(self.doc.tables):
                    t = self.doc.tables[tbl_idx]
                    rows = len(t.rows)
                    cols = len(t.columns)
                else:
                    rows = cols = 0
                tables.append(
                    {
                        "index": tbl_idx,
                        "rows": rows,
                        "cols": cols,
                        "anchor_paragraph_index": para_idx,  # 表格跟在这个段落后
                        "tbl_element": deepcopy(child),
                    }
                )
                tbl_idx += 1

        return tables

    # ---------- 公式（OMML + OLE） ----------

    def _extract_equations(self) -> List[Dict[str, Any]]:
        equations: List[Dict[str, Any]] = []
        for i, para in enumerate(self.doc.paragraphs):
            # 1) OMML 公式
            omath_elements = para._element.xpath(".//*[local-name()='oMath']")
            for omath in omath_elements:
                xml_text = omath.xml if hasattr(omath, "xml") else ""
                equations.append(
                    {
                        "type": "omml",
                        "paragraph_index": i,
                        "xml_element": omath,
                        "xml_text": xml_text,
                    }
                )

            # 2) MathType / OLE 公式（用文字标记）
            for run in para.runs:
                if "Object" in (run.text or ""):
                    equations.append(
                        {
                            "type": "ole_equation",
                            "paragraph_index": i,
                            "text": run.text,
                        }
                    )
        return equations

    # ---------- 脚注（这里简单占位） ----------

    def _extract_footnotes(self) -> List[Dict[str, Any]]:
        return []


# ============================================================
# 2. 内容结构识别：规则 + （可选）Claude
# ============================================================


class ContentAnalyzer:
    """
    负责从解析结果中识别标题、摘要、关键词、章节、结论、参考文献等结构。
    - 如果提供 ANTHROPIC_API_KEY，则尝试用 Claude 做结构识别
    - 如果没有 Key，或调用失败，则退回规则分析
    """

    def __init__(self, api_key: Optional[str] = None):
        self.api_key = api_key

    # ---------- 对外主入口 ----------

    def analyze_structure(self, parsed_data: Dict[str, Any]) -> Dict[str, Any]:
        rule_result = self._rule_based_structure(parsed_data)

        if not self.api_key:
            print("  [AI] 未提供 Claude API Key，使用规则结构。")
            return rule_result

        try:
            ai_result = self._analyze_with_claude(parsed_data)
        except Exception as e:
            print(f"  [AI] 调用 Claude 失败，使用规则结构。原因: {e}")
            return rule_result

        # 合并 AI 结果和规则结果：AI 有值的字段覆盖规则
        merged = rule_result.copy()

        def _int_or_none(v):
            try:
                return int(v) if v is not None else None
            except Exception:
                return None

        if isinstance(ai_result.get("title"), (int, str)):
            merged["title"] = _int_or_none(ai_result["title"])

        if isinstance(ai_result.get("abstract"), dict):
            merged.setdefault("abstract", {"start": None, "end": None})
            for k in ("start", "end"):
                if ai_result["abstract"].get(k) is not None:
                    merged["abstract"][k] = _int_or_none(ai_result["abstract"][k])

        if isinstance(ai_result.get("keywords"), (int, str)):
            merged["keywords"] = _int_or_none(ai_result["keywords"])

        if isinstance(ai_result.get("conclusion"), dict):
            merged.setdefault("conclusion", {"start": None, "end": None})
            for k in ("start", "end"):
                if ai_result["conclusion"].get(k) is not None:
                    merged["conclusion"][k] = _int_or_none(ai_result["conclusion"][k])

        if isinstance(ai_result.get("references"), dict):
            merged.setdefault("references", {"start": None, "end": None})
            for k in ("start", "end"):
                if ai_result["references"].get(k) is not None:
                    merged["references"][k] = _int_or_none(ai_result["references"][k])

        chapters = []
        for ch in ai_result.get("chapters", []):
            if not isinstance(ch, dict):
                continue
            idx = _int_or_none(ch.get("index"))
            lvl = _int_or_none(ch.get("level")) or 1
            title_text = str(ch.get("title") or "").strip()
            if idx is None or not title_text:
                continue
            chapters.append({"index": idx, "level": lvl, "title": title_text})

        if chapters:
            merged["chapters"] = chapters

        print("  [AI] Claude 结构识别成功。")
        return merged

    # ---------- 规则结构识别（保底） ----------

    def _rule_based_structure(self, parsed_data: Dict[str, Any]) -> Dict[str, Any]:
        content = parsed_data["content"]
        headings = parsed_data.get("structure", [])

        title_idx = None
        abstract_start = None
        abstract_end = None
        keywords_idx = None
        conclusion_start = None
        references_start = None

        # 标题：第一个非空段落
        for p in content:
            if (p["text"] or "").strip():
                title_idx = p["index"]
                break

        # 简单关键字扫描
        for p in content:
            text = (p["text"] or "").strip()
            lower = text.lower()
            idx = p["index"]

            if abstract_start is None and any(k in text for k in ["摘要", "Abstract", "abstract"]):
                abstract_start = idx
                continue

            if keywords_idx is None and any(k in lower for k in ["keywords", "key words", "关键词"]):
                keywords_idx = idx
                continue

            if references_start is None and any(
                k in text for k in ["参考文献", "References", "REFERENCES"]
            ):
                references_start = idx
                break

        # 结论
        for p in content:
            text = (p["text"] or "").strip()
            idx = p["index"]
            if any(k in text for k in ["结论", "Conclusions", "Conclusion"]):
                conclusion_start = idx
                break

        # 摘要结束位置：到关键字或下一个 heading 或参考文献之前
        if abstract_start is not None:
            abstract_end = references_start or len(content)
            for h in headings:
                hi = h["index"]
                if abstract_start < hi < abstract_end:
                    abstract_end = hi
                    break
            if keywords_idx is not None and abstract_start < keywords_idx < abstract_end:
                abstract_end = keywords_idx

        chapters = [
            {"index": h["index"], "level": h["level"], "title": h["text"]}
            for h in headings
        ]

        return {
            "title": title_idx,
            "abstract": {"start": abstract_start, "end": abstract_end},
            "keywords": keywords_idx,
            "chapters": chapters,
            "conclusion": {"start": conclusion_start, "end": None},
            "references": {"start": references_start, "end": None},
        }

    # ---------- 从 Claude 输出里抠 JSON ----------

    @staticmethod
    def _extract_json_from_text(text: str) -> Dict[str, Any]:
        """尽量从 Claude 的输出中把 JSON 对象抠出来。"""
        t = text.strip()

        # 1) ```json ... ``` 代码块
        m = re.search(r"```json(.*?)```", t, re.DOTALL | re.IGNORECASE)
        if m:
            return json.loads(m.group(1).strip())

        # 2) 任意 ``` ... ``` 代码块
        m = re.search(r"```(.*?)```", t, re.DOTALL)
        if m:
            candidate = m.group(1).strip()
            try:
                return json.loads(candidate)
            except Exception:
                pass

        # 3) 直接整个字符串当 JSON
        try:
            return json.loads(t)
        except Exception:
            pass

        # 4) 从第一个 { 开始，用括号匹配截取一个 JSON 对象
        start = t.find("{")
        if start != -1:
            depth = 0
            for i, ch in enumerate(t[start:], start):
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                    if depth == 0:
                        candidate = t[start : i + 1]
                        try:
                            return json.loads(candidate)
                        except Exception:
                            break

        raise ValueError("Claude 输出中未找到合法 JSON")

    # ---------- Claude 结构识别 ----------

    def _analyze_with_claude(self, parsed_data: Dict[str, Any]) -> Dict[str, Any]:
        import anthropic

        client = anthropic.Anthropic(api_key=self.api_key)

        headings = parsed_data.get("structure", [])
        content = parsed_data.get("content", [])

        # 只把“标题 + 少量上下文”给 Claude，减少 token
        preview_items: List[Dict[str, Any]] = []
        for h in headings[:80]:
            idx = h["index"]
            ctx = []
            for j in range(max(0, idx - 2), min(len(content), idx + 3)):
                ctx.append(
                    {
                        "index": j,
                        "text": content[j]["text"],
                        "style": content[j]["style"],
                    }
                )
            preview_items.append(
                {
                    "heading": {"index": idx, "level": h["level"], "text": h["text"]},
                    "context": ctx,
                }
            )

        prompt = f"""你是一个论文格式专家。下面是这篇论文中所有的标题段及其前后若干段落的预览（包括原始段落 index 和内容）：

{json.dumps(preview_items, ensure_ascii=False, indent=2)}

请根据这些信息，推断出论文的大致结构，并“只输出一个 JSON 对象”，不要任何解释或注释。格式必须是：

{{
  "title": 段落编号或 null,
  "abstract": {{"start": 段落编号或 null, "end": 段落编号或 null}},
  "keywords": 段落编号或 null,
  "chapters": [
    {{"level": 1, "title": "第一章 绪论", "index": 段落编号}},
    ...
  ],
  "conclusion": {{"start": 段落编号或 null, "end": 段落编号或 null}},
  "references": {{"start": 段落编号或 null, "end": 段落编号或 null}}
}}

要求：
- 段落编号 index 必须与上面的 index 对齐；
- 如果某一部分不存在，就用 null；
- chapters 里只保留 1~3 级标题。
"""

        resp = client.messages.create(
            model="claude-sonnet-4-5-20250929",
            max_tokens=2048,
            temperature=0,
            messages=[{"role": "user", "content": prompt}],
        )

        # 把所有 text block 拼起来
        text = ""
        for blk in resp.content:
            if getattr(blk, "type", None) == "text":
                text += blk.text

        # 抠 JSON，出错则返回空结构（上层会和规则结构 merge）
        try:
            data = self._extract_json_from_text(text)
        except Exception as e:
            print(f"  [AI] 无法解析 Claude 返回的 JSON，将仅使用规则结构。详情: {e}")
            return {
                "title": None,
                "abstract": {"start": None, "end": None},
                "keywords": None,
                "chapters": [],
                "conclusion": {"start": None, "end": None},
                "references": {"start": None, "end": None},
            }

        def _int_or_none(v):
            try:
                return int(v) if v is not None else None
            except Exception:
                return None

        title = _int_or_none(data.get("title"))

        abstract = {"start": None, "end": None}
        if isinstance(data.get("abstract"), dict):
            abstract["start"] = _int_or_none(data["abstract"].get("start"))
            abstract["end"] = _int_or_none(data["abstract"].get("end"))

        conclusion = {"start": None, "end": None}
        if isinstance(data.get("conclusion"), dict):
            conclusion["start"] = _int_or_none(data["conclusion"].get("start"))
            conclusion["end"] = _int_or_none(data["conclusion"].get("end"))

        references = {"start": None, "end": None}
        if isinstance(data.get("references"), dict):
            references["start"] = _int_or_none(data["references"].get("start"))
            references["end"] = _int_or_none(data["references"].get("end"))

        chapters: List[Dict[str, Any]] = []
        for ch in data.get("chapters", []):
            if not isinstance(ch, dict):
                continue
            idx = _int_or_none(ch.get("index"))
            lvl = _int_or_none(ch.get("level")) or 1
            title_text = str(ch.get("title") or "").strip()
            if idx is not None and title_text:
                chapters.append({"index": idx, "level": lvl, "title": title_text})

        return {
            "title": title,
            "abstract": abstract,
            "keywords": _int_or_none(data.get("keywords")),
            "chapters": chapters,
            "conclusion": conclusion,
            "references": references,
        }


# ============================================================
# 3. 把解析后的内容映射到模板（同时插入表格）
# ============================================================


class TemplateMapper:
    """
    把解析后的内容映射到学校模板。

    设计目标：
    - 清空模板原有正文（段落 + 表格），只保留节/页眉页脚/样式
    - 严格按照原文段落顺序写入
    - 利用结构信息给关键段落套用合适样式
    - 返回 para_map：原始段落 index -> 新文档段落 index
    """

    def __init__(self, template_path: str):
        self.template = Document(template_path)

    def _clear_body_content(self):
        """
        清空模板正文里的所有段落和表格，
        但保留节属性 <w:sectPr>，以及页眉页脚、样式等。
        """
        body = self.template.element.body
        for child in list(body):
            if child.tag.endswith("}p") or child.tag.endswith("}tbl"):
                body.remove(child)

    def map_content(
        self, parsed_data: Dict[str, Any], structure: Dict[str, Any]
    ) -> Tuple[Document, Dict[int, int]]:
        # 清空模板正文中的段落和表格（保留节 / 页眉页脚 / 样式）
        self._clear_body_content()

        content = parsed_data["content"]
        outline = {h["index"]: h for h in parsed_data.get("structure", [])}

        title_idx = structure.get("title")
        abstract_info = structure.get("abstract") or {}
        abstract_start = abstract_info.get("start")
        abstract_end = abstract_info.get("end")
        kw_idx = structure.get("keywords")
        conclusion_info = structure.get("conclusion") or {}
        conclusion_start = conclusion_info.get("start")
        refs_info = structure.get("references") or {}
        refs_start = refs_info.get("start")

        # 收集所有带有图片/公式/表格锚点的原始段落索引
        images = parsed_data.get("images") or []
        equations = parsed_data.get("equations") or []
        tables = parsed_data.get("tables") or []

        anchor_indices = set()
        for img in images:
            idx = img.get("paragraph_index")
            if isinstance(idx, int):
                anchor_indices.add(idx)
        for eq in equations:
            idx = eq.get("paragraph_index")
            if isinstance(idx, int):
                anchor_indices.add(idx)
        for tbl in tables:
            idx = tbl.get("anchor_paragraph_index")
            if isinstance(idx, int):
                anchor_indices.add(idx)

        # 表格按“锚点段落 index”分组
        tables_by_anchor: Dict[int, List[Dict[str, Any]]] = {}
        for tbl in tables:
            aidx = tbl.get("anchor_paragraph_index")
            if isinstance(aidx, int):
                tables_by_anchor.setdefault(aidx, []).append(tbl)

        para_map: Dict[int, int] = {}

        i = 0
        n = len(content)

        while i < n:
            text = content[i]["text"] or ""

            # 纯空行且不承载任何元素的段落可以跳过
            if not text.strip() and i not in anchor_indices:
                i += 1
                continue

            # 标题
            if title_idx is not None and i == title_idx:
                new_para = self.template.add_paragraph(text)
                self._apply_style(new_para, role="title")
                para_map[i] = len(self.template.paragraphs) - 1
                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1
                continue

            # 摘要
            if abstract_start is not None and i == abstract_start:
                abs_head = self.template.add_paragraph("摘要")
                self._apply_style(abs_head, role="heading", level=1)

                if text.strip() not in ("摘要", "abstract", "Abstract", "摘要：", "Abstract:"):
                    body_para = self.template.add_paragraph(text)
                    self._apply_style(body_para, role="body")
                    para_map[i] = len(self.template.paragraphs) - 1
                else:
                    para_map[i] = len(self.template.paragraphs) - 1

                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1

                end = abstract_end or n
                while i < end and i < n:
                    t2 = content[i]["text"] or ""
                    if not t2.strip() and i not in anchor_indices:
                        i += 1
                        continue
                    body_para = self.template.add_paragraph(t2)
                    self._apply_style(body_para, role="body")
                    para_map[i] = len(self.template.paragraphs) - 1
                    self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                    i += 1
                continue

            # 关键词
            if kw_idx is not None and i == kw_idx:
                kw_para = self.template.add_paragraph(text)
                self._apply_style(kw_para, role="keywords")
                para_map[i] = len(self.template.paragraphs) - 1
                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1
                continue

            # 参考文献
            if refs_start is not None and i == refs_start:
                ref_head = self.template.add_paragraph("参考文献")
                self._apply_style(ref_head, role="heading", level=1)
                para_map[i] = len(self.template.paragraphs) - 1
                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1
                while i < n:
                    t2 = content[i]["text"] or ""
                    if not t2.strip() and i not in anchor_indices:
                        i += 1
                        continue
                    ref_para = self.template.add_paragraph(t2)
                    self._apply_style(ref_para, role="reference")
                    para_map[i] = len(self.template.paragraphs) - 1
                    self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                    i += 1
                break

            # 结论标题（如果不是 Heading 结构里的）
            if (
                conclusion_start is not None
                and i == conclusion_start
                and i not in outline
            ):
                concl_head = self.template.add_paragraph(text or "结论")
                self._apply_style(concl_head, role="heading", level=1)
                para_map[i] = len(self.template.paragraphs) - 1
                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1
                continue

            # 普通章节标题：根据原文 Heading 结构
            if i in outline:
                level = outline[i]["level"]
                new_para = self.template.add_paragraph(text)
                self._apply_style(new_para, role="heading", level=level)
                para_map[i] = len(self.template.paragraphs) - 1
                self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
                i += 1
                continue

            # 其他正文
            new_para = self.template.add_paragraph(text)
            self._apply_style(new_para, role="body")
            para_map[i] = len(self.template.paragraphs) - 1
            self._insert_tables_for_anchor(i, para_map, tables_by_anchor)
            i += 1

        return self.template, para_map

    def _apply_style(self, para, role: str, level: int = 1):
        """根据角色尝试应用合适的样式。模板里没有对应样式就跳过。"""
        if role == "title":
            candidates = ["标题", "Title"]
        elif role == "heading":
            if level <= 1:
                candidates = ["标题 1", "Heading 1", "一级标题"]
            elif level == 2:
                candidates = ["标题 2", "Heading 2", "二级标题"]
            else:
                candidates = ["标题 3", "Heading 3", "三级标题"]
        elif role == "keywords":
            candidates = ["正文", "Normal", "Body Text"]
        elif role == "reference":
            candidates = ["参考文献", "Reference", "正文", "Normal"]
        else:
            candidates = ["正文", "Normal", "Body Text"]

        for name in candidates:
            try:
                para.style = name
                return
            except KeyError:
                continue

    def _insert_tables_for_anchor(
        self,
        original_idx: int,
        para_map: Dict[int, int],
        tables_by_anchor: Dict[int, List[Dict[str, Any]]],
    ):
        """在新文档中，把锚定在 original_idx 的所有表格插到对应段落后面。"""
        if original_idx not in tables_by_anchor:
            return
        new_para_idx = para_map.get(original_idx)
        if new_para_idx is None or new_para_idx >= len(self.template.paragraphs):
            return
        para = self.template.paragraphs[new_para_idx]
        for tbl in tables_by_anchor[original_idx]:
            tbl_el = deepcopy(tbl["tbl_element"])
            para._p.addnext(tbl_el)  # 在当前段落之后插入表格节点


# ============================================================
# 4. 元素回填：公式和图片
# ============================================================


class EquationHandler:
    @staticmethod
    def copy_equation(equation_data: Dict[str, Any], target_paragraph):
        if equation_data["type"] == "omml":
            xml_element = equation_data["xml_element"]
            run = target_paragraph.add_run()
            eq_copy = deepcopy(xml_element)
            run._element.append(eq_copy)
        else:
            target_paragraph.add_run("[公式]")


class ImageHandler:
    """图片处理器: 尽量 1:1 还原原文图片的大小和版式"""

    @staticmethod
    def copy_image(
        image_data: Dict[str, Any],
        target_document: Document,
        paragraph_index: Optional[int] = None,
    ):
        # 1. 找到要插入的段落
        if paragraph_index is not None and paragraph_index < len(
            target_document.paragraphs
        ):
            target_para = target_document.paragraphs[paragraph_index]
        else:
            target_para = target_document.add_paragraph()

        blob = image_data["blob"]
        drawing_tpl = image_data.get("drawing")

        # 如果拿不到原始 drawing, 退回简单逻辑
        if drawing_tpl is None:
            stream = io.BytesIO(blob)
            width = None
            if image_data.get("width"):
                width = Inches(image_data["width"])
            run = target_para.add_run()
            run.add_picture(stream, width=width)
            return

        # 正常路径: 利用原始 <w:drawing> 完整还原格式 (大小 / 环绕 / 位置等)
        stream = io.BytesIO(blob)

        # 1) 用临时 run 调用 add_picture, 让 python-docx 在文档里创建 image part 和关系 rId
        dummy_run = target_para.add_run()
        dummy_run.add_picture(stream)

        # 2) 在 dummy_run 中找到新生成的 drawing 和 rId
        drawing_new_list = dummy_run._element.xpath(".//*[local-name()='drawing']")
        if not drawing_new_list:
            target_para._element.remove(dummy_run._element)
            stream2 = io.BytesIO(blob)
            width = None
            if image_data.get("width"):
                width = Inches(image_data["width"])
            run = target_para.add_run()
            run.add_picture(stream2, width=width)
            return

        drawing_new = drawing_new_list[0]
        blip_new_list = drawing_new.xpath(".//*[local-name()='blip']")
        if not blip_new_list:
            target_para._element.remove(dummy_run._element)
            stream2 = io.BytesIO(blob)
            width = None
            if image_data.get("width"):
                width = Inches(image_data["width"])
            run = target_para.add_run()
            run.add_picture(stream2, width=width)
            return

        new_rId = blip_new_list[0].get(qn("r:embed"))

        # 3) 拿一份原始 drawing 的拷贝, 把里面的 rId 换成新生成的 rId
        drawing_copy = deepcopy(drawing_tpl)
        blip_copy_list = drawing_copy.xpath(".//*[local-name()='blip']")
        if blip_copy_list and new_rId:
            blip_copy_list[0].set(qn("r:embed"), new_rId)

        # 4) 真正用于显示的 run: 挂载修改后的 drawing
        real_run = target_para.add_run()
        real_run._element.append(drawing_copy)

        # 5) 删除临时 run (它的 drawing 不再需要, 但其中创建的关系仍在文档里保留给 new_rId 使用)
        target_para._element.remove(dummy_run._element)


# ============================================================
# 5. 总控：从输入 docx 生成排版好的输出 docx
# ============================================================


class ThesisFormatter:
    def __init__(self, template_path: str, ai_api_key: Optional[str] = None):
        self.template_path = template_path
        self.parser: Optional[DocumentParser] = None
        self.analyzer = ContentAnalyzer(ai_api_key)
        self.mapper: Optional[TemplateMapper] = None

    def format(self, input_docx: str, output_docx: str):
        print(f"开始处理: {input_docx}")

        # 1. 解析原文档
        print("  [1/5] 解析原始文档...")
        self.parser = DocumentParser(input_docx)
        parsed = self.parser.parse()
        print(f"      段落: {len(parsed['content'])}")
        print(f"      图片: {len(parsed['images'])}")
        print(f"      表格: {len(parsed['tables'])}")
        print(f"      公式: {len(parsed['equations'])}")
        print(f"      脚注: {len(parsed['footnotes'])}")

        # 2. 结构分析
        print("  [2/5] 分析文档结构...")
        structure = self.analyzer.analyze_structure(parsed)

        # 3. 文本映射到模板
        print("  [3/5] 映射内容到模板...")
        self.mapper = TemplateMapper(self.template_path)
        new_doc, para_map = self.mapper.map_content(parsed, structure)

        # 4. 回填图片与公式
        print("  [4/5] 回填图片与公式...")

        # 4.1 公式
        for eq in parsed["equations"]:
            idx = eq.get("paragraph_index")
            if idx is not None and idx in para_map:
                para = new_doc.paragraphs[para_map[idx]]
                EquationHandler.copy_equation(eq, para)
            else:
                para = new_doc.add_paragraph()
                EquationHandler.copy_equation(eq, para)

        # 4.2 图片
        for img in parsed["images"]:
            idx = img.get("paragraph_index")
            if idx is not None and idx in para_map:
                target_idx = para_map[idx]
                ImageHandler.copy_image(img, new_doc, paragraph_index=target_idx)
            else:
                ImageHandler.copy_image(img, new_doc, paragraph_index=None)

        # 5. 保存
        print("  [5/5] 保存文档...")
        Path(output_docx).parent.mkdir(parents=True, exist_ok=True)
        new_doc.save(output_docx)
        print(f"✓ 完成，已保存到: {output_docx}")


def main():
    # 根据你自己的路径修改这里
    base = Path(__file__).resolve().parent
    input_path = base / "input" / "student_thesis.docx"
    template_path = base / "templates" / "university_template.docx"
    output_path = base / "output" / "formatted_thesis.docx"

    ai_key = os.getenv("ANTHROPIC_API_KEY")  # 有就用 AI，没有就自动只用规则

    formatter = ThesisFormatter(str(template_path), ai_api_key=ai_key)
    formatter.format(str(input_path), str(output_path))


if __name__ == "__main__":
    main()
