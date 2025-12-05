"""
论文自动排版系统 - 核心实现示例
支持公式、图片、脚注的完整提取和映射
"""

from docx import Document
from docx.shared import Inches, Pt
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn
from copy import deepcopy
import io
import json
import re
from typing import Dict, List, Any
from pathlib import Path


class DocumentParser:
    """文档深度解析器"""
    
    def __init__(self, docx_path: str):
        self.doc = Document(docx_path)
        self.docx_path = docx_path
        
    def parse(self) -> Dict[str, Any]:
        """执行完整解析"""
        return {
            'metadata': self._extract_metadata(),
            'structure': self._extract_structure(),
            'content': self._extract_content(),
            'images': self._extract_images(),
            'tables': self._extract_tables(),
            'equations': self._extract_equations(),
            'footnotes': self._extract_footnotes(),
        }
    
    def _extract_metadata(self) -> Dict:
        """提取元数据"""
        core_props = self.doc.core_properties
        return {
            'title': core_props.title or '',
            'author': core_props.author or '',
            'subject': core_props.subject or '',
            'keywords': core_props.keywords or '',
        }
    
    def _extract_structure(self) -> List[Dict]:
        """提取文档结构(标题层级)"""
        structure = []
        
        for i, para in enumerate(self.doc.paragraphs):
            if para.style.name.startswith('Heading'):
                level = int(para.style.name.split()[-1])
                structure.append({
                    'index': i,
                    'level': level,
                    'text': para.text,
                    'style': para.style.name
                })
        
        return structure
    
    def _extract_content(self) -> List[Dict]:
        """提取所有段落内容"""
        content = []
        
        for i, para in enumerate(self.doc.paragraphs):
            para_data = {
                'index': i,
                'text': para.text,
                'style': para.style.name,
                'alignment': str(para.alignment) if para.alignment else None,
                'runs': []
            }
            
            # 提取run级别的格式
            for run in para.runs:
                para_data['runs'].append({
                    'text': run.text,
                    'bold': run.bold,
                    'italic': run.italic,
                    'underline': run.underline,
                    'font_size': run.font.size.pt if run.font.size else None,
                    'font_name': run.font.name,
                })
            
            content.append(para_data)
        
        return content
    
    def _extract_images(self) -> List[Dict]:
        """提取所有图片"""
        images = []
        
        for rel in self.doc.part.rels.values():
            if "image" in rel.target_ref:
                image_part = rel.target_part
                images.append({
                    'rId': rel.rId,
                    'blob': image_part.blob,
                    'content_type': image_part.content_type,
                    'filename': rel.target_ref.split('/')[-1]
                })
        
        # 关联图片到段落位置
        for i, para in enumerate(self.doc.paragraphs):
            for run in para.runs:
                # 查找图片引用
                blips = run._element.xpath('.//a:blip')
                for blip in blips:
                    embed = blip.get(qn('r:embed'))
                    # 找到对应的图片
                    for img in images:
                        if img['rId'] == embed:
                            img['paragraph_index'] = i
                            # 提取尺寸信息
                            extent = run._element.xpath('.//wp:extent')[0]
                            img['width'] = int(extent.get('cx')) / 914400  # EMU转英寸
                            img['height'] = int(extent.get('cy')) / 914400
        
        return images
    
    def _extract_tables(self) -> List[Dict]:
        """提取表格"""
        tables = []
        
        for table in self.doc.tables:
            table_data = {
                'rows': len(table.rows),
                'cols': len(table.columns),
                'cells': []
            }
            
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    row_data.append({
                        'text': cell.text,
                        'paragraphs': [p.text for p in cell.paragraphs]
                    })
                table_data['cells'].append(row_data)
            
            tables.append(table_data)
        
        return tables
    
    def _extract_equations(self) -> List[Dict]:
        """提取公式 - 关键难点"""
        equations = []
        
        for i, para in enumerate(self.doc.paragraphs):
            # 方法1: 提取OMML格式(Office MathML)
            omath_elements = para._element.xpath('.//m:oMath', 
                namespaces={'m': 'http://schemas.openxmlformats.org/officeDocument/2006/math'})
            
            for omath in omath_elements:
                equations.append({
                    'type': 'omml',
                    'paragraph_index': i,
                    'xml_element': omath,  # 保存完整XML节点
                    'xml_text': omath.xml.decode() if isinstance(omath.xml, bytes) else str(omath.xml)
                })
            
            # 方法2: 检测MathType等OLE对象
            for run in para.runs:
                ole_objects = run._element.xpath('.//o:OLEObject')
                for ole in ole_objects:
                    prog_id = ole.get('ProgID', '')
                    if 'Equation' in prog_id or 'MathType' in prog_id:
                        equations.append({
                            'type': 'ole_equation',
                            'paragraph_index': i,
                            'prog_id': prog_id,
                            'element': ole
                        })
        
        return equations
    
    def _extract_footnotes(self) -> List[Dict]:
        """提取脚注"""
        footnotes = []
        
        try:
            # 查找footnotes部分
            for rel in self.doc.part.rels.values():
                if 'footnotes' in rel.target_ref:
                    footnotes_part = rel.target_part
                    
                    # 解析footnotes.xml
                    from lxml import etree
                    root = etree.fromstring(footnotes_part.blob)
                    
                    # 提取每个脚注
                    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                    for footnote in root.xpath('.//w:footnote', namespaces=ns):
                        fn_id = footnote.get(qn('w:id'))
                        
                        # 提取脚注文本
                        text_parts = []
                        for para in footnote.xpath('.//w:p', namespaces=ns):
                            for text in para.xpath('.//w:t', namespaces=ns):
                                text_parts.append(text.text)
                        
                        footnotes.append({
                            'id': fn_id,
                            'text': ''.join(text_parts),
                            'element': footnote
                        })
        except Exception as e:
            print(f"警告: 脚注提取失败 - {e}")
        
        return footnotes


class ContentAnalyzer:
    """基于AI的内容分析器"""
    
    def __init__(self, api_key: str = None):
        self.api_key = api_key
    
    def analyze_structure(self, parsed_data: Dict) -> Dict:
        """
        分析文档结构
        实际项目中这里调用Claude API
        """
        
        # 简化版: 基于规则的分析
        structure = {
            'title': None,
            'abstract': {'start': None, 'end': None},
            'keywords': None,
            'chapters': [],
            'conclusion': {'start': None, 'end': None},
            'references': {'start': None, 'end': None}
        }
        
        content = parsed_data['content']
        
        # 识别标题 (通常是第一个大字号段落)
        for i, para in enumerate(content):
            if para['text'] and not structure['title']:
                # 检查是否是标题
                if any(run.get('font_size', 0) and run['font_size'] > 16 
                       for run in para['runs']):
                    structure['title'] = i
                    break
        
        # 识别摘要
        for i, para in enumerate(content):
            text = para['text'].lower()
            if '摘要' in text or 'abstract' in text:
                structure['abstract']['start'] = i
                # 找到摘要结束位置(下一个标题)
                for j in range(i + 1, len(content)):
                    if content[j]['style'].startswith('Heading'):
                        structure['abstract']['end'] = j
                        break
        
        # 识别关键词
        for i, para in enumerate(content):
            text = para['text'].lower()
            if '关键词' in text or 'keywords' in text:
                structure['keywords'] = i
                break
        
        # 识别章节
        for item in parsed_data['structure']:
            structure['chapters'].append({
                'level': item['level'],
                'title': item['text'],
                'index': item['index']
            })
        
        # 识别参考文献
        for i, para in enumerate(content):
            text = para['text']
            if '参考文献' in text or 'references' in text.lower():
                structure['references']['start'] = i
                structure['references']['end'] = len(content)
                break
        
        return structure


class TemplateMapper:
    """模板映射引擎"""
    
    def __init__(self, template_path: str):
        self.template = Document(template_path)
        self.current_para_index = 0
    
    def map_content(self, parsed_data: Dict, ai_structure: Dict) -> Document:
        """将内容映射到模板"""
        
        # 清空模板内容(保留样式)
        for para in self.template.paragraphs[:]:
            # 保留标题样式,删除其他
            if not para.style.name.startswith('Heading'):
                para._element.getparent().remove(para._element)
        
        # 映射标题
        if ai_structure['title'] is not None:
            title_para = parsed_data['content'][ai_structure['title']]
            self._add_paragraph(title_para['text'], '标题')
        
        # 映射摘要
        if ai_structure['abstract']['start'] is not None:
            self._add_paragraph('摘要', 'Heading 1')
            start = ai_structure['abstract']['start']
            end = ai_structure['abstract']['end'] or start + 10
            
            for i in range(start + 1, end):
                para_data = parsed_data['content'][i]
                if para_data['text']:
                    self._add_paragraph(para_data['text'], '正文')
        
        # 映射关键词
        if ai_structure['keywords'] is not None:
            kw_para = parsed_data['content'][ai_structure['keywords']]
            self._add_paragraph(kw_para['text'], '正文')
        
        # 映射正文章节
        for chapter in ai_structure['chapters']:
            self._add_paragraph(chapter['title'], f"Heading {chapter['level']}")
            
            # 添加该章节内容
            start_idx = chapter['index'] + 1
            # 找到下一个章节
            end_idx = len(parsed_data['content'])
            for next_chapter in ai_structure['chapters']:
                if next_chapter['index'] > start_idx:
                    end_idx = next_chapter['index']
                    break
            
            for i in range(start_idx, end_idx):
                para_data = parsed_data['content'][i]
                if para_data['text'] and not para_data['style'].startswith('Heading'):
                    self._add_paragraph(para_data['text'], '正文')
        
        return self.template
    
    def _add_paragraph(self, text: str, style: str = None):
        """添加段落"""
        para = self.template.add_paragraph(text)
        if style:
            try:
                para.style = style
            except KeyError:
                # 样式不存在,使用默认
                pass
        return para


class EquationHandler:
    """公式处理器"""
    
    @staticmethod
    def copy_equation(equation_data: Dict, target_paragraph):
        """复制公式到目标段落"""
        
        if equation_data['type'] == 'omml':
            # 复制OMML XML节点
            xml_element = equation_data['xml_element']
            
            # 创建一个新的run
            run = target_paragraph.add_run()
            
            # 深拷贝公式XML并添加到run
            equation_copy = deepcopy(xml_element)
            run._element.append(equation_copy)
            
        elif equation_data['type'] == 'ole_equation':
            # OLE公式 - 这里简化处理
            # 实际项目中可能需要转为图片或重新生成
            target_paragraph.add_run('[公式]')


class ImageHandler:
    """图片处理器"""
    
    @staticmethod
    def copy_image(image_data: Dict, target_document: Document, 
                   paragraph_index: int = None):
        """复制图片到目标文档"""
        
        # 确定插入位置
        if paragraph_index is not None and paragraph_index < len(target_document.paragraphs):
            target_para = target_document.paragraphs[paragraph_index]
        else:
            target_para = target_document.add_paragraph()
        
        # 创建图片run
        run = target_para.add_run()
        
        # 添加图片
        image_stream = io.BytesIO(image_data['blob'])
        
        # 保持原始尺寸
        width = Inches(image_data.get('width', 5))
        height = Inches(image_data.get('height', 3))
        
        run.add_picture(image_stream, width=width, height=height)


class ThesisFormatter:
    """论文格式化主控制器"""
    
    def __init__(self, template_path: str, ai_api_key: str = None):
        self.template_path = template_path
        self.parser = None
        self.analyzer = ContentAnalyzer(ai_api_key)
        self.mapper = None
    
    def format(self, input_docx: str, output_docx: str):
        """执行格式化"""
        
        print(f"开始处理: {input_docx}")
        
        # 1. 解析原文档
        print("  [1/5] 解析文档结构...")
        self.parser = DocumentParser(input_docx)
        parsed_data = self.parser.parse()
        
        print(f"  找到 {len(parsed_data['content'])} 个段落")
        print(f"  找到 {len(parsed_data['images'])} 张图片")
        print(f"  找到 {len(parsed_data['equations'])} 个公式")
        print(f"  找到 {len(parsed_data['tables'])} 个表格")
        
        # 2. AI分析结构
        print("  [2/5] 分析文档结构...")
        ai_structure = self.analyzer.analyze_structure(parsed_data)
        
        # 3. 映射到模板
        print("  [3/5] 映射内容到模板...")
        self.mapper = TemplateMapper(self.template_path)
        formatted_doc = self.mapper.map_content(parsed_data, ai_structure)
        
        # 4. 处理特殊元素
        print("  [4/5] 处理公式和图片...")
        self._handle_equations(formatted_doc, parsed_data)
        self._handle_images(formatted_doc, parsed_data)
        
        # 5. 保存
        print("  [5/5] 保存文档...")
        formatted_doc.save(output_docx)
        
        print(f"✓ 完成! 保存至: {output_docx}")
        
        return formatted_doc
    
    def _handle_equations(self, doc: Document, parsed_data: Dict):
        """处理所有公式"""
        
        for eq_data in parsed_data['equations']:
            para_idx = eq_data.get('paragraph_index', 0)
            
            # 找到对应段落
            if para_idx < len(doc.paragraphs):
                target_para = doc.paragraphs[para_idx]
                EquationHandler.copy_equation(eq_data, target_para)
    
    def _handle_images(self, doc: Document, parsed_data: Dict):
        """处理所有图片"""
        
        for img_data in parsed_data['images']:
            para_idx = img_data.get('paragraph_index')
            ImageHandler.copy_image(img_data, doc, para_idx)


# ============= 使用示例 =============

def main():
    """主函数"""
    
    # 配置路径
    template_path = "templates/university_template.docx"  # 你的学校模板
    input_path = "input/student_thesis.docx"             # 学生原始论文
    output_path = "output/formatted_thesis.docx"         # 格式化后的论文
    
    # 创建格式化器
    formatter = ThesisFormatter(
        template_path=template_path,
        ai_api_key="your-api-key-here"  # 可选: Claude API密钥
    )
    
    # 执行格式化
    formatter.format(input_path, output_path)


def test_parser():
    """测试解析功能"""
    
    parser = DocumentParser("test.docx")
    data = parser.parse()
    
    # 输出解析结果
    print("=== 文档元数据 ===")
    print(json.dumps(data['metadata'], indent=2, ensure_ascii=False))
    
    print("\n=== 文档结构 ===")
    for item in data['structure']:
        indent = "  " * (item['level'] - 1)
        print(f"{indent}{'#' * item['level']} {item['text']}")
    
    print(f"\n=== 特殊元素统计 ===")
    print(f"图片: {len(data['images'])} 张")
    print(f"公式: {len(data['equations'])} 个")
    print(f"表格: {len(data['tables'])} 个")
    print(f"脚注: {len(data['footnotes'])} 个")


if __name__ == "__main__":
    # 运行测试
    # test_parser()
    
    # 或运行主程序
    main()
