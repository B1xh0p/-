# 论文自动排版系统

<div align="center">

📚 基于Python的智能学术论文格式化工具

[![Python Version](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/downloads/)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

[功能特点](#功能特点) • [快速开始](#快速开始) • [技术方案](#技术方案) • [使用示例](#使用示例)

</div>

---

## 项目简介

本项目是一个智能化的学术论文自动排版系统,能够将学生撰写的论文自动转换为符合学校要求的规范格式。系统支持:

- ✅ **完整元素保留**: 公式、图片、表格、脚注全部精确复制
- ✅ **智能结构识别**: AI辅助识别摘要、关键词、章节结构
- ✅ **模板化输出**: 一键应用学校论文模板样式
- ✅ **批量处理**: 支持同时处理多个论文文件
- ✅ **高度可定制**: 轻松适配不同学校的格式要求

## 为什么选择Python方案?

相比原有的Java + Aspose + XML方案:

| 对比项 | 原方案(Java) | 新方案(Python) |
|-------|-------------|---------------|
| 技术栈复杂度 | ⚠️ Java + XML解析 | ✅ 纯Python,统一生态 |
| 公式处理 | ❌ XML转换易丢失 | ✅ 直接复制OMML节点 |
| 图片处理 | ⚠️ 需要额外转换 | ✅ 原生支持,保留位置 |
| 脚注处理 | ❌ 方案不清晰 | ✅ 完整提取和重建 |
| AI集成 | ⚠️ 需要额外开发 | ✅ 开箱即用 |
| 开发成本 | 💰 Aspose商业授权 | ✅ 全部开源库 |

## 功能特点

### 1. 深度文档解析
- 提取文档元数据(标题、作者、关键词)
- 识别章节层级结构
- 保留所有段落格式和样式
- 提取图片、表格、公式、脚注

### 2. AI辅助分析
- 自动识别摘要、关键词位置
- 智能提取目录框架
- 识别参考文献格式
- 建议格式优化方案

### 3. 精确模板映射
- 内容自动对齐到模板位置
- 样式智能继承
- 页面设置自动应用
- 页眉页脚自动生成

### 4. 特殊元素处理

#### 公式 (3种类型)
```
✓ Word内置公式(OMML) → 完整保留
✓ MathType公式(OLE)  → 转为图片
✓ LaTeX公式文本      → 可选转换
```

#### 图片 (位置保持)
```
✓ 内联图片 → 保留尺寸和位置
✓ 浮动图片 → 保留浮动属性
✓ 图片标题 → 自动编号
```

#### 脚注与引用
```
✓ 脚注/尾注 → 重新编号
✓ 交叉引用 → 自动更新
✓ 参考文献 → 格式统一
```

## 快速开始

### 安装

```bash
# 1. 克隆项目
git clone https://github.com/yourusername/thesis-formatter.git
cd thesis-formatter

# 2. 创建虚拟环境
python -m venv venv
source venv/bin/activate  # Linux/Mac
# venv\Scripts\activate   # Windows

# 3. 安装依赖
pip install -r requirements.txt
```

### 基础使用

```python
from thesis_formatter import ThesisFormatter

# 创建格式化器
formatter = ThesisFormatter(
    template_path="templates/your_university.docx"
)

# 格式化论文
formatter.format(
    input_docx="input/student_thesis.docx",
    output_docx="output/formatted_thesis.docx"
)
```

### 命令行使用

```bash
python thesis_formatter.py \
    input/my_thesis.docx \
    output/formatted.docx \
    --template templates/university.docx
```

## 技术方案

### 系统架构

```
┌─────────────────┐
│  原始论文.docx   │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  文档解析层      │  提取结构化数据
│  - 段落/样式    │  (DocumentParser)
│  - 图片/表格    │
│  - 公式/脚注    │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  内容理解层      │  AI分析+规则匹配
│  - 章节识别     │  (ContentAnalyzer)
│  - 位置定位     │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  模板映射层      │  内容→模板精确映射
│  - 位置对齐     │  (TemplateMapper)
│  - 样式应用     │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  格式渲染层      │  特殊元素处理
│  - 公式复制     │  (各Handler)
│  - 图片插入     │
│  - 脚注重建     │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  规范论文.docx   │
└─────────────────┘
```

### 核心技术栈

- **python-docx**: Word文档操作核心库
- **lxml**: XML/HTML解析
- **Anthropic API**: Claude AI辅助分析(可选)
- **Pillow**: 图片处理

详细技术方案请查看: [技术方案文档](论文排版系统技术方案.md)

## 使用示例

### 示例1: 单文件处理

```python
from thesis_formatter import ThesisFormatter

formatter = ThesisFormatter("templates/tsinghua.docx")
formatter.format("input/thesis.docx", "output/formatted.docx")
```

### 示例2: 批量处理

```python
from pathlib import Path

input_dir = Path("input")
output_dir = Path("output")

formatter = ThesisFormatter("templates/pku.docx")

for input_file in input_dir.glob("*.docx"):
    output_file = output_dir / f"{input_file.stem}_formatted.docx"
    print(f"处理: {input_file.name}")
    formatter.format(str(input_file), str(output_file))
```

### 示例3: 启用AI分析

```python
formatter = ThesisFormatter(
    template_path="templates/template.docx",
    ai_api_key="sk-ant-your-api-key"  # Claude API
)

formatter.format("input/thesis.docx", "output/formatted.docx")
```

### 示例4: 自定义学校模板

```python
class FudanFormatter(ThesisFormatter):
    """复旦大学论文格式化器"""
    
    def format(self, input_docx, output_docx):
        doc = super().format(input_docx, output_docx)
        
        # 添加复旦特殊要求
        self._add_cover_page(doc)
        self._set_line_spacing(doc, 1.25)
        self._add_page_numbers(doc)
        
        doc.save(output_docx)
        return doc

# 使用
formatter = FudanFormatter("templates/fudan.docx")
formatter.format("input/thesis.docx", "output/formatted.docx")
```

## 项目结构

```
thesis_formatter/
├── README.md                    # 本文件
├── requirements.txt             # 依赖包
├── thesis_formatter.py          # 主程序
├── 论文排版系统技术方案.md      # 详细技术文档
├── 快速开始指南.md              # 使用教程
│
├── templates/                   # 模板文件
│   ├── tsinghua.docx           # 清华模板
│   ├── pku.docx                # 北大模板
│   └── template_config.json    # 模板配置
│
├── input/                      # 输入文件夹
│   └── student_thesis.docx     # 学生论文
│
├── output/                     # 输出文件夹
│   └── formatted_thesis.docx   # 格式化后
│
└── tests/                      # 测试文件
    ├── test_parser.py
    ├── test_mapper.py
    └── fixtures/
        ├── simple.docx
        └── with_equations.docx
```

## 常见问题

### Q: 公式显示为空白怎么办?
A: 检查是否是OMML格式,如果是MathType需要转为图片。参考技术文档的"公式处理"章节。

### Q: 支持哪些Word版本?
A: 支持 .docx 格式(Word 2007及以上),不支持 .doc 旧格式。

### Q: 能否复用现有Java模板?
A: 可以,支持通过JPype桥接或API调用方式复用。

### Q: 处理大文件会不会很慢?
A: 提供了分块处理和并行处理方案,详见快速开始指南。

### Q: 如何添加新的学校模板?
A: 创建模板docx文件,定义样式,继承ThesisFormatter类实现特殊逻辑。

更多问题请查看: [快速开始指南](快速开始指南.md)

## 开发路线图

- [x] 基础文档解析
- [x] 模板映射引擎
- [x] 公式处理
- [x] 图片处理
- [ ] 完整脚注支持
- [ ] Web界面
- [ ] 更多学校模板
- [ ] 格式自动检查
- [ ] 批量转换API

## 贡献指南

欢迎提交Issue和Pull Request!

1. Fork本项目
2. 创建新分支 (`git checkout -b feature/AmazingFeature`)
3. 提交更改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 开启Pull Request

## 许可证

本项目采用 MIT 许可证 - 详见 [LICENSE](LICENSE) 文件

## 致谢

- [python-docx](https://python-docx.readthedocs.io/) - 核心文档处理库
- [Anthropic Claude](https://www.anthropic.com/) - AI内容分析
- 所有贡献者和使用者

## 联系方式

- 项目主页: https://github.com/yourusername/thesis-formatter
- 问题反馈: https://github.com/yourusername/thesis-formatter/issues
- 邮箱: your.email@example.com

---

<div align="center">

**⭐ 如果这个项目对你有帮助,请给一个Star! ⭐**

Made with ❤️ for academic community

</div>
