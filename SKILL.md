---
name: official-doc-format
description: >-
  中国国家标准公文格式（GB/T 9704-2012）排版工具。当用户提及以下内容时必须使用本技能：
  需要生成或调整公文、红头文件、正式公文格式；
  需要按照国标公文标准排版、页面设置；
  提到发文字号、签发人、主送机关、抄送、版记等公文要素；
  需要给政府机关、国企、上级单位提交正式书面材料；
  需要对docx文件做公文格式规范化处理；
  说"按公文格式调整"、"公文排版"、"正式文件格式"等。
  无论用户要生成新文档还是调整现有文档，只要涉及中文公文格式，都应调用本技能。
compatibility: "python, python-docx (npm: docx)"
---

# 中国国家标准公文格式排版技能

本技能遵循 **GB/T 9704-2012《党政机关公文格式》** 标准，支持两种场景：
1. **从零生成公文** — 根据用户提供的内容，生成完整格式的正式公文
2. **调整现有文档** — 将已有的 .docx/.doc 文件调整为公文格式

## 核心排版参数

所有输出文档必须严格遵守以下参数：

### 页面设置
- **纸张**：A4（210mm × 297mm，即 11906 × 16838 twips）
- **页边距**：上 3.7cm（≈2098 twips）、下 3.5cm（≈1984 twips）、左 2.8cm（≈1587 twips）、右 2.6cm（≈1476 twips，允许1474-1476）
- **页眉/页脚距边界**：各 1.5cm（≈851 twips，允许850-851）
- 注：1cm = 567 twips，上述值已取整，允许±2 twips的舍入误差

### 字体字号
| 元素 | 字体 | 字号 | 备注 |
|------|------|------|------|
| 公文标题 | 小标宋体/宋体 | 二号（22pt=44twips） | 居中、不加粗 |
| 一级标题（一、二…） | 黑体 | 三号（16pt=32twips） | 顶格 |
| 二级标题（1.1、2.1…） | 楷体_GB2312 | 三号（16pt=32twips） | 顶格 |
| 三级标题（3.2.1…） | 仿宋_GB2312 加粗 | 三号（16pt=32twips） | 顶格 |
| 正文 | 仿宋_GB2312 | 三号（16pt=32twips） | 首行缩进2字符 |
| 页眉/页脚 | 仿宋_GB2312 | 小五号（9pt=18twips） | 页脚页码居中 |

### 段落格式
- **行距**：固定值 28磅（560 twips）
- **正文缩进**：首行缩进 2 字符（640 twips）
- **标题段前/段后**：一级标题段前0.5行/段后0.5行，二级标题段前0.5行/段后0.25行，三级标题段前0.25行/段后0.25行

### 页码
- 页码使用阿拉伯数字，居中排列
- 页码字体为仿宋_GB2312，小五号（9pt）
- 页码格式：不加修饰（不加"第""页"或横线）

## 工作流程

### 场景一：从零生成公文

1. **收集内容要素**：向用户确认以下信息：
   - 公文标题
   - 发文字号（如需要）
   - 主送机关（如需要）
   - 正文内容（分段落、分级标题）
   - 附件说明（如需要）
   - 落款单位与日期
   - 抄送机关（如需要）
   - 密级与保密期限（如需要）

2. **生成 .docx 文件**：
   - 优先使用 `docx`（npm）生成。如果 npm 被系统策略阻止，则用 `python-docx` 替代
   - 两种方法的代码模板如下：

   **方法A：docx-js (npm)**
   ```javascript
   const { Document, Packer, Paragraph, TextRun, Header, Footer,
           AlignmentType, HeadingLevel, PageNumber, PageBreak } = require('docx');
   
   const doc = new Document({
     styles: {
       default: { document: { run: { font: "仿宋_GB2312", size: 32 } } },
       paragraphStyles: [
         { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
           run: { size: 32, bold: true, font: "黑体" },
           paragraph: { spacing: { before: 312, after: 312 }, outlineLevel: 0 } },
         { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
           run: { size: 32, bold: true, font: "楷体_GB2312" },
           paragraph: { spacing: { before: 312, after: 156 }, outlineLevel: 1 } },
       ]
     },
     sections: [{
       properties: {
         page: {
           size: { width: 11906, height: 16838 },
           margin: { top: 2098, bottom: 1984, left: 1587, right: 1476 }
         }
       },
       headers: {
         default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: "", font: "仿宋_GB2312", size: 18 })] })] })
       },
       footers: {
         default: new Footer({ children: [new Paragraph({
           alignment: AlignmentType.CENTER,
           children: [new TextRun({ children: [PageNumber.CURRENT], font: "仿宋_GB2312", size: 18 })]
         })] })
       },
       children: [ /* content */ ]
     }]
   });
   ```

   正文段落必须设置首行缩进和固定行距：
   ```javascript
   new Paragraph({
     spacing: { line: 560, lineRule: "exact" },  // 固定值28磅
     indent: { firstLine: 640 },                 // 首行缩进2字符
     children: [new TextRun("正文内容")]
   })
   ```

   **方法B：python-docx**（当 npm 不可用时）
   ```python
   from docx import Document
   from docx.shared import Pt, Cm, Twips
   from docx.enum.text import WD_ALIGN_PARAGRAPH
   from docx.oxml.ns import qn
   from docx.oxml import OxmlElement
   
   doc = Document()
   
   # 页面设置
   section = doc.sections[0]
   section.page_width = Cm(21)
   section.page_height = Cm(29.7)
   section.top_margin = Cm(3.7)
   section.bottom_margin = Cm(3.5)
   section.left_margin = Cm(2.8)
   section.right_margin = Cm(2.6)
   
   # 页脚页码
   footer = section.footer
   footer.is_linked_to_previous = False
   p = footer.paragraphs[0]
   p.alignment = WD_ALIGN_PARAGRAPH.CENTER
   run = p.add_run()
   run.font.name = '仿宋_GB2312'
   run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
   run.font.size = Pt(9)
   fldChar1 = OxmlElement('w:fldChar')
   fldChar1.set(qn('w:fldCharType'), 'begin')
   run._element.append(fldChar1)
   instrText = OxmlElement('w:instrText')
   instrText.text = 'PAGE'
   run._element.append(instrText)
   fldChar2 = OxmlElement('w:fldChar')
   fldChar2.set(qn('w:fldCharType'), 'end')
   run._element.append(fldChar2)
   
   # 辅助函数：创建正文段落
   def add_body(doc, text):
       p = doc.add_paragraph()
       p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
       pf = p.paragraph_format
       pf.first_line_indent = Twips(640)   # 首行缩进2字符
       pf.line_spacing = Pt(28)            # 固定值28磅
       run = p.add_run(text)
       run.font.name = '仿宋_GB2312'
       run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
       run.font.size = Pt(16)              # 三号
       return p
   
   # 辅助函数：创建一级标题
   def add_h1(doc, text):
       p = doc.add_paragraph()
       pf = p.paragraph_format
       pf.first_line_indent = Twips(0)
       pf.space_before = Pt(16)
       pf.space_after = Pt(16)
       run = p.add_run(text)
       run.bold = True
       run.font.name = '黑体'
       run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
       run.font.size = Pt(16)
       return p
   ```
   用 python-docx 时务必通过 `paragraph_format.first_line_indent = Twips(640)` 设置首行缩进，不可遗漏。

   - 页脚页码必须居中
   - 标题按级别使用对应字体

3. **验证**：确认文件生成成功，告知用户输出路径

### 场景二：调整现有文档为公文格式

1. **读取源文档**：
   - 使用 `python scripts/office/unpack.py` 将 .docx 解包为 XML
   - 如果是 .doc 格式，先使用 `python scripts/office/soffice.py --headless --convert-to docx` 转换

2. **应用格式修改**：

   a. **修改页面设置**（document.xml 中所有 `<w:sectPr>` 块）：
      上 2098 twips，下 1984 twips，左 1587 twips，右 1476 twips

   b. **修改样式定义**（styles.xml）：
      - Normal 样式：仿宋_GB2312，sz=32，line=560 lineRule=exact
      - Heading 1：黑体，sz=32，line=560 lineRule=exact
      - Heading 2：楷体_GB2312，sz=32，line=560 lineRule=exact
      - Heading 3：仿宋_GB2312 加粗，sz=32，line=560 lineRule=exact

   c. **替换正文直接格式**：
      - 将 run 级别（`<w:r>` 中的 `<w:rPr>`）的字体从原字体替换为仿宋_GB2312
      - 将字号统一为 sz=32
      - 添加首行缩进：`<w:ind w:firstLine="640"/>`
      - 行距改为固定值28磅：`w:line="560" w:lineRule="exact"`

   d. **替换标题直接格式**：
      - 一级标题（如"一、"）→ 黑体
      - 二级标题（如"1.1"）→ 楷体_GB2312
      - 三级标题（如"3.2.1"）→ 仿宋_GB2312 加粗

   e. **清理封面装饰性元素**：删除或修改原文档封面上所有装饰性内容（副标题、版本号、日期、密级标签、彩色分隔线等），仅保留公文标题。将标题字体改为宋体/小标宋、二号。
      要搜索并删除的典型元素包括：
      - 版本号（如"版本：V1.0"、"版本号：xxx"）
      - 密级标签（如"密级：内部资料"、"机密"等）
      - 装饰性副标题（如"—— 融合XX平台 · 构建XX体系"）
      - 彩色图标、公司Logo、装饰线条
      - 封面上的日期说明（如"日期：2026年5月"）

   f. **处理页眉页脚**：
      - 页眉：设置为仿宋_GB2312、小五号（18twips），内容可为文档标题
      - 页脚：设置为仿宋_GB2312、小五号（18twips），页码居中
      - 使用 `<w:fldChar>` 插入 `PAGE` 域代码实现自动页码

3. **重打包并验证**：
   ```bash
   python scripts/office/pack.py <unpacked_dir> <output.docx> --original <original.docx> --validate false
   ```
   - 重打包后应再次解包并验证：
     - 确认所有 `<w:sectPr>` 中的页边距已更新
     - 确认页脚包含 PAGE 域代码
     - 确认装饰性元素已清除
     - 使用 `python -c "open('verify.xml','r',encoding='utf-8').read().count('仿宋_GB2312')"` 快速检查字体替换情况

## 注意事项

- 小标宋体在很多系统上不可用，用 宋体 替代
- 楷体_GB2312 和 仿宋_GB2312 是 WPS/Office 中常见的标准公文字体
- 优先修改 styles.xml 中的样式定义，再处理直接格式（直接格式会覆盖样式）
- 表格内的字号可以保持较小（五号/10.5pt），不影响正文一致性
- 目录(TOC)可以使用较小字号，不影响正文
- 调整完成后需要对文件进行解包验证，确保修改正确
- 文件路径中的空格需要使用引号包裹

## 参考资料

当需要参考标准文档中的格式细节时，可以查看 `references/gbt9704-2012.md`。
