from docx import Document
from docx.shared import Pt, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(3.7)
section.bottom_margin = Cm(3.5)
section.left_margin = Cm(2.8)
section.right_margin = Cm(2.6)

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

def set_font(run, font_name, size_pt, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold

def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_font(run, '宋体', 22)
    pf = p.paragraph_format
    pf.first_line_indent = Twips(0)
    pf.line_spacing = Pt(28)
    return p

def add_h1(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Twips(0)
    pf.space_before = Pt(16)
    pf.space_after = Pt(16)
    pf.line_spacing = Pt(28)
    run = p.add_run(text)
    set_font(run, '黑体', 16, bold=True)
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Twips(0)
    pf.space_before = Pt(16)
    pf.space_after = Pt(8)
    pf.line_spacing = Pt(28)
    run = p.add_run(text)
    set_font(run, '楷体_GB2312', 16, bold=True)
    return p

def add_body(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.first_line_indent = Twips(640)
    pf.line_spacing = Pt(28)
    run = p.add_run(text)
    set_font(run, '仿宋_GB2312', 16)
    return p

def add_signature(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf = p.paragraph_format
    pf.first_line_indent = Twips(0)
    pf.line_spacing = Pt(28)
    run = p.add_run(text)
    set_font(run, '仿宋_GB2312', 16)
    return p

add_title(doc, '关于2026年度安全生产工作的报告')

add_h1(doc, '一、总体情况')
add_body(doc, '2026年上半年，公司安全生产形势总体平稳。')
add_h2(doc, '1.1 事故指标')
add_body(doc, '未发生重大安全生产事故。')
add_h2(doc, '1.2 隐患排查')
add_body(doc, '共排查隐患127项，整改完成率98%。')

add_h1(doc, '二、主要工作')
add_h2(doc, '（一）制度建设')
add_body(doc, '修订完善安全管理制度15项。')
add_h2(doc, '（二）培训教育')
add_body(doc, '组织安全培训23场，覆盖3420人次。')

add_h1(doc, '三、存在问题')
add_body(doc, '部分基层单位安全意识仍需加强。')

add_h1(doc, '四、下一步计划')
add_body(doc, '持续推进安全生产标准化建设。')

add_signature(doc, 'XX集团有限公司')
add_signature(doc, '2026年6月5日')

output_path = r'C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\iteration-2\eval-3-text-to-doc\with_skill\outputs\关于2026年度安全生产工作的报告.docx'
doc.save(output_path)
print(f'Saved to: {output_path}')

# Verification
print('\n--- Verification ---')
print(f'Title indent: {doc.paragraphs[0].paragraph_format.first_line_indent} (should be 0)')
print(f'Body indent: {doc.paragraphs[2].paragraph_format.first_line_indent} (should be 640 twips)')
print(f'Body font: {doc.paragraphs[2].runs[0].font.name}')
print(f'Body size: {doc.paragraphs[2].runs[0].font.size}')
print(f'H1 font: {doc.paragraphs[1].runs[0].font.name}')
print(f'H1 bold: {doc.paragraphs[1].runs[0].bold}')
print(f'Signature align: {doc.paragraphs[-2].alignment}')
