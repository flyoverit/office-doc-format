"""Transform unpacked docx to GB/T 9704-2012 official document format."""
import os
import re
import xml.etree.ElementTree as ET

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}

UNPACKED = r"C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\iteration-1\eval-2-adjust-docx\with_skill\unpacked"

def register_ns():
    for k, v in NS.items():
        ET.register_namespace(k, v)

def parse(path):
    return ET.parse(os.path.join(UNPACKED, path))

def save(tree, path):
    tree.write(os.path.join(UNPACKED, path), xml_declaration=True, encoding='utf-8')

def fix_styles():
    """Modify styles.xml for GB/T 9704-2012."""
    tree = parse('word/styles.xml')
    root = tree.getroot()
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    # Fix docDefaults - change default font to 仿宋_GB2312
    doc_defaults = root.find(f'{w}docDefaults')
    if doc_defaults is not None:
        rpr_default = doc_defaults.find(f'{w}rPrDefault')
        if rpr_default is None:
            rpr_default = ET.SubElement(doc_defaults, f'{w}rPrDefault')
        rpr = rpr_default.find(f'{w}rPr')
        if rpr is None:
            rpr = ET.SubElement(rpr_default, f'{w}rPr')
        rfonts = rpr.find(f'{w}rFonts')
        if rfonts is None:
            rfonts = ET.SubElement(rpr, f'{w}rFonts')
        rfonts.set(f'{w}ascii', '仿宋_GB2312')
        rfonts.set(f'{w}hAnsi', '仿宋_GB2312')
        rfonts.set(f'{w}eastAsia', '仿宋_GB2312')
        rfonts.set(f'{w}cs', '仿宋_GB2312')
        # Remove sz from docDefaults so Normal style controls it
        sz = rpr.find(f'{w}sz')
        if sz is not None:
            rpr.remove(sz)
        szCs = rpr.find(f'{w}szCs')
        if szCs is not None:
            rpr.remove(szCs)

    # Find all styles
    styles = root.findall(f'{w}style')
    for style in styles:
        style_id = style.get(f'{w}styleId')
        name_el = style.find(f'{w}name')
        name = name_el.get(f'{w}val') if name_el is not None else ''
        rpr = style.find(f'{w}rPr')
        ppr = style.find(f'{w}pPr')

        if style_id == '1' or name == 'Normal':
            # Normal: 仿宋_GB2312, sz=32, line=560 exact
            if rpr is None:
                rpr = ET.SubElement(style, f'{w}rPr')
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is None:
                rfonts = ET.SubElement(rpr, f'{w}rFonts')
            rfonts.set(f'{w}ascii', '仿宋_GB2312')
            rfonts.set(f'{w}hAnsi', '仿宋_GB2312')
            rfonts.set(f'{w}eastAsia', '仿宋_GB2312')
            rfonts.set(f'{w}cs', '仿宋_GB2312')
            # Remove explicit sz if we want default to be Normal style
            for tag in [f'{w}sz', f'{w}szCs', f'{w}b', f'{w}bCs', f'{w}color', f'{w}spacing']:
                el = rpr.find(tag)
                if el is not None:
                    rpr.remove(el)
            # Set sz to 32 (三号)
            ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')
            # Add line spacing 560 exact to pPr
            if ppr is None:
                ppr = ET.SubElement(style, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            # First line indent
            ind = ppr.find(f'{w}ind')
            if ind is None:
                ind = ET.SubElement(ppr, f'{w}ind')
            ind.set(f'{w}firstLine', '640')

        elif name == 'heading 1' or style_id == '2':
            # H1: 黑体, sz=32
            if rpr is None:
                rpr = ET.SubElement(style, f'{w}rPr')
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is None:
                rfonts = ET.SubElement(rpr, f'{w}rFonts')
            rfonts.set(f'{w}ascii', '黑体')
            rfonts.set(f'{w}hAnsi', '黑体')
            rfonts.set(f'{w}eastAsia', '黑体')
            rfonts.set(f'{w}cs', '黑体')
            # Remove old sz, color, bold
            for tag in [f'{w}sz', f'{w}szCs', f'{w}b', f'{w}bCs', f'{w}color', f'{w}spacing']:
                el = rpr.find(tag)
                if el is not None:
                    rpr.remove(el)
            ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')
            # Add line spacing 560 exact
            if ppr is None:
                ppr = ET.SubElement(style, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            spacing.set(f'{w}before', '280')
            spacing.set(f'{w}after', '280')

        elif name == 'heading 2' or style_id == '3':
            # H2: 楷体_GB2312, sz=32
            if rpr is None:
                rpr = ET.SubElement(style, f'{w}rPr')
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is None:
                rfonts = ET.SubElement(rpr, f'{w}rFonts')
            rfonts.set(f'{w}ascii', '楷体_GB2312')
            rfonts.set(f'{w}hAnsi', '楷体_GB2312')
            rfonts.set(f'{w}eastAsia', '楷体_GB2312')
            rfonts.set(f'{w}cs', '楷体_GB2312')
            for tag in [f'{w}sz', f'{w}szCs', f'{w}b', f'{w}bCs', f'{w}color', f'{w}spacing']:
                el = rpr.find(tag)
                if el is not None:
                    rpr.remove(el)
            ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')
            if ppr is None:
                ppr = ET.SubElement(style, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            spacing.set(f'{w}before', '280')
            spacing.set(f'{w}after', '140')

        elif name == 'heading 3' or style_id == '4':
            # H3: 仿宋_GB2312 bold, sz=32
            if rpr is None:
                rpr = ET.SubElement(style, f'{w}rPr')
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is None:
                rfonts = ET.SubElement(rpr, f'{w}rFonts')
            rfonts.set(f'{w}ascii', '仿宋_GB2312')
            rfonts.set(f'{w}hAnsi', '仿宋_GB2312')
            rfonts.set(f'{w}eastAsia', '仿宋_GB2312')
            rfonts.set(f'{w}cs', '仿宋_GB2312')
            for tag in [f'{w}sz', f'{w}szCs', f'{w}color', f'{w}spacing']:
                el = rpr.find(tag)
                if el is not None:
                    rpr.remove(el)
            ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}b').set(f'{w}val', 'true')
            ET.SubElement(rpr, f'{w}bCs').set(f'{w}val', 'true')
            if ppr is None:
                ppr = ET.SubElement(style, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            spacing.set(f'{w}before', '140')
            spacing.set(f'{w}after', '140')

        elif name == 'List Paragraph' or style_id == '19':
            # List Paragraph: 仿宋_GB2312, sz=32
            if rpr is None:
                rpr = ET.SubElement(style, f'{w}rPr')
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is None:
                rfonts = ET.SubElement(rpr, f'{w}rFonts')
            rfonts.set(f'{w}ascii', '仿宋_GB2312')
            rfonts.set(f'{w}hAnsi', '仿宋_GB2312')
            rfonts.set(f'{w}eastAsia', '仿宋_GB2312')
            rfonts.set(f'{w}cs', '仿宋_GB2312')
            for tag in [f'{w}sz', f'{w}szCs', f'{w}b', f'{w}bCs', f'{w}color']:
                el = rpr.find(tag)
                if el is not None:
                    rpr.remove(el)
            ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
            ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')

    save(tree, 'word/styles.xml')
    print("  styles.xml updated")

def fix_document():
    """Modify document.xml for GB/T 9704-2012."""
    tree = parse('word/document.xml')
    root = tree.getroot()
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    body = root.find(f'{w}body')

    # ---- Fix page margins in all sectPr blocks ----
    for sectpr in body.findall(f'.//{w}sectPr'):
        pgmar = sectpr.find(f'{w}pgMar')
        if pgmar is not None:
            pgmar.set(f'{w}top', '2098')
            pgmar.set(f'{w}bottom', '1984')
            pgmar.set(f'{w}left', '1587')
            pgmar.set(f'{w}right', '1476')
            pgmar.set(f'{w}header', '851')
            pgmar.set(f'{w}footer', '851')

    # ---- Track paragraphs for identification ----
    paragraphs = body.findall(f'{w}p')

    # Identify title page paragraphs (before the first sectPr after title page)
    # The title cover is paragraphs 0-13 (the first sectPr is inside p index 13)
    # And the main content starts after p 15 (second sectPr)
    # Let's be more precise: iterate and categorize

    title_page_paras = []
    body_paras = []
    toc_paras = []
    first_sect_found = False
    second_sect_found = False

    for i, p in enumerate(paragraphs):
        has_sectpr = p.find(f'{w}pPr/{w}sectPr') is not None
        if has_sectpr and not first_sect_found:
            first_sect_found = True
            title_page_paras.append(p)
            continue
        if has_sectpr and first_sect_found and not second_sect_found:
            second_sect_found = True
            body_paras.append(p)  # This is the section break para
            continue

        if not first_sect_found:
            title_page_paras.append(p)
        else:
            # Check if in TOC (SDT block)
            body_paras.append(p)

    # Also find TOC SDT
    sdt_elements = body.findall(f'{w}sdt')

    # ---- Fix title page ----
    # Title page paragraphs: index in title_page_paras
    # 0-3: empty paragraphs (spacers)
    # 4: "三重一大监督系统" - main title - change to 宋体, sz=44, no bold, no color
    # 5: "设计方案" - change to 宋体, sz=44, no bold, no color
    # 6: subtitle tagline - simplify or remove
    # 7-9: empty spacers
    # 10: "版本：V1.0" - remove or simplify
    # 11: "日期：2026年5月" - remove or simplify
    # 12: "密级：内部资料" - keep as 仿宋_GB2312

    for idx, p in enumerate(title_page_paras):
        ppr = p.find(f'{w}pPr')
        runs = p.findall(f'{w}r')

        # Check what this paragraph contains
        text_content = ''
        for r in runs:
            t = r.find(f'{w}t')
            if t is not None and t.text:
                text_content += t.text

        if '三重一大监督系统' in text_content:
            # Main title: 宋体, sz=44, centered, no bold
            # Remove bold
            for r in runs:
                rpr = r.find(f'{w}rPr') or ET.SubElement(r, f'{w}rPr')
                for tag in [f'{w}b', f'{w}bCs', f'{w}color']:
                    el = rpr.find(tag)
                    if el is not None:
                        rpr.remove(el)
                rfonts = rpr.find(f'{w}rFonts') or ET.SubElement(rpr, f'{w}rFonts')
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '宋体')
                sz = rpr.find(f'{w}sz')
                if sz is not None:
                    sz.set(f'{w}val', '44')
                else:
                    ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '44')
                szCs = rpr.find(f'{w}szCs')
                if szCs is not None:
                    szCs.set(f'{w}val', '44')
                else:
                    ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '44')
            # Fix paragraph spacing
            if ppr is None:
                ppr = ET.SubElement(p, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}before', '0')
            spacing.set(f'{w}after', '0')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            # Center
            jc = ppr.find(f'{w}jc')
            if jc is None:
                jc = ET.SubElement(ppr, f'{w}jc')
            jc.set(f'{w}val', 'center')
            print(f"    Title page: fixed '三重一大监督系统'")

        elif '设计方案' in text_content:
            for r in runs:
                rpr = r.find(f'{w}rPr') or ET.SubElement(r, f'{w}rPr')
                for tag in [f'{w}b', f'{w}bCs', f'{w}color']:
                    el = rpr.find(tag)
                    if el is not None:
                        rpr.remove(el)
                rfonts = rpr.find(f'{w}rFonts') or ET.SubElement(rpr, f'{w}rFonts')
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '宋体')
                sz = rpr.find(f'{w}sz')
                if sz is not None:
                    sz.set(f'{w}val', '44')
                else:
                    ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '44')
                szCs = rpr.find(f'{w}szCs')
                if szCs is not None:
                    szCs.set(f'{w}val', '44')
                else:
                    ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '44')
            if ppr is None:
                ppr = ET.SubElement(p, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}before', '0')
            spacing.set(f'{w}after', '0')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            jc = ppr.find(f'{w}jc')
            if jc is None:
                jc = ET.SubElement(ppr, f'{w}jc')
            jc.set(f'{w}val', 'center')
            print(f"    Title page: fixed '设计方案'")

        elif '融合清廉山能二期平台' in text_content:
            # Remove the decorative subtitle or simplify
            # Let's remove this decorative paragraph by clearing runs
            for r in runs:
                p.remove(r)
            print(f"    Title page: removed decorative subtitle")

        elif '版本' in text_content or '日期' in text_content or '密级' in text_content:
            # Simplify: change to 仿宋_GB2312, sz=32
            for r in runs:
                rpr = r.find(f'{w}rPr') or ET.SubElement(r, f'{w}rPr')
                for tag in [f'{w}b', f'{w}bCs', f'{w}color']:
                    el = rpr.find(tag)
                    if el is not None:
                        rpr.remove(el)
                rfonts = rpr.find(f'{w}rFonts') or ET.SubElement(rpr, f'{w}rFonts')
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '仿宋_GB2312')
                sz = rpr.find(f'{w}sz')
                if sz is not None:
                    sz.set(f'{w}val', '32')
                else:
                    ET.SubElement(rpr, f'{w}sz').set(f'{w}val', '32')
                szCs = rpr.find(f'{w}szCs')
                if szCs is not None:
                    szCs.set(f'{w}val', '32')
                else:
                    ET.SubElement(rpr, f'{w}szCs').set(f'{w}val', '32')
            print(f"    Title page: fixed metadata line")

    # ---- Fix body paragraphs ----
    # Now iterate through ALL paragraphs in the document and fix direct formatting
    all_paras = body.findall(f'{w}p')

    for p in all_paras:
        ppr = p.find(f'{w}pPr')
        runs = p.findall(f'{w}r')

        # Get text content
        text_content = ''
        for r in runs:
            t = r.find(f'{w}t')
            if t is not None and t.text:
                text_content += t.text

        # Determine paragraph type based on content
        # H1: 一、二、三、... at start of paragraph
        is_h1 = bool(re.match(r'^[一二三四五六七八九十]+、', text_content.strip()))
        # H2: X.X at start
        is_h2 = bool(re.match(r'^\d+\.\d+\s', text_content.strip()))
        # H3: X.X.X at start
        is_h3 = bool(re.match(r'^\d+\.\d+\.\d+\s', text_content.strip()))
        # TOC entry
        is_toc_tab = False
        for r in runs:
            if r.find(f'{w}tab') is not None:
                is_toc_tab = True
                break
        is_toc = p.find(f'{w}pPr/{w}pStyle') is not None

        # Skip TOC/SDT content
        if runs and runs[0].find(f'{w}fldChar') is not None:
            continue

        if is_h1 or is_h2 or is_h3:
            # Determine target font
            if is_h1:
                target_font = '黑体'
                print(f"    H1: {text_content[:30]}... -> {target_font}")
            elif is_h2:
                target_font = '楷体_GB2312'
                print(f"    H2: {text_content[:30]}... -> {target_font}")
            else:
                target_font = '仿宋_GB2312'
                print(f"    H3: {text_content[:30]}... -> {target_font}")

            for r in runs:
                rpr = r.find(f'{w}rPr')
                if rpr is not None:
                    # Update font
                    rfonts = rpr.find(f'{w}rFonts')
                    if rfonts is not None:
                        for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                            rfonts.set(attr, target_font)
                    # Update sz to 32
                    for sz_tag in [f'{w}sz', f'{w}szCs']:
                        sz_el = rpr.find(sz_tag)
                        if sz_el is not None:
                            sz_el.set(f'{w}val', '32')
                    # Remove color for headings
                    color = rpr.find(f'{w}color')
                    if color is not None:
                        rpr.remove(color)

            # Fix paragraph spacing
            if ppr is None:
                ppr = ET.SubElement(p, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')
            if is_h1:
                spacing.set(f'{w}before', '280')
                spacing.set(f'{w}after', '280')
            elif is_h2:
                spacing.set(f'{w}before', '280')
                spacing.set(f'{w}after', '140')
            else:
                spacing.set(f'{w}before', '140')
                spacing.set(f'{w}after', '140')

        elif text_content.strip():
            # Body text - replace 微软雅黑 with 仿宋_GB2312, sz = 32
            for r in runs:
                rpr = r.find(f'{w}rPr')
                if rpr is not None:
                    rfonts = rpr.find(f'{w}rFonts')
                    if rfonts is not None:
                        for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                            if rfonts.get(attr) == '微软雅黑':
                                rfonts.set(attr, '仿宋_GB2312')
                    # Update sz to 32
                    for sz_tag in [f'{w}sz', f'{w}szCs']:
                        sz_el = rpr.find(sz_tag)
                        if sz_el is not None:
                            sz_el.set(f'{w}val', '32')

            # Fix paragraph spacing: line=560 exact, firstLine=640
            if ppr is None:
                ppr = ET.SubElement(p, f'{w}pPr')
            spacing = ppr.find(f'{w}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{w}spacing')
            spacing.set(f'{w}line', '560')
            spacing.set(f'{w}lineRule', 'exact')

            # Add first-line indent (640 twips)
            ind = ppr.find(f'{w}ind')
            if ind is None:
                ind = ET.SubElement(ppr, f'{w}ind')
            if ind.get(f'{w}firstLine') is None:
                ind.set(f'{w}firstLine', '640')

            # Set alignment to both (justified)
            jc = ppr.find(f'{w}jc')
            if jc is None:
                jc = ET.SubElement(ppr, f'{w}jc')
            jc.set(f'{w}val', 'both')

        else:
            # Empty paragraph - still fix fonts
            for r in runs:
                rpr = r.find(f'{w}rPr')
                if rpr is not None:
                    rfonts = rpr.find(f'{w}rFonts')
                    if rfonts is not None:
                        for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                            if rfonts.get(attr) == '微软雅黑':
                                rfonts.set(attr, '仿宋_GB2312')

    # ---- Fix TOC SDT content ----
    for sdt in sdt_elements:
        sdt_content = sdt.find(f'{w}sdtContent')
        if sdt_content is not None:
            toc_paras = sdt_content.findall(f'{w}p')
            for p in toc_paras:
                runs = p.findall(f'{w}r')
                for r in runs:
                    rpr = r.find(f'{w}rPr')
                    if rpr is not None:
                        rfonts = rpr.find(f'{w}rFonts')
                        if rfonts is not None:
                            for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                                if rfonts.get(attr) == '微软雅黑':
                                    rfonts.set(attr, '仿宋_GB2312')

    save(tree, 'word/document.xml')
    print("  document.xml updated")

def fix_headers_footers():
    """Fix headers and footers."""
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    # Fix footer1.xml
    tree = parse('word/footer1.xml')
    root = tree.getroot()
    for r in root.findall(f'.//{w}r'):
        rpr = r.find(f'{w}rPr')
        if rpr is not None:
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is not None:
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '仿宋_GB2312')
            # Remove color
            color = rpr.find(f'{w}color')
            if color is not None:
                rpr.remove(color)
    # Remove "- " prefix and " -" suffix decorations
    for r in root.findall(f'.//{w}r'):
        t = r.find(f'{w}t')
        if t is not None and t.text:
            t.text = t.text.replace('- ', '').replace(' -', '').strip()
    save(tree, 'word/footer1.xml')
    print("  footer1.xml updated")

    # Fix footer2.xml
    tree = parse('word/footer2.xml')
    root = tree.getroot()
    for r in root.findall(f'.//{w}r'):
        rpr = r.find(f'{w}rPr')
        if rpr is not None:
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is not None:
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '仿宋_GB2312')
            color = rpr.find(f'{w}color')
            if color is not None:
                rpr.remove(color)
    for r in root.findall(f'.//{w}r'):
        t = r.find(f'{w}t')
        if t is not None and t.text:
            t.text = t.text.replace('- ', '').replace(' -', '').strip()
    save(tree, 'word/footer2.xml')
    print("  footer2.xml updated")

    # Fix header1.xml
    tree = parse('word/header1.xml')
    root = tree.getroot()
    for r in root.findall(f'.//{w}r'):
        rpr = r.find(f'{w}rPr')
        if rpr is not None:
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is not None:
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '仿宋_GB2312')
            color = rpr.find(f'{w}color')
            if color is not None:
                rpr.remove(color)
    save(tree, 'word/header1.xml')
    print("  header1.xml updated")

    # Fix header2.xml
    tree = parse('word/header2.xml')
    root = tree.getroot()
    for r in root.findall(f'.//{w}r'):
        rpr = r.find(f'{w}rPr')
        if rpr is not None:
            rfonts = rpr.find(f'{w}rFonts')
            if rfonts is not None:
                for attr in [f'{w}ascii', f'{w}hAnsi', f'{w}eastAsia', f'{w}cs']:
                    rfonts.set(attr, '仿宋_GB2312')
            color = rpr.find(f'{w}color')
            if color is not None:
                rpr.remove(color)
    save(tree, 'word/header2.xml')
    print("  header2.xml updated")


if __name__ == '__main__':
    register_ns()
    print("Transforming to GB/T 9704-2012 format...")
    fix_styles()
    fix_document()
    fix_headers_footers()
    print("Done!")
