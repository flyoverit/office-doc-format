"""Adjust docx to Chinese official document format (GB/T 9704-2012)."""
import xml.etree.ElementTree as ET
import os
import re

UNPACKED = r"C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\iteration-1\eval-2-adjust-docx\without_skill\unpacked2"
DOCUMENT = os.path.join(UNPACKED, "word", "document.xml")
STYLES = os.path.join(UNPACKED, "word", "styles.xml")
FOOTER1 = os.path.join(UNPACKED, "word", "footer1.xml")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# Register namespaces
ET.register_namespace("w", W)
ET.register_namespace("r", R)
ET.register_namespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")
ET.register_namespace("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing")
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("o", "urn:schemas-microsoft-com:office:office")
ET.register_namespace("m", "http://schemas.openxmlformats.org/officeDocument/2006/math")
ET.register_namespace("v", "urn:schemas-microsoft-com:vml")
ET.register_namespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
ET.register_namespace("w10", "urn:schemas-microsoft-com:office:word")
ET.register_namespace("w15", "http://schemas.microsoft.com/office/word/2012/wordml")
ET.register_namespace("wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup")
ET.register_namespace("wpi", "http://schemas.microsoft.com/office/word/2010/wordprocessingInk")
ET.register_namespace("wne", "http://schemas.microsoft.com/office/word/2006/wordml")
ET.register_namespace("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
ET.register_namespace("wpsCustomData", "http://www.wps.cn/officeDocument/2013/wpsCustomData")
ET.register_namespace("wpc", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas")
ET.register_namespace("sl", "http://schemas.openxmlformats.org/schemaLibrary/2006/main")


def q(tag):
    return f"{{{W}}}{tag}"


def fix_margins():
    """Set Chinese official document margins on all sections."""
    tree = ET.parse(DOCUMENT)
    root = tree.getroot()

    for sectPr in root.iter(q("sectPr")):
        pgMar = sectPr.find(q("pgMar"))
        if pgMar is not None:
            pgMar.set(q("top"), "2098")     # 37mm
            pgMar.set(q("bottom"), "1984")  # 35mm
            pgMar.set(q("left"), "1587")    # 28mm
            pgMar.set(q("right"), "1474")   # 26mm

    tree.write(DOCUMENT, xml_declaration=True, encoding="UTF-8")


def fix_styles():
    """Update style definitions for Chinese official document format."""
    tree = ET.parse(STYLES)
    root = tree.getroot()

    # Normal style - 仿宋 三号(16pt)
    for style in root.iter(q("style")):
        sid = style.get(q("styleId"))
        rPr = style.find(q("rPr"))
        if rPr is None:
            continue
        rFonts = rPr.find(q("rFonts"))
        if rFonts is None:
            rFonts = ET.SubElement(rPr, q("rFonts"))
        
        if sid == "1":  # Normal
            rFonts.set(q("ascii"), "仿宋")
            rFonts.set(q("hAnsi"), "仿宋")
            rFonts.set(q("eastAsia"), "仿宋")
            rFonts.set(q("cs"), "仿宋")
            # Set sz to 16pt (triple-checking the value)
            sz = rPr.find(q("sz"))
            if sz is not None:
                sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is not None:
                szCs.set(q("val"), "32")

        elif sid == "2":  # heading 1 - 黑体 三号
            rFonts.set(q("ascii"), "黑体")
            rFonts.set(q("hAnsi"), "黑体")
            rFonts.set(q("eastAsia"), "黑体")
            rFonts.set(q("cs"), "黑体")
            sz = rPr.find(q("sz"))
            if sz is not None:
                sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is not None:
                szCs.set(q("val"), "32")

        elif sid == "3":  # heading 2 - 楷体 三号
            rFonts.set(q("ascii"), "楷体")
            rFonts.set(q("hAnsi"), "楷体")
            rFonts.set(q("eastAsia"), "楷体")
            rFonts.set(q("cs"), "楷体")
            sz = rPr.find(q("sz"))
            if sz is not None:
                sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is not None:
                szCs.set(q("val"), "32")

        elif sid == "4":  # heading 3 - 仿宋 三号 加粗
            rFonts.set(q("ascii"), "仿宋")
            rFonts.set(q("hAnsi"), "仿宋")
            rFonts.set(q("eastAsia"), "仿宋")
            rFonts.set(q("cs"), "仿宋")
            sz = rPr.find(q("sz"))
            if sz is not None:
                sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is not None:
                szCs.set(q("val"), "32")

        elif sid == "19":  # List Paragraph - 仿宋 三号
            rFonts.set(q("ascii"), "仿宋")
            rFonts.set(q("hAnsi"), "仿宋")
            rFonts.set(q("eastAsia"), "仿宋")
            rFonts.set(q("cs"), "仿宋")
            sz = rPr.find(q("sz"))
            if sz is not None:
                sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is not None:
                szCs.set(q("val"), "32")

    # Fix docDefaults as well
    docDefaults = root.find(q("docDefaults"))
    if docDefaults is not None:
        rPrDefault = docDefaults.find(q("rPrDefault"))
        if rPrDefault is not None:
            rPr = rPrDefault.find(q("rPr"))
            if rPr is not None:
                rFonts = rPr.find(q("rFonts"))
                if rFonts is None:
                    rFonts = ET.SubElement(rPr, q("rFonts"))
                rFonts.set(q("ascii"), "仿宋")
                rFonts.set(q("hAnsi"), "仿宋")
                rFonts.set(q("eastAsia"), "仿宋")
                rFonts.set(q("cs"), "仿宋")

    tree.write(STYLES, xml_declaration=True, encoding="UTF-8")


def fix_body_content():
    """Update body paragraphs with Chinese official formatting.
    
    - Body text: 仿宋 三号(16pt), first-line indent 2 chars (640 twips), 
      line spacing 28pt fixed (560 twips)
    - Headings: proper fonts per level
    """
    tree = ET.parse(DOCUMENT)
    root = tree.getroot()
    body = root.find(q("body"))

    # Find the start of actual body content (after TOC end)
    # We look for the paragraph with styleId="2" that contains "一、项目背景与目标"
    body_start = False
    
    for p in body.iter(q("p")):
        pPr = p.find(q("pPr"))
        if pPr is None:
            continue
        
        # Check if this is a heading
        pStyle = pPr.find(q("pStyle"))
        style_id = pStyle.get(q("val")) if pStyle is not None else None
        
        # Detect body content start (first heading 1 after TOC)
        if not body_start:
            if style_id == "2":
                body_start = True
            continue

        # We're now in the body content section
        # Check if we're inside a table (skip table content to avoid breaking table layout)
        # Walk up the parent chain
        parent = p
        in_table = False
        while True:
            par = parent
            parent = None
            # ElementTree doesn't have easy parent tracking, so we skip this check
            # Instead, we'll check for tbl context differently
            break

        # Get or create spacing in pPr
        spacing = pPr.find(q("spacing"))
        if spacing is None:
            spacing = ET.SubElement(pPr, q("spacing"))

        # Set line spacing to 28pt fixed (560 twips) for body text
        # But NOT for headings (they have their own spacing)
        if style_id not in ("2", "3", "4"):
            spacing.set(q("line"), "560")
            spacing.set(q("lineRule"), "exact")
        else:
            # For headings, keep auto spacing but set reasonable values
            spacing.set(q("line"), "400")
            spacing.set(q("lineRule"), "auto")
            spacing.set(q("before"), "200")
            spacing.set(q("after"), "200")

        # Set alignment to justified for body text
        jc = pPr.find(q("jc"))
        if jc is None:
            jc = ET.SubElement(pPr, q("jc"))
        jc.set(q("val"), "both")

        # Adjust paragraph runs
        for r in p.iter(q("r")):
            rPr = r.find(q("rPr"))
            if rPr is None:
                rPr = ET.SubElement(r, q("rPr"))
            
            rFonts = rPr.find(q("rFonts"))
            if rFonts is None:
                rFonts = ET.SubElement(rPr, q("rFonts"))
            
            if style_id == "2":  # heading 1 - 黑体
                rFonts.set(q("ascii"), "黑体")
                rFonts.set(q("hAnsi"), "黑体")
                rFonts.set(q("eastAsia"), "黑体")
                rFonts.set(q("cs"), "黑体")
            elif style_id == "3":  # heading 2 - 楷体
                rFonts.set(q("ascii"), "楷体")
                rFonts.set(q("hAnsi"), "楷体")
                rFonts.set(q("eastAsia"), "楷体")
                rFonts.set(q("cs"), "楷体")
            elif style_id == "4":  # heading 3 - 仿宋 bold
                rFonts.set(q("ascii"), "仿宋")
                rFonts.set(q("hAnsi"), "仿宋")
                rFonts.set(q("eastAsia"), "仿宋")
                rFonts.set(q("cs"), "仿宋")
            else:  # body - 仿宋
                rFonts.set(q("ascii"), "仿宋")
                rFonts.set(q("hAnsi"), "仿宋")
                rFonts.set(q("eastAsia"), "仿宋")
                rFonts.set(q("cs"), "仿宋")

            # Set font size to 三号 16pt (sz="32")
            sz = rPr.find(q("sz"))
            if sz is None:
                sz = ET.SubElement(rPr, q("sz"))
            sz.set(q("val"), "32")
            szCs = rPr.find(q("szCs"))
            if szCs is None:
                szCs = ET.SubElement(rPr, q("szCs"))
            szCs.set(q("val"), "32")

            # Remove color for black text (keep for special cases)
            color = rPr.find(q("color"))
            if color is not None and style_id not in ("2", "3", "4"):
                # Only remove colored formatting from body text
                pass  # Keep the color if explicitly set for headings

        # Add first-line indent (2 chars at 16pt = 640 twips) for body paragraphs
        if style_id not in ("2", "3", "4"):
            ind = pPr.find(q("ind"))
            if ind is None:
                ind = ET.SubElement(pPr, q("ind"))
            ind.set(q("firstLine"), "640")
            ind.set(q("firstLineChars"), "200")

    tree.write(DOCUMENT, xml_declaration=True, encoding="UTF-8")


def fix_footer():
    """Update footer page number font to 仿宋."""
    tree = ET.parse(FOOTER1)
    root = tree.getroot()

    for rPr in root.iter(q("rPr")):
        rFonts = rPr.find(q("rFonts"))
        if rFonts is not None:
            rFonts.set(q("ascii"), "仿宋")
            rFonts.set(q("hAnsi"), "仿宋")
            rFonts.set(q("eastAsia"), "仿宋")
            rFonts.set(q("cs"), "仿宋")
        # Change font size to 小五号 (9pt = sz="18")
        sz = rPr.find(q("sz"))
        if sz is not None:
            sz.set(q("val"), "18")
        szCs = rPr.find(q("szCs"))
        if szCs is not None:
            szCs.set(q("val"), "18")
        # Remove color
        color = rPr.find(q("color"))
        if color is not None:
            rPr.remove(color)

    tree.write(FOOTER1, xml_declaration=True, encoding="UTF-8")


def main():
    print("Fixing margins...")
    fix_margins()
    print("Fixing styles...")
    fix_styles()
    print("Fixing body content...")
    fix_body_content()
    print("Fixing footer...")
    fix_footer()
    print("Done!")


if __name__ == "__main__":
    main()
