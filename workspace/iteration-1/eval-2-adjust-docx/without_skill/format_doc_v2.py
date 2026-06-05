"""Adjust docx to Chinese official document format (GB/T 9704-2012).
Uses string-based XML manipulation to preserve all namespace declarations."""
import re
import os

UNPACKED = r"C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\iteration-1\eval-2-adjust-docx\without_skill\unpacked5"
DOCUMENT = os.path.join(UNPACKED, "word", "document.xml")
STYLES = os.path.join(UNPACKED, "word", "styles.xml")
FOOTER1 = os.path.join(UNPACKED, "word", "footer1.xml")

def fix_margins():
    """Fix page margins in all section properties."""
    with open(DOCUMENT, "r", encoding="utf-8") as f:
        content = f.read()
    
    # Replace pgMar attributes in all sectPr elements
    content = re.sub(
        r'<w:pgMar\s+[^>]*/>',
        '<w:pgMar w:top="2098" w:right="1474" w:bottom="1984" w:left="1587" w:header="708" w:footer="708" w:gutter="0"/>',
        content
    )
    
    with open(DOCUMENT, "w", encoding="utf-8") as f:
        f.write(content)
    print("Fixed margins")

def fix_styles():
    """Update style definitions for Chinese official document format."""
    with open(STYLES, "r", encoding="utf-8") as f:
        content = f.read()
    
    # Normal style - 仿宋 三号(16pt)
    # Find Normal style (styleId="1") and update its fonts and size
    content = re.sub(
        r'(<w:style\s+[^>]*?w:styleId="1"[^>]*>.*?<w:rPr>)(.*?)(</w:rPr>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>' +
            '<w:sz w:val="32"/>' +
            '<w:szCs w:val="32"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    # Heading 1 - 黑体 三号(16pt)
    content = re.sub(
        r'(<w:style\s+[^>]*?w:styleId="2"[^>]*>.*?<w:rPr>)(.*?)(</w:rPr>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="黑体" w:hAnsi="黑体" w:eastAsia="黑体" w:cs="黑体"/>' +
            '<w:b/>' +
            '<w:bCs/>' +
            '<w:color w:val="auto"/>' +
            '<w:sz w:val="32"/>' +
            '<w:szCs w:val="32"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    # Heading 2 - 楷体 三号(16pt)
    content = re.sub(
        r'(<w:style\s+[^>]*?w:styleId="3"[^>]*>.*?<w:rPr>)(.*?)(</w:rPr>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="楷体" w:hAnsi="楷体" w:eastAsia="楷体" w:cs="楷体"/>' +
            '<w:b/>' +
            '<w:bCs/>' +
            '<w:color w:val="auto"/>' +
            '<w:sz w:val="32"/>' +
            '<w:szCs w:val="32"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    # Heading 3 - 仿宋 bold 三号(16pt)
    content = re.sub(
        r'(<w:style\s+[^>]*?w:styleId="4"[^>]*>.*?<w:rPr>)(.*?)(</w:rPr>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>' +
            '<w:b/>' +
            '<w:bCs/>' +
            '<w:color w:val="auto"/>' +
            '<w:sz w:val="32"/>' +
            '<w:szCs w:val="32"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    # List Paragraph (styleId="19") - 仿宋 三号(16pt)
    content = re.sub(
        r'(<w:style\s+[^>]*?w:styleId="19"[^>]*>.*?<w:rPr>)(.*?)(</w:rPr>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>' +
            '<w:sz w:val="32"/>' +
            '<w:szCs w:val="32"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    # Fix docDefaults
    content = re.sub(
        r'(<w:rPrDefault>.*?<w:rPr>)(.*?)(</w:rPr>.*?</w:rPrDefault>)',
        lambda m: m.group(1) + 
            '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>' +
        m.group(3),
        content,
        flags=re.DOTALL
    )
    
    with open(STYLES, "w", encoding="utf-8") as f:
        f.write(content)
    print("Fixed styles")

def fix_body_content():
    """Update body paragraphs with Chinese official formatting using regex.
    Processes only paragraphs after the body start marker.
    Skips SDT/TOC, table, and section-break paragraphs."""
    with open(DOCUMENT, "r", encoding="utf-8") as f:
        content = f.read()
    
    body_start_marker = '<w:t>一、项目背景与目标</w:t>'
    body_start_idx = content.find(body_start_marker)
    if body_start_idx < 0:
        print("ERROR: Could not find body start marker")
        return
    
    # Count total paragraphs before the marker to skip them
    pre_body_text = content[:body_start_idx]
    
    # Use a mutable object to track state
    state = {'in_body': False}
    
    def process_para(m):
        """Process a single paragraph match."""
        full = m.group(0)
        
        # Check if we've reached the body content
        if not state['in_body']:
            if body_start_marker in full:
                state['in_body'] = True
            else:
                return full  # Skip pre-body content
        
        # Now in body content - skip SDT/TOC/table/section-break paragraphs
        # SDT paragraphs
        if '<w:sdt>' in full or '</w:sdt>' in full or '<w:sdtContent>' in full or '</w:sdtContent>' in full:
            return full
        
        # TOC paragraphs
        if bool(re.search(r'w:pStyle\s+w:val="(10|12|8)"', full)):
            return full
        
        # Detect heading styles
        has_h1 = 'w:pStyle w:val="2"' in full
        has_h2 = 'w:pStyle w:val="3"' in full
        has_h3 = 'w:pStyle w:val="4"' in full
        has_list = 'w:pStyle w:val="19"' in full
        
        # Detect table paragraphs
        in_table = '<w:tc>' in full[:200] or '<w:tbl>' in full[:200]
        
        # Detect section break paragraph (contains w:sectPr in pPr)
        has_sectpr = '<w:sectPr>' in full
        
        # Skip section break paragraphs (they contain sectPr, not regular formatting)
        if has_sectpr:
            return full
        
        result = full
        
        # Line spacing: exact 28pt for body paragraphs
        if not has_h1 and not has_h2 and not has_h3 and not in_table:
            if '<w:spacing ' in result[:200]:
                result = re.sub(r'<w:spacing\s+[^>]*/>', '<w:spacing w:line="560" w:lineRule="exact"/>', result, count=1)
            elif '<w:pPr>' in result[:100]:
                result = result.replace('<w:pPr>', '<w:pPr><w:spacing w:line="560" w:lineRule="exact"/>', 1)
        
        # First-line indent for body paragraphs (not headings, not list, not table)
        if not has_h1 and not has_h2 and not has_h3 and not has_list and not in_table:
            if '<w:ind ' not in result[:200]:
                result = re.sub(r'(</w:pPr>)', '<w:ind w:firstLine="640" w:firstLineChars="200"/></w:pPr>', result, count=1)
        
        # Fonts
        if has_h1:
            result = re.sub(r'<w:rFonts\s+[^>]*/>', '<w:rFonts w:ascii="黑体" w:hAnsi="黑体" w:eastAsia="黑体" w:cs="黑体"/>', result)
        elif has_h2:
            result = re.sub(r'<w:rFonts\s+[^>]*/>', '<w:rFonts w:ascii="楷体" w:hAnsi="楷体" w:eastAsia="楷体" w:cs="楷体"/>', result)
        elif has_h3:
            result = re.sub(r'<w:rFonts\s+[^>]*/>', '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>', result)
        else:
            result = re.sub(r'<w:rFonts\s+[^>]*/>', '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>', result)
        
        # Font size: 16pt (sz=32)
        result = re.sub(r'<w:sz\s+w:val="\d+"/>', '<w:sz w:val="32"/>', result)
        result = re.sub(r'<w:szCs\s+w:val="\d+"/>', '<w:szCs w:val="32"/>', result)
        
        return result
    
    modified_content = re.sub(
        r'(<w:p\s[^>]*>)(.*?</w:p>)',
        lambda m: process_para(m),
        content,
        flags=re.DOTALL
    )
    
    with open(DOCUMENT, "w", encoding="utf-8") as f:
        f.write(modified_content)
    print(f"Fixed body content")

def fix_footer():
    """Update footer page number font to 仿宋."""
    with open(FOOTER1, "r", encoding="utf-8") as f:
        content = f.read()
    
    content = re.sub(
        r'<w:rFonts\s+[^>]*/>',
        '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="仿宋"/>',
        content
    )
    content = re.sub(
        r'<w:sz\s+w:val="\d+"/>',
        '<w:sz w:val="18"/>',
        content
    )
    content = re.sub(
        r'<w:szCs\s+w:val="\d+"/>',
        '<w:szCs w:val="18"/>',
        content
    )
    # Remove color
    content = re.sub(r'<w:color\s+[^>]*/>', '', content)
    
    with open(FOOTER1, "w", encoding="utf-8") as f:
        f.write(content)
    print("Fixed footer")

def main():
    print("=" * 40)
    print("Chinese Official Document Formatting")
    print("=" * 40)
    
    print("\n1. Fixing margins...")
    fix_margins()
    
    print("\n2. Fixing styles...")
    fix_styles()
    
    print("\n3. Fixing body content...")
    fix_body_content()
    
    print("\n4. Fixing footer...")
    fix_footer()
    
    print("\n" + "=" * 40)
    print("Done! All formatting applied.")
    print("=" * 40)

if __name__ == "__main__":
    main()
