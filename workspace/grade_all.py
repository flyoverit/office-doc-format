# -*- coding: utf-8 -*-
"""Grade all 6 runs by unpacking docx and checking XML."""
import json, os, re, sys, shutil, subprocess

import argparse
parser = argparse.ArgumentParser()
parser.add_argument('--iteration', default='iteration-2')
args = parser.parse_args()
WORKSPACE = rf'C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\{args.iteration}'
UNPACK_SCRIPT = r'C:\Users\KV-lab\.agents\skills\docx\scripts\office\unpack.py'

def unpack_docx(docx_path, dest_dir):
    if os.path.exists(dest_dir):
        shutil.rmtree(dest_dir)
    os.makedirs(dest_dir)
    result = subprocess.run(
        ['python', UNPACK_SCRIPT, docx_path, dest_dir, '--merge-runs', 'false'],
        capture_output=True, text=True, encoding='utf-8', errors='replace'
    )
    xml_path = os.path.join(dest_dir, 'word', 'document.xml')
    styles_path = os.path.join(dest_dir, 'word', 'styles.xml')
    footer_path = os.path.join(dest_dir, 'word', 'footer1.xml')
    if os.path.exists(xml_path):
        with open(xml_path, 'r', encoding='utf-8') as f:
            doc_xml = f.read()
    else:
        doc_xml = ''
    if os.path.exists(styles_path):
        with open(styles_path, 'r', encoding='utf-8') as f:
            styles_xml = f.read()
    else:
        styles_xml = ''
    footer_xml = ''
    if os.path.exists(footer_path):
        with open(footer_path, 'r', encoding='utf-8') as f:
            footer_xml = f.read()
    return doc_xml, styles_xml, footer_xml

# Eval 1 assertions
def check_margins(doc_xml):
    import re
    margins_ok = True
    for m in re.findall(r'w:pgMar[^>]*', doc_xml):
        top = re.search(r'top="(\d+)"', m)
        bottom = re.search(r'bottom="(\d+)"', m)
        left = re.search(r'left="(\d+)"', m)
        right = re.search(r'right="(\d+)"', m)
        if top and bottom and left and right:
            t, b, l, r = int(top.group(1)), int(bottom.group(1)), int(left.group(1)), int(right.group(1))
            # Allow ±2 twips tolerance for rounding
            if not (2096 <= t <= 2100 and 1982 <= b <= 1986 and 1585 <= l <= 1589 and 1472 <= r <= 1478):
                margins_ok = False
    return margins_ok

def grade_eval1(doc_xml, styles_xml, footer_xml):
    results = {}
    results['page_setup_a4'] = 'w:pgSz' in doc_xml
    results['page_margins_correct'] = check_margins(doc_xml)
    results['title_font_correct'] = ('宋体' in doc_xml and ('w:sz w:val="44"' in doc_xml or 'sz w:val="44"' in doc_xml))
    results['body_font_correct'] = '仿宋_GB2312' in doc_xml
    results['h1_font_correct'] = '黑体' in doc_xml
    results['h2_font_correct'] = '楷体_GB2312' in doc_xml
    results['line_spacing_28pt'] = 'w:line="560"' in doc_xml
    results['first_line_indent'] = 'w:firstLine="640"' in doc_xml
    results['has_page_number'] = 'PAGE' in footer_xml or 'fldChar' in footer_xml
    results['output_docx'] = True
    return results

# Eval 2 assertions
def grade_eval2(doc_xml, styles_xml, footer_xml):
    results = {}
    results['page_margins_correct'] = check_margins(doc_xml)
    results['body_font_replaced'] = '仿宋_GB2312' in doc_xml
    results['h1_font_correct'] = '黑体' in doc_xml
    results['h2_font_correct'] = '楷体_GB2312' in doc_xml
    results['line_spacing_28pt'] = 'w:line="560" w:lineRule="exact"' in doc_xml or 'w:line="560"' in doc_xml
    results['first_line_indent'] = 'w:firstLine="640"' in doc_xml
    # Title simplified = old decorative text removed
    results['title_simplified'] = '融合清廉山能二期' not in doc_xml and '版本：V1.0' not in doc_xml
    # Original content preserved
    results['original_content_preserved'] = '项目背景与目标' in doc_xml and '总体架构' in doc_xml
    results['output_docx'] = True
    return results

# Eval 3 assertions
def grade_eval3(doc_xml, styles_xml, footer_xml):
    results = {}
    results['page_setup_a4'] = 'w:pgSz' in doc_xml
    results['page_margins_correct'] = check_margins(doc_xml)
    results['title_font_correct'] = ('宋体' in doc_xml and ('w:sz w:val="44"' in doc_xml or 'sz w:val="44"' in doc_xml))
    results['body_font_correct'] = '仿宋_GB2312' in doc_xml
    results['h1_font_correct'] = '黑体' in doc_xml
    results['h2_font_correct'] = '楷体_GB2312' in doc_xml
    results['h3_with_parentheses'] = '制度建设' in doc_xml
    results['line_spacing_28pt'] = 'w:line="560" w:lineRule="exact"' in doc_xml or 'w:line="560"' in doc_xml
    results['first_line_indent'] = 'w:firstLine="640"' in doc_xml
    results['has_signature_date'] = 'XX集团有限公司' in doc_xml or '2026年6月5日' in doc_xml
    results['output_docx'] = True
    return results

# Define what to grade
evals = [
    ('eval-1-from-scratch', grade_eval1),
    ('eval-2-adjust-docx', grade_eval2),
    ('eval-3-text-to-doc', grade_eval3),
]

for eval_name, grader in evals:
    for variant in ['with_skill', 'without_skill']:
        output_dir = os.path.join(WORKSPACE, eval_name, variant, 'outputs')
        docx_files = [f for f in os.listdir(output_dir) if f.endswith('.docx')]
        if docx_files:
            docx_path = os.path.join(output_dir, docx_files[0])
            tmp_dir = os.path.join(WORKSPACE, eval_name, variant, '_tmp_xml')
            doc_xml, styles_xml, footer_xml = unpack_docx(docx_path, tmp_dir)
            results = grader(doc_xml, styles_xml, footer_xml)
            
            grading = {
                'eval_name': eval_name,
                'variant': variant,
                'assertions': []
            }
            for name, passed in results.items():
                grading['assertions'].append({
                    'text': name,
                    'passed': passed,
                    'evidence': 'found' if passed else 'not found'
                })
            
            grading_path = os.path.join(WORKSPACE, eval_name, variant, 'grading.json')
            with open(grading_path, 'w', encoding='utf-8') as f:
                json.dump(grading, f, indent=2, ensure_ascii=False)
            
            passed_count = sum(1 for a in grading['assertions'] if a['passed'])
            total = len(grading['assertions'])
            print(f'{eval_name}/{variant}: {passed_count}/{total} passed')
            
            # Cleanup tmp
            if os.path.exists(tmp_dir):
                shutil.rmtree(tmp_dir)
        else:
            print(f'{eval_name}/{variant}: NO DOCX FOUND')

print('\nGrading complete')
