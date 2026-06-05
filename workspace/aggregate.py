# -*- coding: utf-8 -*-
"""Aggregate benchmark from grading results."""
import json, os

import argparse
parser = argparse.ArgumentParser()
parser.add_argument('--iteration', default='iteration-2')
parser.add_argument('--benchmark-name', default='iteration-2')
args = parser.parse_args()
WORKSPACE = rf'C:\Users\KV-lab\.config\opencode\skills\official-doc-format\workspace\{args.iteration}'

evals = ['eval-1-from-scratch', 'eval-2-adjust-docx', 'eval-3-text-to-doc']

# Build per-eval data
per_eval = []
for eval_name in evals:
    eval_data = {'eval_name': eval_name}
    for variant in ['with_skill', 'without_skill']:
        gpath = os.path.join(WORKSPACE, eval_name, variant, 'grading.json')
        if os.path.exists(gpath):
            with open(gpath, 'r', encoding='utf-8') as f:
                grading = json.load(f)
            passed = sum(1 for a in grading['assertions'] if a['passed'])
            total = len(grading['assertions'])
            eval_data[variant] = {
                'passed': passed,
                'total': total,
                'pass_rate': round(passed/total*100, 1) if total > 0 else 0
            }
    per_eval.append(eval_data)

# Build summary
summary = {
    'with_skill': {'passed': 0, 'total': 0, 'time_avg': 0, 'tokens_avg': 0},
    'without_skill': {'passed': 0, 'total': 0, 'time_avg': 0, 'tokens_avg': 0}
}

for ed in per_eval:
    for v in ['with_skill', 'without_skill']:
        if v in ed:
            summary[v]['passed'] += ed[v]['passed']
            summary[v]['total'] += ed[v]['total']

for v in ['with_skill', 'without_skill']:
    s = summary[v]
    s['pass_rate'] = round(s['passed']/s['total']*100, 1) if s['total'] > 0 else 0

benchmark = {
    'benchmark_name': f'official-doc-format {args.benchmark_name}',
    'summary': summary,
    'per_eval': per_eval,
    'timestamp': '2026-06-05',
    'note': 'with_skill uses GB/T 9704-2012 skill; without_skill is baseline'
}

bpath = os.path.join(WORKSPACE, 'benchmark.json')
with open(bpath, 'w', encoding='utf-8') as f:
    json.dump(benchmark, f, indent=2, ensure_ascii=False)

# Also write benchmark.md
md = f"""# Benchmark: official-doc-format - Iteration 1

## Summary

| Variant | Pass Rate | Passed/Total |
|---------|-----------|-------------|
| With Skill | {summary['with_skill']['pass_rate']}% | {summary['with_skill']['passed']}/{summary['with_skill']['total']} |
| Without Skill | {summary['without_skill']['pass_rate']}% | {summary['without_skill']['passed']}/{summary['without_skill']['total']} |

## Per-Eval Breakdown

| Eval | With Skill | Without Skill |
|------|-----------|--------------|
"""
for ed in per_eval:
    ws = ed.get('with_skill', {})
    wo = ed.get('without_skill', {})
    md += f"| {ed['eval_name']} | {ws.get('pass_rate', 'N/A')}% ({ws.get('passed',0)}/{ws.get('total',0)}) | {wo.get('pass_rate', 'N/A')}% ({wo.get('passed',0)}/{wo.get('total',0)}) |\n"

md += "\n## Delta\n"
ws_rate = summary['with_skill']['pass_rate']
wo_rate = summary['without_skill']['pass_rate']
delta = ws_rate - wo_rate
md += f"With skill outperforms baseline by **{delta:+.1f}%** in overall pass rate.\n"

with open(os.path.join(WORKSPACE, 'benchmark.md'), 'w', encoding='utf-8') as f:
    f.write(md)

print(md)
