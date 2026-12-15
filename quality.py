"""One set of captions and tables for the app and its self-contained HTML report."""
from html import escape


def quality_sections(result):
    q = result['quality']
    counts = result['summary']
    changes = result['changes']
    lines = [
        f"输入 {counts['input']} 条，保留 {counts['kept']} 条，保留率 {q['retention_pct']:.1f}%。另列 {counts['excluded']} 条，每条只计首个处理原因。",
        f"合并了 {q['duplicates']} 条重复记录。其中完全重复 {changes['exact_duplicates']} 条，派生总量仅有舍入差 {changes.get('derived_duplicates', 0)} 条。同一地区同年数值冲突时整组隔离，涉及 {q['conflicts']} 条。",
        f"输入中有 {q['missing_total']} 条缺少总量。去重前由四个分项补齐 {changes['derived']} 条，其余缺失不填零。",
        f"保留记录中有 {q['incomplete_parts']} 条缺少至少一个可选分项，含未提供分项列的记录。这些记录无法核对分项合计。",
    ]
    if q.get('malformed_csv'):
        lines.append(f"有 {q['malformed_csv']} 条 CSV 记录超出表头列数。为防止错列，整行隔离，不参与地区年份覆盖和总量缺失统计。请检查千分位或备注中的逗号是否已用双引号包围。")
    yield '清洗结果', lines, []
    yield '按原因和原表定位', [
        '每组最多列出 5 个位置。统一表按行号定位，年度清单按总量单元格定位。所有位置见问题清单 CSV。'
        if q['reasons'] else '没有需要合并或隔离的记录。'
    ], q['reasons']
    if q['expected']:
        lines = [
            f"输入中可识别的 {len(q['regions'])} 个地区，按最早至最晚的 {len(q['coverage'])} 个自然年展开，共 {q['expected']} 个地区与年份组合。",
            f"保留 {counts['kept']} 个，未提供 {q['absent']} 个，有记录但未保留 {q['rejected']} 个。覆盖范围仅限本次输入，跨年合计需先核对地区是否一致。",
        ]
    else:
        lines = ['没有可同时识别的地区和年份，无法计算覆盖范围。']
    yield '逐年覆盖', lines, q['coverage']
    yield '同比变化复核', [
        f"共 {len(q['jumps'])} 条记录的同比增减幅度达到 50%。仅比较同一地区相邻两年，要求上年总量大于零且增长率有效。总量单位为百万吨二氧化碳。",
        '50% 是提示复核的参考线。请核查原表、计量单位和统计口径，系统保留这些记录。'
    ], q['jumps']


def _table(rows):
    if not rows:
        return ''
    columns = list(rows[0])
    header = ''.join(f'<th scope="col">{escape(name)}</th>' for name in columns)
    body = []
    for row in rows:
        cells = ''.join(f'<td>{escape(str(row[name]))}</td>' for name in columns)
        body.append(f'<tr>{cells}</tr>')
    return f'<div><table><thead><tr>{header}</tr></thead><tbody>{"".join(body)}</tbody></table></div>'


def quality_html(result):
    info = result['file']
    unit = '吨' if info['input_unit'] == 'tonnes' else '百万吨'
    sections = []
    for title, lines, rows in quality_sections(result):
        paragraphs = ''.join(f'<p>{escape(line)}</p>' for line in lines)
        sections.append(f'<section><h2>{escape(title)}</h2>{paragraphs}{_table(rows)}</section>')
    html = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>省级碳排放数据质量报告</title>
<style>
body{{margin:auto;padding:1rem;max-width:58rem;color:#342c25;font:1rem/1.65 system-ui,sans-serif;overflow-wrap:anywhere}}
h1{{font-size:1.6rem}} h2{{font-size:1.2rem;color:#77462b;border-top:1px solid #dcc9ba;padding-top:1rem}}
div{{overflow-x:auto}}table{{border-collapse:collapse;font-size:.9rem;width:100%}}
th,td{{text-align:left;padding:.45rem;border:1px solid #dcc9ba;min-width:4em}}th{{background:#f8eee5}}
small{{color:#66554a}}@media print{{div{{overflow:visible}}tr,h2{{break-inside:avoid}}h2{{break-after:avoid}}}}
</style></head><body>
<h1>省级碳排放数据质量报告</h1>
<p>{escape(info['name'])} · {escape(info['format'])} · 输入单位为{unit}二氧化碳</p>
<small>处理时间 {escape(result['run']['at'])}<br>原文件 SHA-256 {escape(info['sha256'])}</small>
{''.join(sections)}
</body></html>"""
    return html.encode('utf-8')
