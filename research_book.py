"""Standalone, editable research workbook generated on demand, in memory."""
from __future__ import annotations

from io import BytesIO
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from attribution import ABS_SHARE, NET_SHARE, compare, comparison_rows, describe

COLORS = ['925035', '237A74', '4468A0', 'B37416', '82568C', '465B36']
UNIT = '百万吨二氧化碳'
HEADER = PatternFill('solid', fgColor='315B55')
WHITE = Font(name='Microsoft YaHei', color='FFFFFF', bold=True)


def _sheet(book, title, rows):
    sheet = book.create_sheet(title)
    sheet.append(list(rows[0]))
    for row in rows:
        sheet.append(list(row.values()))
    for index, cell in enumerate(sheet[1], 1):
        cell.fill = HEADER
        cell.font = WHITE
        cell.alignment = Alignment(vertical='center')
        sheet.column_dimensions[get_column_letter(index)].width = max(16, len(cell.value) * 2 + 5)
    sheet.row_dimensions[1].height = 26
    sheet.freeze_panes = 'B2'
    sheet.auto_filter.ref = sheet.dimensions
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, float):
                cell.number_format = '#,##0.0000' if 1e-4 <= abs(cell.value) < 1e9 else 'General'
    return sheet


def _plot(target, source, chart, title, column, last, anchor):
    chart.title = title
    chart.height, chart.width = 11.5, 25
    chart.y_axis.title = UNIT
    chart.display_blanks = 'gap'
    chart.add_data(Reference(source, min_col=column, max_col=last, min_row=1,
                             max_row=source.max_row), titles_from_data=True)
    chart.set_categories(Reference(source, min_col=1, min_row=2, max_row=source.max_row))
    if isinstance(chart, LineChart):
        chart.legend.position = 'b'
        for series, color in zip(chart.series, COLORS):
            series.graphicalProperties.line.solidFill = color
            series.smooth = False
            series.marker.symbol = 'circle'
            series.marker.size = 4
            series.marker.graphicalProperties.solidFill = color
            series.marker.graphicalProperties.line.solidFill = color
    else:
        chart.type = 'col'
        chart.legend = None
        chart.x_axis.tickLblPos = 'low'
        for idx in range(source.max_row - 1):
            point = DataPoint(idx=idx)
            point.graphicalProperties.solidFill = COLORS[0 if source.cell(idx + 2, column).value >= 0 else 1]
            chart.series[0].data_points.append(point)
    target.add_chart(chart, anchor)


def full_period_book(records, file_hash):
    """Reproduce the entire observed period regardless of the comparison controls."""
    regions = list(dict.fromkeys(row['province'] for row in records))
    years = {row['year'] for row in records}
    if not years:
        raise ValueError('没有可导出的有效数据。')
    start, end = min(years), max(years)
    annual = comparison_rows(records, regions, start, end)
    return research_book(annual, describe(annual, regions), compare(records, start, end, regions), file_hash)


def research_book(annual, stats, result, file_hash):
    """All inputs are snapshots of the same selection. No formulas or external links."""
    start, end = result['start'], result['end']
    title = f'{start}—{end} 年'
    explanation = [
        ('时间范围', title),
        ('分析地区', '、'.join(r['省份'] for r in stats)),
        ('计量单位', UNIT + '。增长率、净贡献率和绝对变动占比以百分数表示，10 表示 10%。'),
        ('有效年数', '仅统计有观测的年份。年均值取这些年份的算术平均值，缺测不填零。'),
        ('端点配对', '只有起年和末年均有记录的地区参与变化分解，不以最近年份替代。'),
        ('配对地区数', result['coverage']),
        ('未配对地区', '、'.join(result['excluded']) or '无'),
        ('增加合计', result['positive']),
        ('减少合计（负值）', result['negative']),
        ('净变化', result['net']),
        ('累计增长率', '增加量除以本地区起年总量。若起年总量为零，增长率留空。'),
        (NET_SHARE, '地区或来源的增加量除以同一批配对地区的净变化。可为负或超过 100%。净变化为零或接近浮点误差时留空。'),
        (ABS_SHARE, '地区增加量的绝对值除以各地区增加量的绝对值之和。全部不变时留空。'),
        ('来源分解', '按煤、石油、天然气和水泥分别核算，不能再与地区贡献相加。'
         if result['sources'] else '没有配对地区，或配对地区起末年四项不全。未进行来源分解。'),
        ('核对差额', result['residual']),
        ('差额与空值', '差额为净变化减四项增加量之和，可能包含清洗允许的平衡差及舍入误差。超出数值范围的计算留空。'),
        ('输入文件 SHA-256', file_hash)
    ]
    book = Workbook()
    book.remove(book.active)
    notes = _sheet(book, '口径与汇总', [{'指标': k, '说明或数值': v} for k, v in explanation])
    notes.column_dimensions['A'].width = 26
    notes.column_dimensions['B'].width = 88
    for row in range(2, notes.max_row + 1):
        notes.cell(row, 2).alignment = Alignment(wrap_text=True, vertical='center')
        notes.row_dimensions[row].height = 36

    data = _sheet(book, '逐年数据', annual)
    _sheet(book, '地区统计', stats)
    plots = book.create_sheet('可编辑图表')
    plots.sheet_view.showGridLines = False
    anchor = 'A1'
    if len(stats) <= 6 and any(r['有效年数'] for r in stats):
        _plot(plots, data, LineChart(), title + '地区排放量', 2, data.max_column, anchor)
        anchor = 'A25'
    if result['regions']:
        region = _sheet(book, '地区贡献', result['regions'])
        _plot(plots, region, BarChart(), title + '配对地区增减量', 4, 4, anchor)
        anchor = 'A49' if anchor == 'A25' else 'A25'
    if result['sources']:
        source = _sheet(book, '来源贡献', result['sources'])
        if all(r['增加量'] is not None for r in result['sources']):
            _plot(plots, source, BarChart(), title + '配对地区分项增减量', 4, 4, anchor)
    if anchor == 'A1':
        book.remove(plots)
    output = BytesIO()
    book.save(output)
    return output.getvalue()
