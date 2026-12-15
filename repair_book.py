"""Build a round-trippable, in-memory workbook for missing province-years."""
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from pipeline import NUMERIC, REPAIR_MARK, REPAIR_NOTES, REPAIR_SHEET, number, province_name


def _location(row):
    # Only the annual inventory reader supplies a column. Never copy an arbitrary
    # uploaded filename or worksheet name into a spreadsheet cell.
    if row['source_column']:
        return f"{int(row['year'])} 年表 · {row['source_column']}{row['source_row']}"
    return f"第 {row['source_row']} 行"


def _issue_locations(issues):
    references = {}
    for issue in issues:
        key = province_name(issue['province']), number(issue['year'], grouping=False)
        if key[0] and key[1] is not None and 1900 <= key[1] <= 2100:
            places = references.setdefault(key, [])
            if len(places) < 4:
                places.append(_location(issue))
    return {key: '、'.join(values[:3]) + (' 等' if len(values) == 4 else '')
            for key, values in references.items()}


def repair_book(result):
    """Export every accepted record and one blank row per missing pair, gaps first."""
    gaps = result['quality']['gaps']
    references = _issue_locations(result['issues'])
    book = Workbook()
    data = book.active
    data.title = REPAIR_SHEET
    data.append(['province', 'year', *NUMERIC, '补录前状态', '原表位置'])
    for gap in gaps:
        key = gap['province'], gap['year']
        data.append([*key, *([None] * len(NUMERIC)), gap['status'], references.get(key)])
    for row in result['records']:
        data.append([row['province'], row['year'], *(row[k] for k in NUMERIC),
                     '已保留', _location(row)])

    data.freeze_panes = 'C2'
    data.auto_filter.ref = data.dimensions
    for i, width in enumerate([16, 11, 18, 16, 16, 16, 16, 18, 40], 1):
        data.column_dimensions[get_column_letter(i)].width = width
    fill = PatternFill('solid', fgColor='FCE7C4')
    for i in range(2, len(gaps) + 2):
        data.cell(i, 3).fill = fill
    valid = DataValidation(type='decimal', operator='greaterThanOrEqual', formula1='0',
                           allow_blank=True, showErrorMessage=True)
    valid.error = '请填写非负数，单位为百万吨二氧化碳。尚未核实的数值可留空。'
    data.add_data_validation(valid)
    valid.add(f'C2:G{data.max_row}')

    notes = book.create_sheet(REPAIR_NOTES)
    notes.append([REPAIR_MARK, '使用方法与来源'])
    notes.append(['01   查证', '未提供的省年需补查来源。未保留的省年请先参考原表位置和问题清单 CSV，核对后再填。'])
    notes.append(['02   录入', '按百万吨二氧化碳填写首表橙色总量格。未知值留空，确认排放为零时才填 0。'])
    notes.append(['03   分项', '四个可选分项依次为煤、石油、天然气、水泥。分项齐全时可由系统补算总量。'])
    notes.append(['04   上传', '保留表名、说明和首行表头。另存为 .xlsx 并上传，系统将重新检查。状态和位置仅供回查。'])
    notes.append(['覆盖范围', '仅含可识别的地区与首末年间的组合。无法定位的行须回到原始文件另行核对。'])
    notes.append(['原表位置', '年度清单列出总量单元格，其他文件列出原行号。每个缺口最多列出 3 处。'])
    notes.append(['原始输入格式', result['file']['format']])
    notes.append(['原始输入单位', '吨二氧化碳' if result['file']['input_unit'] == 'tonnes' else '百万吨二氧化碳'])
    notes.append(['原文件 SHA-256', result['file']['sha256']])
    notes.append(['检查时间（UTC）', result['run']['at']])
    notes.column_dimensions['A'].width = 36
    notes.column_dimensions['B'].width = 105
    for sheet in (data, notes):
        sheet.row_dimensions[1].height = 24
        for cell in sheet[1]:
            cell.fill = PatternFill('solid', fgColor='315B55')
            cell.font = Font(color='FFFFFF', bold=True)
    output = BytesIO()
    book.save(output)
    return output.getvalue()
