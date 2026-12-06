"""T06：解析结构，再检查内容。"""
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

from core.models import FIELD_LABELS, REQUIRED_FIELDS

EXCEL_FIELDS = (*REQUIRED_FIELDS, 'raw_text', 'source')
EXCEL_FIELD_LABELS = {**FIELD_LABELS, 'raw_text': '招聘原文', 'source': '来源说明'}


class ImportValidationError(ValueError):
    def __init__(self, errors, *, sheet_title=None):
        self.errors = errors
        self.sheet_title = sheet_title
        super().__init__('；'.join(errors))


def read_excel(content):
    """返回首张表名称与原值记录。"""
    try:
        book = load_workbook(BytesIO(content), data_only=False, read_only=False, keep_links=False)
    except Exception as exc:
        raise ImportValidationError(['文件打不开。请在 Excel 中确认文件可以打开，再另存为 .xlsx。']) from exc
    try:
        if not book.worksheets:
            raise ImportValidationError(['文件没有工作表。请下载标准模板，把资料填在第一张工作表。'])
        sheet = book.worksheets[0]
        errors = []
        cells = {}
        # 仅以有值单元格确定实际数据范围，避免格式撑大范围。
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                cells[cell.row, cell.column] = cell.value
                if cell.data_type == 'f':
                    label = f'第 {cell.row - 1} 条资料' if cell.row > 1 else '表头'
                    errors.append(f'{label}（{cell.coordinate}）使用了公式。请把需要保留的结果填成文本。')
        last = max((r for r,c in cells), default=1)
        for span in sheet.merged_cells.ranges:
            if span.min_row <= last and span.min_col <= 16:
                errors.append(f'数据区域 {span} 含合并单元格，请取消合并。')
        header = tuple(cells.get((1,c)) for c in range(1,17))
        if header != EXCEL_FIELDS:
            index = next(i for i, (actual, expected) in enumerate(zip(header, EXCEL_FIELDS)) if actual != expected)
            expected = EXCEL_FIELDS[index]
            reason = '列名重复' if header[index] is not None and header.count(header[index]) > 1 else '表头与模板不一致'
            errors.append(
                f'{get_column_letter(index + 1)}1 {reason}，这里应为「{expected}」（{EXCEL_FIELD_LABELS[expected]}）。'
                '请下载标准模板，按原列名和顺序填写。'
            )
        extra = min(((row, column) for row, column in cells if column > 16), default=None)
        if extra:
            row, column = extra
            errors.append(f'模板只有 16 列，{get_column_letter(column)}{row} 有多余内容。请把资料填回模板对应列。')
        if errors:
            raise ImportValidationError(errors, sheet_title=sheet.title)
        rows = [dict(zip(EXCEL_FIELDS, (cells.get((r,c)) for c in range(1,17))))
                for r in range(2,last+1)]
        return sheet.title, rows
    finally:
        book.close()


def parse_excel(content):
    return read_excel(content)[1]


def validate_rows(rows, *, sheet_title=None):
    errors = [] if rows else ['第一张工作表没有资料。请从第 2 行开始填写。']
    for n, row in enumerate(rows, 1):
        excel_row = n + 1
        label = f'第 {n} 条资料（工作表第 {excel_row} 行）'
        if set(row) != set(EXCEL_FIELDS):
            errors.append(f'{label}的列数或列名与模板不一致。请按标准模板的 16 列填写。')
            continue
        for column, key in enumerate(EXCEL_FIELDS, 1):
            value = row[key]
            if isinstance(value, str) and value.strip():
                continue
            cell = f'{get_column_letter(column)}{excel_row}'
            field = EXCEL_FIELD_LABELS[key]
            if value is None or isinstance(value, str):
                errors.append(f'{label} · {cell}「{field}」为空。请补填{field}。')
            else:
                errors.append(f'{label} · {cell}「{field}」须为文本。请将单元格设为文本后重新输入。')
    if errors:
        raise ImportValidationError(errors, sheet_title=sheet_title)
    return rows
