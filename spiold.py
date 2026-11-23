"""Generate the primary-frequency-regulation report from the Excel record."""

from __future__ import annotations

import argparse
import os
import re
import shutil
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

import pywintypes
import win32com.client


EXCEL_FILENAME = (
    "大唐国际发电股份有限公司张家口发电分公司（沙岭子电厂）"
    "8号机组纯凝工况50%Pe-20%Pe深度调峰一次调频试验记录表(实际-额定).xls"
)
REPORT_FILENAME = (
    "大唐国际发电股份有限公司张家口发电分公司（沙岭子电厂）"
    "8号机组深度调峰一次调频试验报告1017.doc"
)
WORKBOOK_SHEETS = ("50%", "35%", "20%")
WORD_TABLES = ((2, 3), (4, 5), (6, 7))
EXCEL_EPOCH = datetime(1899, 12, 30)


def _excel_datetime(value: object, *, time_only: bool = False) -> datetime:
    if isinstance(value, datetime):
        return value
    if not isinstance(value, (int, float)):
        raise ValueError(f"Excel日期/时间不是有效数字: {value!r}")
    delta = timedelta(days=float(value) % 1 if time_only else float(value))
    return EXCEL_EPOCH + delta


def _format_date(value: datetime) -> str:
    return f"{value.year}年{value.month}月{value.day}日"


def _cell_text(
    sheet: object,
    row: int,
    column: int,
    decimals: int | None = None,
) -> str:
    cell = sheet.Cells(row, column)
    value = cell.Value2
    if value is None:
        return ""
    if decimals is not None and isinstance(value, (int, float)):
        return f"{float(value):.{decimals}f}"
    text = str(cell.Text).strip()
    if text.startswith("#"):
        raise ValueError(f"Excel计算错误: {sheet.Name}!R{row}C{column}={text}")
    return text


def _read_calculated_tables(workbook: object) -> tuple[list[list[list[str]]], datetime, list[str]]:
    main_sheet = workbook.Worksheets(1)
    test_date = _excel_datetime(main_sheet.Cells(2, 27).Value2)

    tables: list[list[list[str]]] = []
    average_droop: list[str] = []
    for sheet_name in WORKBOOK_SHEETS:
        sheet = workbook.Worksheets(sheet_name)
        main_table = [
            [
                _cell_text(
                    sheet,
                    row,
                    column,
                    2 if column in (3, 4, 5, 6, 10, 11) else (
                        0 if column in (7, 8, 9) else None
                    ),
                )
                for column in range(1, 12)
            ]
            for row in range(1, 14)
        ]
        summary_table = [
            [
                _cell_text(
                    sheet,
                    row,
                    column,
                    2 if column in (4, 5, 9, 10, 11) or row == 22 else (
                        0 if column in (6, 7, 8) else None
                    ),
                )
                for column in range(2, 12)
            ]
            for row in range(15, 23)
        ]
        if len(main_table) != 13 or len(summary_table) != 8:
            raise ValueError(f"{sheet_name}工作表缺少报告所需的计算数据")
        tables.extend((main_table, summary_table))
        average_droop.append(_cell_text(sheet, 22, 5))

    return tables, test_date, average_droop


def _read_test_events(workbook: object, test_date: datetime) -> list[str]:
    sheet = workbook.Worksheets(1)
    events: list[str] = []
    for column in range(2, 20):
        rpm = _cell_text(sheet, 3, column)
        frequency = sheet.Cells(2, column).Value2
        start_time_value = sheet.Cells(4, column).Value2
        if not rpm or frequency is None or start_time_value is None:
            raise ValueError(f"试验记录表第{column}列的转差、频率或开始时间为空")

        start_time = _excel_datetime(start_time_value, time_only=True)
        frequency_value = float(frequency)
        precision = 4 if abs(frequency_value) >= 0.2 else 3
        frequency_text = f"{frequency_value:.{precision}f}".rstrip("0").rstrip(".")

        test_group = (column - 2) // 6
        table_number = 1 + test_group * 2
        figure_number = column - 1
        events.append(
            f"{_format_date(test_date)}{start_time:%H:%M:%S}试验开始，"
            f"把逻辑中的转差信号强制为{rpm}r/min（{frequency_text}Hz），"
            f"待负荷稳定后，将强制值恢复。观察并记录试验结果，"
            f"见试验数据及过程分析表4-{table_number}和4-{table_number + 1}，"
            f"曲线记录见附录A中图A.{figure_number}。"
        )
    return events


def _replace_all(document: object, old_text: str, new_text: str) -> None:
    if not old_text or old_text == new_text:
        return
    finder = document.Content.Find
    finder.ClearFormatting()
    finder.Replacement.ClearFormatting()
    finder.Execute(
        FindText=old_text,
        ReplaceWith=new_text,
        Replace=2,
        MatchCase=True,
    )


def _update_report_dates(document: object, test_date: datetime) -> None:
    content = document.Content.Text
    new_date = _format_date(test_date)
    for old_date in sorted(set(re.findall(r"\d{4}年\d{1,2}月\d{1,2}日", content))):
        _replace_all(document, old_date, new_date)

    new_month = f"{test_date.year}年{test_date.month}月"
    for old_month in sorted(set(re.findall(r"\d{4}年\d{1,2}月(?!\d+日)", content))):
        _replace_all(document, old_month, new_month)


def _set_paragraph_text(paragraph: object, text: str) -> None:
    paragraph_range = paragraph.Range
    paragraph_range.End = paragraph_range.End - 1
    paragraph_range.Text = text


def _update_event_paragraphs(document: object, events: list[str]) -> None:
    matching_indexes: list[int] = []
    for index in range(1, document.Paragraphs.Count + 1):
        paragraph_text = document.Paragraphs(index).Range.Text
        if "试验开始" in paragraph_text:
            matching_indexes.append(index)
    if len(matching_indexes) != len(events):
        raise ValueError(
            f"报告模板中找到{len(matching_indexes)}条试验过程描述，"
            f"但记录表中有{len(events)}组试验"
        )

    for index, event in reversed(list(zip(matching_indexes, events))):
        _set_paragraph_text(document.Paragraphs(index), event)


def _write_table(document: object, table_index: int, values: list[list[str]]) -> None:
    table = document.Tables(table_index)
    if table.Rows.Count != len(values) or table.Columns.Count != len(values[0]):
        raise ValueError(
            f"报告第{table_index}张表尺寸为{table.Rows.Count}x{table.Columns.Count}，"
            f"与计算数据{len(values)}x{len(values[0])}不一致"
        )
    for row_index, row in enumerate(values, start=1):
        for column_index, value in enumerate(row, start=1):
            try:
                cell = table.Cell(row_index, column_index)
            except pywintypes.com_error as error:
                if value == "":
                    continue
                raise ValueError(
                    f"报告第{table_index}张表第{row_index}行"
                    f"第{column_index}列为合并单元格续格，不能写入非空值"
                ) from error
            cell.Range.Text = value


def _update_average_droop(document: object, values: list[str]) -> None:
    paragraphs: list[tuple[int, str]] = []
    for index in range(1, document.Paragraphs.Count + 1):
        text = document.Paragraphs(index).Range.Text.rstrip("\r\x07")
        if "平均不等率为" in text:
            paragraphs.append((index, text))
    if len(paragraphs) != len(values):
        raise ValueError(
            f"报告中有{len(paragraphs)}处平均不等率描述，"
            f"但计算表提供{len(values)}个工况结果"
        )

    for (index, text), value in reversed(list(zip(paragraphs, values))):
        match = re.search(r"平均不等率为\s*[\d.]+%", text)
        if match is None:
            raise ValueError(f"无法更新报告中的平均不等率: {text}")
        updated = text[:match.start()] + f"平均不等率为{value}%" + text[match.end():]
        if updated != text:
            _set_paragraph_text(document.Paragraphs(index), updated)


def generate_report(excel_path: Path, template_path: Path, output_path: Path) -> None:
    for path in (excel_path, template_path):
        if not path.is_file():
            raise FileNotFoundError(f"文件不存在: {path}")
    if output_path.suffix.lower() != ".doc":
        raise ValueError("输出文件必须使用.doc格式")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook_app = win32com.client.DispatchEx("Excel.Application")
    workbook = None
    try:
        workbook_app.Visible = False
        workbook_app.DisplayAlerts = False
        workbook = workbook_app.Workbooks.Open(
            str(excel_path),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
        )
        workbook_app.CalculateFullRebuild()
        table_values, test_date, average_droop = _read_calculated_tables(workbook)
        events = _read_test_events(workbook, test_date)
    finally:
        try:
            if workbook is not None:
                workbook.Close(False)
        finally:
            workbook_app.Quit()

    descriptor, temporary_name = tempfile.mkstemp(
        prefix="spi_report_",
        suffix=".doc",
        dir=output_path.parent,
    )
    os.close(descriptor)
    temporary_path = Path(temporary_name)
    shutil.copy2(template_path, temporary_path)

    word_app = win32com.client.DispatchEx("Word.Application")
    document = None
    try:
        word_app.Visible = False
        word_app.DisplayAlerts = 0
        document = word_app.Documents.Open(
            str(temporary_path),
            ReadOnly=False,
            AddToRecentFiles=False,
        )
        _update_report_dates(document, test_date)
        _update_event_paragraphs(document, events)
        for (main_table_index, summary_table_index), offset in zip(WORD_TABLES, range(0, 6, 2)):
            _write_table(document, main_table_index, table_values[offset])
            _write_table(document, summary_table_index, table_values[offset + 1])
        _update_average_droop(document, average_droop)
        document.SaveAs2(str(output_path), FileFormat=0, AddToRecentFiles=False)
    finally:
        try:
            if document is not None:
                document.Close(False)
        finally:
            word_app.Quit()
            temporary_path.unlink(missing_ok=True)

    if not output_path.is_file() or output_path.stat().st_size == 0:
        raise OSError(f"Word未生成有效报告文件: {output_path}")


def main() -> None:
    root = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="从一次调频试验记录表生成Word报告")
    parser.add_argument("--excel", type=Path, default=root / EXCEL_FILENAME, help="输入的.xls记录表")
    parser.add_argument("--template", type=Path, default=root / REPORT_FILENAME, help="Word报告模板")
    parser.add_argument("--output", type=Path, default=root / REPORT_FILENAME, help="生成的.doc报告路径")
    arguments = parser.parse_args()

    generate_report(arguments.excel, arguments.template, arguments.output)
    print(f"报告已生成: {arguments.output.resolve()}")


if __name__ == "__main__":
    main()