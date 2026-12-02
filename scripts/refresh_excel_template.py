#!/usr/bin/env python3
"""Refresh an Excel template and publish recipe-driven, recalculated exports."""

import argparse
from contextlib import ExitStack, closing, contextmanager, nullcontext, suppress
import csv
from datetime import date, datetime, time, timedelta
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import monotonic, sleep

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, to_excel

from normalize_table import PHONE_RE, clean_phone


STATE_SHEET = "_RefreshState"
STATE_VERSION = "excel-template-refresh/v1"
EXCEL_MAX_ROW = 1048576
EXCEL_MAX_COLUMN = 16384
IMTASK_IDENTITY_COLUMNS = ("手机号", "姓名")
EXCEL_ERRORS = {2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?",
                2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2050: "#CALC!"}


class EngineUnavailable(RuntimeError):
    """The requested calculation application could not start."""


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def bounds(address):
    left, top, right, bottom = range_boundaries(address)
    if not all((left, top, right, bottom)) or not (
        left <= right <= EXCEL_MAX_COLUMN and top <= bottom <= EXCEL_MAX_ROW
    ):
        raise ValueError(f"不是有效的 Excel 单元格区域: {address}")
    return left, top, right, bottom


def cell_position(address):
    left, top, right, bottom = bounds(address)
    if (left, top) != (right, bottom):
        raise ValueError(f"需要单个单元格: {address}")
    return top, left


def formula_columns(spec):
    columns = []
    for span in spec.split(",") if spec else ():
        match = re.fullmatch(r"([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?", span.strip())
        if not match:
            raise ValueError(f"无效的公式列范围: {span}")
        first, last = (column.upper() for column in (match[1], match[2] or match[1]))
        left, _, right, _ = bounds(f"{first}1:{last}1")
        columns.extend(range(left, right + 1))
    return sorted(set(columns))


def timestamp_from_name(filename, spec):
    match = re.search(spec["pattern"], filename)
    if not match:
        raise ValueError("源文件名与时间戳正则不匹配")
    group = spec.get("group", "timestamp" if "timestamp" in match.groupdict() else 0)
    value = datetime.strptime(match.group(group), spec["input_format"])
    return value, value.strftime(spec.get("output_format", "%Y-%m-%d %H:%M"))


@contextmanager
def book_values(path, **kwargs):
    book = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False, **kwargs)
    try:
        yield book
    finally:
        book.close()


def read_source(path, spec):
    header_row = int(spec.get("source_header_row", 1))
    if header_row < 1:
        raise ValueError("source_header_row 必须大于或等于 1")
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("原始数据需要 .xlsx 或 .xlsm 文件")
    with book_values(path) as book:
        def source_values():
            for row in book[spec["source_sheet"]].iter_rows(min_row=header_row):
                for cell in row:
                    if cell.data_type == "e":
                        raise ValueError(f"原始数据含 Excel 错误值: {cell.coordinate}")
                yield tuple(cell.value for cell in row)

        rows = source_values()
        header = list(next(rows, ()))
        while header and header[-1] in (None, ""):
            header.pop()
        if not header:
            raise ValueError("源表头为空")
        width = len(header)
        data = []
        for row in rows:
            if any(value not in (None, "") for value in row[width:]):
                raise ValueError("原始数据存在超出表头宽度的列")
            data.append(list(row[:width]) + [None] * max(0, width - len(row)))
        while data and all(value in (None, "") for value in data[-1]):
            data.pop()
    return header, data


def calculation_marker(stamp):
    return int(stamp.strftime("%Y%m%d%H%M%S"))


def compare_headers(actual, expected, label):
    if len(actual) != len(expected):
        raise ValueError(f"{label}列数不符: 预期 {len(expected)}，实际 {len(actual)}")
    mismatches = [str(i) for i, (a, b) in enumerate(zip(actual, expected), 1)
                  if ("" if a is None else str(a).strip()) != ("" if b is None else str(b).strip())]
    if mismatches:
        raise ValueError(f"{label}表头不一致，差异列序号: {', '.join(mismatches[:12])}")


def excel_errors(area):
    from pywintypes import com_error

    counts = {}
    for cell_type in (2, -4123):  # constants, formulas
        try:
            matches = area.SpecialCells(cell_type, 16)  # Excel error values only
        except com_error as exc:
            if not exc.excepinfo or exc.excepinfo[5] != -2146827284:  # no matching cells
                raise
            continue
        for cell in matches.Cells:
            code = int(cell.Value2) & 0xffff
            error = EXCEL_ERRORS.get(code, f"Excel error {code}")
            counts[error] = counts.get(error, 0) + 1
    return counts


def read_excel_source(book, spec, target_epoch):
    if "source_sheet" not in spec:
        raise ValueError("配方缺少 source_sheet")
    sheet = book.Worksheets.Item(spec["source_sheet"])
    top = int(spec.get("source_header_row", 1))
    if not 1 <= top < EXCEL_MAX_ROW:
        raise ValueError("source_header_row 超出工作表范围")
    source = ExcelSheet(sheet, CALENDAR_MAC_1904 if book.Date1904 else CALENDAR_WINDOWS_1900)
    right = source.last_header_column(top, 1)
    area = source.area(top, 1, EXCEL_MAX_ROW, EXCEL_MAX_COLUMN)
    last = area.Find("*", area.Cells(1, 1), -4123, 2, 1, 2, False, False, False)
    edge = area.Find("*", area.Cells(1, 1), -4123, 2, 2, 2, False, False, False)
    if last is None or right < 1:
        raise ValueError("原始表没有有效表头")
    data_area = source.area(top, 1, int(last.Row), int(edge.Column))
    if excel_errors(data_area):
        raise ValueError("原始表包含 Excel 单元格错误")
    # Value2 transfers the whole SAFEARRAY without the per-cell date/currency conversions.
    values = data_area.Value2 if source.epoch == target_epoch else data_area.Value
    if int(last.Row) == top and int(edge.Column) == 1:
        values = ((values,),)
    header, *rows = values
    while header and header[-1] in (None, ""):
        header = header[:-1]
    if not header:
        raise ValueError("原始表没有有效表头")
    width = len(header)
    if len(values[0]) > width:
        if any(any(value not in (None, "") for value in row[width:]) for row in rows):
            raise ValueError("原始数据存在超出表头宽度的列")
        rows = [row[:width] for row in rows]
    while rows and all(value in (None, "") for value in rows[-1]):
        rows.pop()
    return header, rows


class ExcelSheet:
    def __init__(self, sheet, epoch):
        self.sheet, self.epoch = sheet, epoch

    def area(self, top, left, bottom, right):
        return self.sheet.Range(self.sheet.Cells(top, left), self.sheet.Cells(bottom, right))

    def values(self, top, left, bottom, right):
        value = self.area(top, left, bottom, right).Value2
        if top == bottom and left == right:
            return [[value]]
        return [list(row) for row in value]

    def write(self, top, left, rows):
        def excel_value(value):
            if isinstance(value, str):
                return "'" + value
            if isinstance(value, (datetime, date, time, timedelta)):
                return to_excel(value, self.epoch)
            return value

        if rows:
            # Bulk assignment avoids a COM call for every cell in the source table.
            width = len(rows[0])
            block_rows = max(1, 500000 // width)
            for offset in range(0, len(rows), block_rows):
                block = tuple(tuple(excel_value(v) for v in row) for row in rows[offset:offset + block_rows])
                start = top + offset
                self.area(start, left, start + len(block) - 1, left + width - 1).Value2 = (
                    block[0][0] if len(block) == width == 1 else block
                )

    def last_row(self, top, left, right):
        area = self.area(top, left, EXCEL_MAX_ROW, right)
        hit = area.Find("*", area.Cells(1, 1), -4123, 2, 1, 2, False, False, False)
        return int(hit.Row) if hit is not None else top - 1

    def last_header_column(self, row, left):
        area = self.area(row, left, row, EXCEL_MAX_COLUMN)
        hit = area.Find("*", area.Cells(1, 1), -4123, 2, 2, 2, False, False, False)
        return int(hit.Column) if hit is not None else left - 1

    def clear(self, top, left, bottom, right):
        if top <= bottom:
            self.area(top, left, bottom, right).ClearContents()

    def formula(self, row, column):
        cell = self.sheet.Cells(row, column)
        return cell.Formula if cell.HasFormula else None

    def fill(self, first, last, column, seed):
        if self.formula(first, column) != seed:
            self.sheet.Cells(first, column).Formula = seed
        if last > first:
            self.area(first, column, last, column).FillDown()


class OpenpyxlSheet:
    def __init__(self, sheet):
        self.sheet = sheet

    def values(self, top, left, bottom, right):
        return [list(row) for row in self.sheet.iter_rows(min_row=top, min_col=left, max_row=bottom,
                                                         max_col=right, values_only=True)]

    def write(self, top, left, rows):
        for row, values in enumerate(rows, top):
            for column, value in enumerate(values, left):
                cell = self.sheet.cell(row, column)
                cell.value = value
                if isinstance(value, str):
                    cell.data_type = "s"

    def last_row(self, top, left, right):
        return max((cell.row for cell in self.sheet._cells.values()
                    if cell.row >= top and left <= cell.column <= right and cell.value is not None),
                   default=top - 1)

    def last_header_column(self, row, left):
        return max((cell.column for cell in self.sheet._cells.values()
                    if cell.row == row and cell.column >= left and cell.value not in (None, "")),
                   default=left - 1)

    def clear(self, top, left, bottom, right):
        if top > bottom:
            return
        for row in self.sheet.iter_rows(min_row=top, min_col=left, max_row=bottom, max_col=right):
            for cell in row:
                cell.value = None

    def formula(self, row, column):
        cell = self.sheet.cell(row, column)
        return cell.value if cell.data_type == "f" else None

    def fill(self, first, last, column, seed):
        first_cell = self.sheet.cell(first, column)
        translator = Translator(seed, origin=first_cell.coordinate)
        for row in range(first, last + 1):
            cell = self.sheet.cell(row, column)
            cell.value = translator.translate_formula(cell.coordinate)


def refresh_sheets(sheet_at, state, read_previous, recipe, header, rows, stamp, display_stamp):
    inject, timestamp = recipe["inject"], recipe["timestamp_cell"]
    top, left = cell_position(inject["target_start"])
    right, last = left + len(header) - 1, top + len(rows)
    if right > EXCEL_MAX_COLUMN or last > EXCEL_MAX_ROW or top == EXCEL_MAX_ROW:
        raise ValueError("数据超出 Excel 工作表边界")
    first = top + 1
    target = sheet_at(inject["target_sheet"])
    expected = inject.get("expected_headers")
    header_right = target.last_header_column(top, left) if expected is None else right
    existing_headers = target.values(top, left, top, header_right)[0] if header_right >= left else []
    if expected is None:
        expected = existing_headers
    elif any(value not in ("", None) for value in existing_headers):
        compare_headers(existing_headers, expected, "模板")
    compare_headers(header, expected, "原始表")
    columns = formula_columns(inject.get("formula_columns"))
    if any(left <= column <= right for column in columns):
        raise ValueError("公式列与原始数据写入区域重叠")
    old_last = target.last_row(first, left, right)
    state_version, old_day_text = state.values(1, 1, 1, 2)[0]
    if state_version not in (None, STATE_VERSION):
        raise ValueError("工作簿的状态页与保留名称冲突")
    seeds = {}
    for column in columns:
        seed = target.formula(first, column)
        if not seed and state_version:
            seed = state.values(3, column, 3, column)[0][0]
        if not isinstance(seed, str) or not seed.startswith("="):
            raise ValueError(f"公式列缺少种子公式: {get_column_letter(column)}{first}")
        seeds[column] = seed

    timestamp_sheet = sheet_at(timestamp["sheet"])
    timestamp_row, timestamp_column = cell_position(timestamp["cell"])
    rollover = inject.get("rollover_sheet")
    if STATE_SHEET in (inject["target_sheet"], timestamp["sheet"], rollover):
        raise ValueError("配方工作表不能使用保留状态页")
    if timestamp["sheet"] == inject["target_sheet"] and timestamp_row >= top and (
        left <= timestamp_column <= right or timestamp_column in columns
    ):
        raise ValueError("时间戳单元格与目标数据区域重叠")
    previous_day = old_day_text or inject.get("rollover_initial_date")
    rolled = False
    if rollover:
        if rollover == inject["target_sheet"]:
            raise ValueError("滚存页与目标页必须不同")
        yesterday = sheet_at(rollover)
        if not previous_day and old_last >= first:
            output_format = timestamp.get("output_format", "%Y-%m-%d %H:%M")
            old_value = timestamp_sheet.values(timestamp_row, timestamp_column, timestamp_row, timestamp_column)[0][0]
            if "%Y" in output_format and old_value:
                with suppress(ValueError):
                    previous_day = datetime.strptime(str(old_value), output_format).date().isoformat()
            if not previous_day:
                raise ValueError("无法确认旧数据日期，请配置 rollover_initial_date")
        if previous_day:
            previous_day = date.fromisoformat(str(previous_day))
            if stamp.date() < previous_day:
                raise ValueError("源文件日期早于工作簿日期，拒绝反向滚存")
            if stamp.date() > previous_day:
                # Retain the prior values, including the calculated helper columns.
                ranges = [(left, right), *((column, column) for column in columns)]
                snapshot_left, snapshot_right = min(left, *[a for a, _ in ranges]), max(right, *[b for _, b in ranges])
                snapshot = read_previous(inject["target_sheet"], top, snapshot_left, old_last, snapshot_right)
                for start, end in ranges:
                    old_yesterday = yesterday.last_row(first, start, end)
                    yesterday.write(top, start, [row[start - snapshot_left:end - snapshot_left + 1] for row in snapshot])
                    yesterday.clear(old_last + 1, start, old_yesterday, end)
                rolled = True

    target.write(top, left, [header, *rows])
    target.clear(last + 1, left, old_last, right)
    for column, seed in seeds.items():
        previous_last = target.last_row(first, column, column)
        if rows:
            target.fill(first, last, column, seed)
        target.clear(last + 1, column, previous_last, column)
        state.write(3, column, [[seed]])
    timestamp_sheet.write(timestamp_row, timestamp_column, [[display_stamp]])
    state.write(1, 1, [[STATE_VERSION, stamp.date().isoformat()]])
    state.fill(2, 2, 1, f"={calculation_marker(stamp)}+1")
    return rolled


@contextmanager
def excel_application():
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise EngineUnavailable("当前 Python 缺少 pywin32") from exc
    pythoncom.CoInitialize()
    application = None
    try:
        try:
            application = win32com.client.DispatchEx("Excel.Application")
            application.Visible = False
            application.DisplayAlerts = False
            application.ScreenUpdating = False
            application.EnableEvents = False
            application.AskToUpdateLinks = False
            application.AutomationSecurity = 3
        except Exception as exc:
            raise EngineUnavailable("无法启动本机 Excel COM") from exc
        yield application
    finally:
        if application is not None:
            with suppress(Exception):
                application.Quit()
        pythoncom.CoUninitialize()


def set_excel_print_area(sheet, area):
    page = sheet.PageSetup
    page.PrintArea = area
    page.PrintTitleRows = ""
    page.PrintTitleColumns = ""
    page.Orientation = 2
    page.Zoom = False
    page.FitToPagesWide = 1
    page.FitToPagesTall = 1
    for name in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin"):
        setattr(page, name, 0)
    for side in ("Left", "Center", "Right"):
        setattr(page, side + "Header", "")
        setattr(page, side + "Footer", "")
    page.DifferentFirstPageHeaderFooter = False
    page.OddAndEvenPagesHeaderFooter = False
    page.PrintHeadings = False
    page.PrintGridlines = False
    page.BlackAndWhite = False
    page.Draft = False


def export_excel_pdfs(app, book, images, pdfs):
    pending = list(zip(images, pdfs))
    while pending:
        group, remaining = {}, []
        for image, pdf in pending:
            sheet = book.Worksheets.Item(image["sheet"])
            index = int(sheet.Index)
            if index in group:
                remaining.append((image, pdf))
            else:
                if sheet.Visible != -1:
                    sheet.Visible = -1
                group[index] = (sheet, image["range"], pdf)
        ordered = [group[index] for index in sorted(group)]
        app.PrintCommunication = False
        try:
            for sheet, area, _ in ordered:
                set_excel_print_area(sheet, area)
        finally:
            app.PrintCommunication = True
        if len(ordered) == 1:
            sheet, _, pdf = ordered[0]
            sheet.ExportAsFixedFormat(0, str(pdf), 0, False, False)
        else:
            import pypdfium2
            from pywintypes import com_error

            combined = ordered[0][2].with_suffix(".group.pdf")
            try:
                for index, (sheet, _, _) in enumerate(ordered):
                    sheet.Select(index == 0)
                app.ActiveSheet.ExportAsFixedFormat(0, str(combined), 0, False, False)
                with closing(pypdfium2.PdfDocument(combined)) as document:
                    if len(document) != len(ordered):
                        raise ValueError("选定工作表的合并 PDF 页数不符")
                    for index, (_, _, pdf) in enumerate(ordered):
                        with closing(pypdfium2.PdfDocument.new()) as single:
                            single.import_pages(document, [index])
                            single.save(pdf)
            except (com_error, ValueError):
                for sheet, _, pdf in ordered:
                    sheet.Select(True)
                    sheet.ExportAsFixedFormat(0, str(pdf), 0, False, False)
            finally:
                ordered[0][0].Select(True)
        pending = remaining


def run_excel(workbook, raw, recipe, stamp, display_stamp, pdfs):
    with excel_application() as app:
        book = app.Workbooks.Open(str(workbook), 0, False, IgnoreReadOnlyRecommended=True, AddToMru=False)
        try:
            if book.ReadOnly:
                raise RuntimeError("Excel 以只读方式打开工作簿")
            app.Calculation = -4135
            epoch = CALENDAR_MAC_1904 if book.Date1904 else CALENDAR_WINDOWS_1900
            raw_book = app.Workbooks.Open(str(raw), 0, True, IgnoreReadOnlyRecommended=True, AddToMru=False)
            try:
                header, rows = read_excel_source(raw_book, recipe["inject"], epoch)
            finally:
                raw_book.Close(False)
            sheets = book.Worksheets
            if STATE_SHEET not in [sheets.Item(i).Name for i in range(1, sheets.Count + 1)]:
                metadata = sheets.Add(After=sheets.Item(sheets.Count))
                metadata.Name = STATE_SHEET
                metadata.Visible = 0
            sheet_at = lambda name: ExcelSheet(sheets.Item(name), epoch)
            def read_previous(name, top, left, bottom, right):
                return sheet_at(name).values(top, left, bottom, right)

            rolled = refresh_sheets(sheet_at, sheet_at(STATE_SHEET), read_previous, recipe, header, rows,
                                    stamp, display_stamp)
            app.CalculateFullRebuild()
            until = monotonic() + 120
            while app.CalculationState != 0:
                if monotonic() > until:
                    raise RuntimeError("Excel 重算未在 120 秒内完成")
                sleep(0.1)
            if sheets.Item(STATE_SHEET).Range("A2").Value2 != calculation_marker(stamp) + 1:
                raise RuntimeError("Excel 重算后缺少有效计算结果")
            errors = {}
            for sheet in sheets:
                if sheet.Name != STATE_SHEET:
                    for error, count in excel_errors(sheet.UsedRange).items():
                        errors[error] = errors.get(error, 0) + count
            check_error_counts(errors, recipe)
            captions = [sheets.Item(image["sheet"]).Range(image["caption_cell"]).Value2
                        for image in recipe.get("image_exports", [])]
            app.Calculation = -4105
            book.Save()
            # Print settings apply only to the disposable open copy after Save.
            export_excel_pdfs(app, book, recipe.get("image_exports", []), pdfs)
        finally:
            book.Close(False)
    return rolled, len(header), len(rows), errors, captions


def libreoffice_executable():
    for path in (os.environ.get("SOFFICE"), shutil.which("soffice.com"), shutil.which("soffice"),
                 r"C:\Program Files\LibreOffice\program\soffice.com",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.com"):
        if path and Path(path).is_file():
            return Path(path)
    return None


def lo_convert(executable, profile, source, format_name, directory, timeout=180):
    directory.mkdir(exist_ok=True)
    expected = directory / source.with_suffix("." + format_name.split(":")[0]).name
    proc = subprocess.run(
        [str(executable), f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to",
         format_name, "--outdir", str(directory), str(source)],
        capture_output=True, timeout=timeout,
    )
    if proc.returncode or not expected.is_file() or not expected.stat().st_size:
        raise RuntimeError(f"LibreOffice 转换失败: {format_name.split(':')[0]}")
    return expected


def lo_print_copy(source, destination, image):
    book = openpyxl.load_workbook(source, keep_links=False)
    try:
        sheet = book[image["sheet"]]
        sheet.sheet_state = "visible"
        book.active = book.index(sheet)
        for other in book.worksheets:
            if other != sheet:
                other.sheet_state = "hidden"
                other.print_area = None
        sheet.print_area = image["range"]
        sheet.print_title_rows = None
        sheet.print_title_cols = None
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.scale = None
        sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1
        for field in ("left", "right", "top", "bottom", "header", "footer"):
            setattr(sheet.page_margins, field, 0)
        for group in ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"):
            for side in ("left", "center", "right"):
                getattr(getattr(sheet, group), side).text = None
        book.calculation.fullCalcOnLoad = True
        book.save(destination)
    finally:
        book.close()


def run_libreoffice(workbook, template, raw, recipe, stamp, display_stamp, pdfs):
    executable = libreoffice_executable()
    if executable is None:
        raise EngineUnavailable("未找到 LibreOffice soffice")
    header, rows = read_source(raw, recipe["inject"])
    parent = workbook.parent
    profile = parent / "lo-profile"
    book = openpyxl.load_workbook(workbook, keep_links=False)
    try:
        if STATE_SHEET not in book.sheetnames:
            book.create_sheet(STATE_SHEET).sheet_state = "hidden"
        sheet_at = lambda name: OpenpyxlSheet(book[name])
        def read_previous(name, top, left, bottom, right):
            with book_values(template) as previous:
                return list(previous[name].iter_rows(min_row=top, max_row=bottom, min_col=left,
                                                     max_col=right, values_only=True))

        rolled = refresh_sheets(sheet_at, sheet_at(STATE_SHEET), read_previous, recipe, header, rows,
                                stamp, display_stamp)
        book.calculation.calcMode = "auto"
        book.calculation.fullCalcOnLoad = True
        book.save(workbook)
    finally:
        book.close()
    calculated = lo_convert(executable, profile, workbook, "xlsx:Calc MS Excel 2007 XML", parent / "calculated")
    os.replace(calculated, workbook)
    for index, (image, pdf) in enumerate(zip(recipe.get("image_exports", []), pdfs)):
        print_copy = parent / f"print-{index}.xlsx"
        lo_print_copy(workbook, print_copy, image)
        converted = lo_convert(executable, profile, print_copy, "pdf:calc_pdf_Export", parent / "pdf")
        os.replace(converted, pdf)
    return rolled, len(header), len(rows), None, None


def pdf_to_png(pdf, output, dpi):
    import pypdfium2
    from PIL import Image, ImageChops

    if not 150 <= dpi <= 600:
        raise ValueError("PNG 分辨率须在 150 到 600 DPI 之间")
    with closing(pypdfium2.PdfDocument(pdf)) as document:
        if len(document) != 1:
            raise ValueError(f"打印区域应恰好一页，实际为 {len(document)} 页")
        with closing(document[0]) as page:
            with closing(page.render(scale=dpi / 72)) as bitmap:
                image = bitmap.to_pil().convert("RGB")
    background = Image.new("RGB", image.size, (255, 255, 255))
    box = ImageChops.difference(image, background).getbbox()
    if box is None:
        raise ValueError("PDF 页面为空，未生成图片")
    left, top, right, bottom = box
    image.crop((max(0, left - 2), max(0, top - 2), min(image.width, right + 2),
                min(image.height, bottom + 2))).save(output, dpi=(dpi, dpi))


def checked_errors(book, recipe):
    counts = {}
    for sheet in book.worksheets:
        if sheet.title == STATE_SHEET:
            continue
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type == "e":
                    counts[cell.value] = counts.get(cell.value, 0) + 1
    check_error_counts(counts, recipe)
    return counts


def check_error_counts(counts, recipe):
    blocked = set(recipe.get("fail_on_errors", ["#REF!", "#VALUE!", "#NAME?"]))
    failures = {name: count for name, count in counts.items() if name in blocked}
    if failures:
        raise ValueError(f"重算后存在公式错误: {failures}")


def save_values_only(workbook, cache, spec, output):
    book = openpyxl.load_workbook(workbook, keep_links=False)
    try:
        keep = spec["sheets"]
        if not keep or STATE_SHEET in keep or not set(keep).issubset(book.sheetnames):
            raise ValueError("clean_xlsx.sheets 必须为有效的报表页清单")
        for sheet in list(book.worksheets):
            if sheet.title not in keep:
                book.remove(sheet)
                continue
            for cached_row in cache[sheet.title].iter_rows():
                for cached in cached_row:
                    if not hasattr(cached, "coordinate"):
                        continue
                    cell = sheet[cached.coordinate]
                    if cell.data_type == "f":
                        cell.value = cached.value
                        cell.data_type = cached.data_type
            sheet.sheet_state = "visible"
        book.active = 0
        book.save(output)
    finally:
        book.close()


def keyed_rows(rows):
    headers = [str(value).strip() if value is not None else "" for value in next(rows, ())]
    named = [name for name in headers if name]
    if not named or len(set(named)) != len(named):
        raise ValueError("映射或 CSV 抽取表头缺失或重复")
    records = [dict(zip(headers, row)) for row in rows if any(v not in ("", None) for v in row)]
    return set(named), records


def mapping_rows(path, spec):
    header_row = int(spec.get("header_row", 1))
    if header_row < 1:
        raise ValueError("映射表 header_row 必须大于或等于 1")
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            rows = csv.reader(stream)
            for _ in range(header_row - 1):
                next(rows, None)
            return keyed_rows(rows)
    with book_values(path) as book:
        return keyed_rows(book[spec.get("sheet", book.sheetnames[0])].iter_rows(
            min_row=header_row, values_only=True))


def value_text(value):
    return "" if value is None else str(value).strip()


def save_imtask_csv(cache, recipe_dir, spec, output):
    row = int(spec.get("header_row", 1))
    if row < 1:
        raise ValueError("imtask_csv.header_row 必须大于或等于 1")
    first, last, start, end = None, None, row, None
    if "range" in spec:
        first, start, last, end = bounds(spec["range"])
    headings, rows = keyed_rows(cache[spec["sheet"]].iter_rows(
        min_row=start, min_col=first, max_col=last, max_row=end, values_only=True))
    rules = spec["columns"]
    lookup, mapping_headings = {}, set()
    mapping = spec.get("mapping")
    if mapping:
        mapping_headings, entries = mapping_rows(recipe_dir / mapping["path"], mapping)
        if mapping["key"] not in mapping_headings or mapping["source_key"] not in headings:
            raise ValueError("映射连接列不在其对应表头中")
        for entry in entries:
            key = value_text(entry[mapping["key"]])
            if not key or key in lookup:
                raise ValueError("外部映射表存在空键或重复键")
            lookup[key] = entry
    phone, name = IMTASK_IDENTITY_COLUMNS
    if phone not in rules or name not in rules:
        raise ValueError("IMTask CSV 配方缺少手机号或姓名列")
    for rule in rules.values():
        if isinstance(rule, str) and rule in headings:
            continue
        if isinstance(rule, dict) and rule.get("mapping") in mapping_headings:
            continue
        raise ValueError("CSV 输出列引用的表头不存在")
    phone_keys = set()
    with output.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=[*IMTASK_IDENTITY_COLUMNS,
                                                    *(key for key in rules if key not in IMTASK_IDENTITY_COLUMNS)])
        writer.writeheader()
        for index, record in enumerate(rows, start + 1):
            key = value_text(record[mapping["source_key"]]) if mapping else ""
            mapped = lookup.get(key)
            if mapping and mapped is None:
                raise ValueError(f"CSV 源行 {index} 无匹配的外部映射键")
            fields = {name: value_text(record[rule] if isinstance(rule, str) else mapped[rule["mapping"]])
                      for name, rule in rules.items()}
            fields[phone] = clean_phone(fields[phone])
            if not PHONE_RE.fullmatch(fields[phone]) or fields[phone] in phone_keys or not fields[name]:
                raise ValueError(f"CSV 源行 {index} 手机号无效或重复，或姓名为空")
            phone_keys.add(fields[phone])
            writer.writerow(fields)
    return len(rows)


def destination(root, value, suffix):
    result = (root / value).resolve()
    if result.suffix.lower() != suffix or not result.is_relative_to(root):
        raise ValueError(f"出口须是输出目录内的 {suffix} 路径")
    return result


@contextmanager
def output_lock(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    lock = path.with_name(f".{path.name}.refresh.lock")
    try:
        handle = lock.open("x", encoding="utf-8")
    except FileExistsError as exc:
        raise RuntimeError("输出正在刷新，或上次异常结束留下锁文件") from exc
    try:
        with handle:
            handle.write(str(os.getpid()))
        yield
    finally:
        lock.unlink(missing_ok=True)


def publish(files):
    """Prepare replacements on each destination volume, then publish the manifest last."""
    with ExitStack() as stack:
        prepared, installed = [], []
        for source, target in files:
            target.parent.mkdir(parents=True, exist_ok=True)
            staging = Path(stack.enter_context(TemporaryDirectory(prefix=".refresh-", dir=target.parent)))
            replacement, backup = staging / "new", staging / "previous"
            shutil.copy2(source, replacement)
            existed = target.exists()
            if existed:
                shutil.copy2(target, backup)
            prepared.append((replacement, target, backup if existed else None))
        try:
            for replacement, target, backup in prepared:
                os.replace(replacement, target)
                installed.append((target, backup))
        except OSError:
            for target, backup in reversed(installed):
                if backup:
                    os.replace(backup, target)
                else:
                    target.unlink()
            raise


def refresh(recipe_path, raw, template, output, output_dir, engine):
    recipe = read_json(recipe_path)
    exports = recipe.get("exports", {})
    for key in ("image_exports", "clean_xlsx", "imtask_csv"):
        if key in exports:
            if key in recipe:
                raise ValueError(f"配方重复定义出口: {key}")
            recipe[key] = exports[key]
    engine = engine or recipe.get("recalc", {}).get("engine", "auto")
    if engine not in ("auto", "excel", "libreoffice"):
        raise ValueError("recalc.engine 须为 auto、excel 或 libreoffice")
    if template.suffix.lower() != ".xlsx" or output.suffix.lower() != ".xlsx":
        raise ValueError("模板及保存目标须为 .xlsx")
    if raw in (template, output):
        raise ValueError("原始表与模板或保存目标必须为不同文件")
    image_specs = recipe.get("image_exports", [])
    destinations = [destination(output_dir, image["output_png"], ".png") for image in image_specs]
    clean, csv_spec = recipe.get("clean_xlsx"), recipe.get("imtask_csv")
    clean_path = destination(output_dir, clean["output_xlsx"], ".xlsx") if clean else None
    csv_path = destination(output_dir, csv_spec["output_csv"], ".csv") if csv_spec else None
    manifest_path = output_dir / "manifest.json"
    targets = [output, manifest_path, *destinations, *[path for path in (clean_path, csv_path) if path]]
    if len(set(targets)) != len(targets) or any(path in (raw, recipe_path, template) for path in targets[1:]):
        raise ValueError("输出路径重复或与输入文件冲突")
    if csv_spec and csv_spec.get("mapping"):
        mapping_path = (recipe_path.parent / csv_spec["mapping"]["path"]).resolve()
        if mapping_path in targets:
            raise ValueError("输出路径与外部映射表冲突")
    for image in image_specs:
        left, top, right, bottom = bounds(image["range"])
        row, col = cell_position(image["caption_cell"])
        if top <= row <= bottom and left <= col <= right:
            raise ValueError("caption_cell 必须位于图片范围之外")
    if image_specs:
        import pypdfium2  # noqa: F401
        from PIL import Image  # noqa: F401

    start = monotonic()
    if raw.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("原始表须为 .xlsx 或 .xlsm")
    stamp, display_stamp = timestamp_from_name(raw.name, recipe["timestamp_cell"])
    with ExitStack() as stack:
        for target in sorted((output, manifest_path)):
            stack.enter_context(output_lock(target))
        root = Path(stack.enter_context(TemporaryDirectory(prefix="imtask-excel-refresh-")))
        calculated = root / "refreshed.xlsx"
        shutil.copy2(template, calculated)
        pdfs = [root / f"table-{i}.pdf" for i in range(len(image_specs))]
        args = calculated, raw, recipe, stamp, display_stamp, pdfs
        selected = engine
        if engine in ("auto", "excel") and sys.platform == "win32":
            try:
                result = run_excel(*args)
                selected = "excel"
            except EngineUnavailable as excel_failure:
                if engine == "excel":
                    raise
                try:
                    result = run_libreoffice(calculated, template, *args[1:])
                    selected = "libreoffice"
                except EngineUnavailable as lo_failure:
                    raise EngineUnavailable(f"{excel_failure}；{lo_failure}，无法重算") from lo_failure
        elif engine == "excel":
            raise EngineUnavailable("Excel COM 需要 Windows")
        else:
            result = run_libreoffice(calculated, template, *args[1:])
            selected = "libreoffice"
        rolled, columns, rows, errors, captions = result
        files = [(calculated, output)]
        items = []
        csv_rows = None
        with (book_values(calculated) if selected == "libreoffice" or clean or csv_spec else nullcontext()) as cache:
            if cache is not None and cache[STATE_SHEET]["A2"].value != calculation_marker(stamp) + 1:
                raise RuntimeError("重算后的工作簿缺少有效计算缓存")
            if errors is None:
                errors = checked_errors(cache, recipe)
                captions = [cache[image["sheet"]][image["caption_cell"]].value for image in image_specs]
            for index, (image, pdf, target) in enumerate(zip(image_specs, pdfs, destinations)):
                caption = captions[index]
                if not isinstance(caption, str) or not caption.strip():
                    raise ValueError("重算后的图片导语为空或不是文本")
                png = root / f"table-{index}.png"
                pdf_to_png(pdf, png, int(image.get("dpi", recipe.get("dpi", 240))))
                caption = image.get("caption_format", "{caption}").format(caption=caption, timestamp=display_stamp)
                items.append({"name": image["name"], "caption": caption, "image_path": str(target)})
                files.append((png, target))
            if clean:
                clean_tmp = root / "values.xlsx"
                save_values_only(calculated, cache, clean, clean_tmp)
                files.append((clean_tmp, clean_path))
            if csv_spec:
                csv_tmp = root / "variables.csv"
                csv_rows = save_imtask_csv(cache, recipe_path.parent, csv_spec, csv_tmp)
                files.append((csv_tmp, csv_path))
        manifest = root / "manifest.json"
        manifest.write_text(json.dumps({"images": items}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        publish([*files, (manifest, manifest_path)])
    return {"ok": True, "engine": selected, "rows": rows, "columns": columns, "rolled_over": rolled,
            "seconds": round(monotonic() - start, 2), "images": len(items), "formula_errors": errors,
            "csv_rows": csv_rows, "workbook": str(output), "manifest": str(manifest_path)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for option in ("recipe", "raw", "template"):
        parser.add_argument("--" + option, type=Path, required=True)
    parser.add_argument("--output", type=Path, help="保存工作簿，省略时替换 --template")
    parser.add_argument("--output-dir", type=Path, help="出口目录，省略时使用保存目录")
    parser.add_argument("--engine", choices=("auto", "excel", "libreoffice"), help="覆盖配方的重算引擎")
    args = parser.parse_args()
    output = (args.output or args.template).resolve()
    try:
        result = refresh(args.recipe.resolve(), args.raw.resolve(), args.template.resolve(), output,
                         (args.output_dir or output.parent).resolve(), args.engine)
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
