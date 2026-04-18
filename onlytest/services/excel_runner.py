from __future__ import annotations

from datetime import datetime
import difflib
import os
import re
from typing import Callable, Iterable
import uuid
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from onlytest.services.chat_client import call_chat_run


def _read_csv_df(path: str) -> pd.DataFrame:
    for enc in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            return pd.read_csv(path, dtype=str, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("Không đọc được file CSV: encoding không được hỗ trợ.")


OUTPUT_COLUMNS = [
    "STT",
    "Loại dữ liệu",
    "Câu hỏi",
	"Người thực hiện",
    "Câu trả lời chuẩn",
    "Kết quả đầu ra thực tế (API)",
	"Độ chính xác",
	"Kết quả thực tế",
    "Thời gian xử lý",
    "Ghi chú câu trả lời thực tế",
]

ACCURACY_OPTIONS = [
    "100%",
    "70%",
    "50%",
    "30%",
    "SAI",
    "Không có câu trả lời",
    "Không có phản hồi",
]

ACTUAL_RESULT_OPTIONS = [
    "Pass",
    "Fail",
]


def _format_processing_time(seconds: float | int | None) -> str:
    if seconds is None:
        return ""
    value = float(seconds)
    return f"{value:.2f}".replace(".", ",") + "s"


def _clean_api_output_text(text: str) -> str:
    if not text:
        return ""

    normalized = str(text).replace("\r\n", "\n").replace("\r", "\n")

    # Chuan hoa markdown bullet de de doc hon trong Excel.
    normalized = re.sub(r"^\s*[\*\-]\s+", "• ", normalized, flags=re.MULTILINE)

    # Chuan hoa noi dung de bot roi mat trong cot ket qua.
    lines = [line.strip() for line in normalized.split("\n")]
    normalized = "\n".join(lines)
    normalized = re.sub(r"\n{3,}", "\n\n", normalized)
    normalized = re.sub(r"[ \t]{2,}", " ", normalized)
    return normalized.strip()


def _markdown_bold_to_rich_text(text: str, font_name: str = "Times New Roman", font_size: int = 12):
    if not isinstance(text, str) or "**" not in text:
        return text

    bold_pattern = re.compile(r"\*\*(.+?)\*\*", flags=re.DOTALL)
    matches = list(bold_pattern.finditer(text))
    if not matches:
        return text

    bold_font = InlineFont(rFont=font_name, sz=font_size, b=True)

    parts: list[str | TextBlock] = []
    start = 0
    for match in matches:
        if match.start() > start:
            parts.append(text[start:match.start()])
        parts.append(TextBlock(bold_font, match.group(1)))
        start = match.end()
    if start < len(text):
        parts.append(text[start:])

    if not any(isinstance(part, TextBlock) for part in parts):
        return text
    return CellRichText(*parts)





def _write_distribution_block(
    sheet,
    start_row: int,
    title: str,
    labels: list[str],
    source_sheet_name: str,
    source_col_letter: str,
    categories: list[str],
    chart_anchor: str,
) -> int:
    header_font = Font(name="Times New Roman", size=12, bold=True, color="FFFFFF")
    body_font = Font(name="Times New Roman", size=12)
    title_font = Font(name="Times New Roman", size=13, bold=True)
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    title_row = start_row
    header_row = start_row + 1
    data_start_row = start_row + 2
    data_end_row = data_start_row + len(categories) - 1

    sheet.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=3)
    title_cell = sheet.cell(row=title_row, column=1, value=title)
    title_cell.font = title_font
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[title_row].height = 25

    sheet.row_dimensions[header_row].height = 25
    for idx, label in enumerate(labels, start=1):
        header_cell = sheet.cell(row=header_row, column=idx, value=label)
        header_cell.font = header_font
        header_cell.fill = header_fill
        header_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        header_cell.border = thin_border

    data_range = f"'{source_sheet_name}'!{source_col_letter}:{source_col_letter}"
    sum_range = f"$B${data_start_row}:$B${data_end_row}"

    for offset, component in enumerate(categories):
        row_idx = data_start_row + offset
        sheet.row_dimensions[row_idx].height = 22
        
        count_formula = f'=COUNTIF({data_range}, A{row_idx})'
        ratio_formula = f'=IF(SUM({sum_range})>0, B{row_idx}/SUM({sum_range}), 0)'

        component_cell = sheet.cell(row=row_idx, column=1, value=component)
        count_cell = sheet.cell(row=row_idx, column=2, value=count_formula)
        ratio_cell = sheet.cell(row=row_idx, column=3, value=ratio_formula)
        
        component_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        count_cell.alignment = Alignment(horizontal="center", vertical="center")
        ratio_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        for cell in (component_cell, count_cell, ratio_cell):
            cell.font = body_font
            cell.border = thin_border
        ratio_cell.number_format = "0.00%"

    pie = PieChart()
    pie.title = title
    pie.style = 10
    pie.height = 8.5
    pie.width = 13
    data = Reference(sheet, min_col=2, min_row=header_row, max_row=data_end_row)
    cats = Reference(sheet, min_col=1, min_row=data_start_row, max_row=data_end_row)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = True
    sheet.add_chart(pie, chart_anchor)

    return data_end_row + 3


def _add_statistics_sheet(workbook, source_sheet) -> None:
    stats_sheet_name = "Thống kê"
    if stats_sheet_name in workbook.sheetnames:
        del workbook[stats_sheet_name]
    stats_sheet = workbook.create_sheet(stats_sheet_name)

    accuracy_col_idx = OUTPUT_COLUMNS.index("Độ chính xác") + 1
    actual_result_col_idx = OUTPUT_COLUMNS.index("Kết quả thực tế") + 1

    accuracy_col_letter = get_column_letter(accuracy_col_idx)
    actual_result_col_letter = get_column_letter(actual_result_col_idx)

    next_row = _write_distribution_block(
        sheet=stats_sheet,
        start_row=1,
        title="Tỉ trọng thành phần trong cột Độ chính xác",
        labels=["Thành phần", "Số lượng", "Tỉ trọng"],
        source_sheet_name=source_sheet.title,
        source_col_letter=accuracy_col_letter,
        categories=ACCURACY_OPTIONS,
        chart_anchor="E2",
    )
    _write_distribution_block(
        sheet=stats_sheet,
        start_row=next_row,
        title="Tỉ trọng thành phần trong cột Kết quả thực tế",
        labels=["Thành phần", "Số lượng", "Tỉ trọng"],
        source_sheet_name=source_sheet.title,
        source_col_letter=actual_result_col_letter,
        categories=ACTUAL_RESULT_OPTIONS,
        chart_anchor=f"E{next_row + 1}",
    )

    stats_sheet.column_dimensions["A"].width = 35
    stats_sheet.column_dimensions["B"].width = 12
    stats_sheet.column_dimensions["C"].width = 12
    stats_sheet.column_dimensions["D"].width = 4
    stats_sheet.column_dimensions["E"].width = 14
    stats_sheet.column_dimensions["F"].width = 14
    stats_sheet.column_dimensions["G"].width = 14
    stats_sheet.column_dimensions["H"].width = 14
    stats_sheet.freeze_panes = "A2"
    stats_sheet.sheet_view.showGridLines = False


def _style_excel(file_path: str) -> None:
    workbook = load_workbook(file_path)
    sheet = workbook.active

    header_font = Font(name="Times New Roman", size=12, bold=True, color="FFFFFF")
    body_font = Font(name="Times New Roman", size=12)
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column):
        for cell in row:
            cell.border = thin_border
            if cell.row == 1:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = body_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    sheet.row_dimensions[1].height = 26
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for col_idx in range(1, sheet.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, sheet.max_row + 1):
            value = sheet.cell(row=row_idx, column=col_idx).value
            if value is None:
                continue
            value_len = len(str(value))
            if value_len > max_len:
                max_len = value_len
        sheet.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 80)

    accuracy_col_idx = OUTPUT_COLUMNS.index("Độ chính xác") + 1
    accuracy_col_letter = get_column_letter(accuracy_col_idx)
    formula_values = ",".join(ACCURACY_OPTIONS)
    accuracy_dropdown = DataValidation(
        type="list",
        formula1=f'"{formula_values}"',
        allow_blank=True,
    )
    accuracy_dropdown.errorTitle = "Giá trị không hợp lệ"
    accuracy_dropdown.error = "Vui lòng chọn giá trị trong danh sách."
    accuracy_dropdown.promptTitle = "Độ chính xác"
    accuracy_dropdown.prompt = "Chọn một mức độ chính xác."
    sheet.add_data_validation(accuracy_dropdown)
    accuracy_dropdown.add(f"{accuracy_col_letter}2:{accuracy_col_letter}1048576")

    from openpyxl.formatting.rule import CellIsRule

    # Chuyển sang tô màu chữ (Font color) vì Excel không hỗ trợ nền pill bao quanh chữ
    accuracy_colors = {
        "100%": "009900",       # Xanh lá đậm
        "70%": "70AD47",        # Xanh lá nhạt
        "50%": "FFC000",        # Vàng cam
        "30%": "ED7D31",        # Cam
        "SAI": "FF0000",        # Đỏ
        "Không có câu trả lời": "7F7F7F", # Xám
        "Không có phản hồi": "595959",    # Xám đậm
    }
    for val, text_color in accuracy_colors.items():
        font = Font(color=text_color, bold=True)
        rule = CellIsRule(operator="equal", formula=[f'"{val}"'], font=font)
        sheet.conditional_formatting.add(f"{accuracy_col_letter}2:{accuracy_col_letter}1048576", rule)

    actual_result_col_idx = OUTPUT_COLUMNS.index("Kết quả thực tế") + 1
    actual_result_col_letter = get_column_letter(actual_result_col_idx)
    result_formula_values = ",".join(ACTUAL_RESULT_OPTIONS)
    result_dropdown = DataValidation(
        type="list",
        formula1=f'"{result_formula_values}"',
        allow_blank=True,
    )
    result_dropdown.errorTitle = "Giá trị không hợp lệ"
    result_dropdown.error = "Vui lòng chọn Pass hoặc Fail."
    result_dropdown.promptTitle = "Kết quả thực tế"
    result_dropdown.prompt = "Chọn Pass hoặc Fail."
    sheet.add_data_validation(result_dropdown)
    result_dropdown.add(f"{actual_result_col_letter}2:{actual_result_col_letter}1048576")

    actual_result_colors = {
        "Pass": "009900", # Xanh lá đậm
        "Fail": "FF0000", # Đỏ
    }
    for val, text_color in actual_result_colors.items():
        font = Font(color=text_color, bold=True)
        rule = CellIsRule(operator="equal", formula=[f'"{val}"'], font=font)
        sheet.conditional_formatting.add(f"{actual_result_col_letter}2:{actual_result_col_letter}1048576", rule)

    actual_output_col_idx = OUTPUT_COLUMNS.index("Kết quả đầu ra thực tế (API)") + 1
    for row_idx in range(2, sheet.max_row + 1):
        cell = sheet.cell(row=row_idx, column=actual_output_col_idx)
        cleaned_text = _clean_api_output_text(cell.value)
        cell.value = _markdown_bold_to_rich_text(cleaned_text)

    _add_statistics_sheet(workbook, sheet)
    workbook.save(file_path)


def _normalize_questions(questions: Iterable[str] | str) -> list[str]:
    """
    Ho tro nhap:
    - list[str]
    - 1 string co nhieu dong (moi dong la 1 cau hoi)
    """
    if isinstance(questions, str):
        items = [questions]
    else:
        items = list(questions)

    normalized: list[str] = []
    for item in items:
        if item is None:
            continue
        text = str(item).strip()
        if not text:
            continue

        # Neu 1 phan tu co nhieu dong, tach thanh nhieu cau hoi.
        parts = [part.strip() for part in text.splitlines() if part.strip()]
        if len(parts) > 1:
            normalized.extend(parts)
        else:
            normalized.append(text)

    return normalized


def load_questions_and_expected_from_file(
    input_path: str,
    question_column: str = "question",
    expected_answer_column: str = "expected_answer",
    sheet_name: str | int = 0,
) -> tuple[list[str], list[str]]:
    ext = Path(input_path).suffix.lower()
    if ext == ".csv":
        source_df = _read_csv_df(input_path)
    else:
        source_df = pd.read_excel(input_path, sheet_name=sheet_name)
    if question_column not in source_df.columns:
        available_columns = [str(col) for col in source_df.columns]
        available_lower_map = {col.lower(): col for col in available_columns}
        matched_lower = difflib.get_close_matches(
            question_column.lower(),
            list(available_lower_map.keys()),
            n=3,
            cutoff=0.6,
        )
        matched_cols = [available_lower_map[key] for key in matched_lower]
        suggestion_text = (
            f"\nGợi ý cột gần đúng: {', '.join(matched_cols)}"
            if matched_cols
            else ""
        )
        columns_text = "\n".join(f"  - {col}" for col in available_columns) or "  (không có cột nào)"
        raise ValueError(
            f"Không tìm thấy cột câu hỏi: '{question_column}'.\n"
            f"Các cột hiện có trong file Excel:\n{columns_text}"
            f"{suggestion_text}\n"
            "Bạn có thể sửa tên cột trong file hoặc truyền lại tham số  cho đúng."
        )

    has_expected_column = expected_answer_column in source_df.columns

    questions: list[str] = []
    expected_answers: list[str] = []
    for _, row in source_df.iterrows():
        raw_question = row[question_column]
        if pd.isna(raw_question):
            continue
        question = str(raw_question).strip()
        if not question:
            continue

        raw_expected = row[expected_answer_column] if has_expected_column else ""
        expected_answer = "" if pd.isna(raw_expected) else str(raw_expected).strip()

        questions.append(question)
        expected_answers.append(expected_answer)

    if not questions:
        raise ValueError("Không đọc được câu hỏi hợp lệ nào từ file.")

    return questions, expected_answers


def load_questions_and_expected_from_excel(
    input_excel_path: str,
    question_column: str = "question",
    expected_answer_column: str = "expected_answer",
    sheet_name: str | int = 0,
) -> tuple[list[str], list[str]]:
    return load_questions_and_expected_from_file(
        input_path=input_excel_path,
        question_column=question_column,
        expected_answer_column=expected_answer_column,
        sheet_name=sheet_name,
    )


def _build_final_dataframe(existing_df: pd.DataFrame | None, new_rows: list[dict]) -> pd.DataFrame:
    new_df = pd.DataFrame(new_rows, columns=OUTPUT_COLUMNS)
    if existing_df is not None:
        final_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        final_df = new_df

    final_df["Kết quả đầu ra thực tế (API)"] = (
        final_df["Kết quả đầu ra thực tế (API)"]
        .fillna("")
        .map(_clean_api_output_text)
    )
    final_df["STT"] = range(1, len(final_df) + 1)
    return final_df


def _merge_user_review_from_current_output(
    final_df: pd.DataFrame,
    output_excel_path: str,
) -> pd.DataFrame:
    if not os.path.exists(output_excel_path):
        return final_df
    try:
        current_df = pd.read_excel(output_excel_path)
    except Exception:
        return final_df

    current_df = current_df.reindex(columns=OUTPUT_COLUMNS, fill_value="")
    if "STT" not in current_df.columns:
        return final_df

    review_columns = ["Độ chính xác", "Kết quả thực tế", "Ghi chú câu trả lời thực tế"]
    final_indexed = final_df.set_index("STT", drop=False)
    current_indexed = current_df.set_index("STT", drop=False)

    for stt, cur_row in current_indexed.iterrows():
        if stt not in final_indexed.index:
            continue
        for col in review_columns:
            value = cur_row.get(col, "")
            if pd.isna(value):
                continue
            text = str(value).strip()
            if text:
                final_indexed.at[stt, col] = text

    return final_indexed.reset_index(drop=True).reindex(columns=OUTPUT_COLUMNS, fill_value="")


def run_questions_to_excel(
    questions: list[str] | str,
    output_excel_path: str = "chat_test_result.xlsx",
    expected_wiki_links: list[str] | None = None,
    data_type: str = "HDSD",
    category: str = "",
    tester: str = "",
    test_date: str | None = None,
    accuracy_default: str = "",
    append: bool = True,
    resume_from_partial: bool = False,
    batch_size: int = 20,
    save_progress_each_batch: bool = True,
    save_progress_each_question: bool = False,
    progress_callback: Callable[[int, int], None] | None = None,
    base_url: str | None = None,
    agent_id: str | None = None,
    row_callback: Callable[[dict], None] | None = None,
):
    """
    Chay test voi list cau hoi va xuat file Excel.
    - questions: list cau hoi can goi API
    - expected_wiki_links: list link wiki chuan (co the bo qua)
    """
    questions = _normalize_questions(questions)
    if not questions:
        raise ValueError("Khong co cau hoi hop le de test.")

    if expected_wiki_links is None:
        expected_wiki_links = [""] * len(questions)
    elif len(expected_wiki_links) != len(questions):
        expected_wiki_links = (expected_wiki_links + [""] * len(questions))[: len(questions)]

    if not test_date:
        test_date = datetime.now().strftime("%d/%m/%Y")

    existing_df = None
    start_stt = 1
    processed_count = 0
    should_load_existing = os.path.exists(output_excel_path) and (append or resume_from_partial)
    if should_load_existing:
        existing_df = pd.read_excel(output_excel_path)
        existing_df = existing_df.reindex(columns=OUTPUT_COLUMNS, fill_value="")
        processed_count = min(len(existing_df), len(questions))
        start_stt = len(existing_df) + 1

    if resume_from_partial and processed_count > 0:
        questions = questions[processed_count:]
        expected_wiki_links = expected_wiki_links[processed_count:]
        if not questions:
            final_df = existing_df if existing_df is not None else pd.DataFrame(columns=OUTPUT_COLUMNS)
            final_df = final_df.reindex(columns=OUTPUT_COLUMNS, fill_value="")
            final_df["STT"] = range(1, len(final_df) + 1)
            final_df.to_excel(output_excel_path, index=False)
            _style_excel(output_excel_path)
            if progress_callback is not None:
                progress_callback(processed_count, processed_count)
            return final_df

    if batch_size <= 0:
        raise ValueError("batch_size phai > 0")

    rows: list[dict] = []
    total = len(questions)
    overall_total = processed_count + total

    for batch_start in range(0, total, batch_size):
        batch_end = min(batch_start + batch_size, total)
        for offset in range(batch_start, batch_end):
            question = questions[offset]
            expected_answer = expected_wiki_links[offset]
            index = start_stt + len(rows)
            session_id = f"test_session_{uuid.uuid4().hex[:10]}"

            try:
                call_kwargs: dict = dict(input_text=question, session_id=session_id)
                if base_url:
                    call_kwargs["base_url"] = base_url
                if agent_id:
                    call_kwargs["agent_id"] = agent_id
                result = call_chat_run(**call_kwargs)
                answer = result.get("answer", "")
                is_unanswered = bool(result.get("is_unanswered", False))
                status = "Fail" if is_unanswered else "Pass"
                processing_time = _format_processing_time(result.get("respond_time"))
                actual_output = _clean_api_output_text(answer)
                note = ""
            except Exception as exc:
                status = "Fail"
                processing_time = ""
                actual_output = f"API error: {exc}"
                note = "Lỗi khi gọi API"

            row_dict = {
                "STT": index,
                "Loại dữ liệu": data_type,
                "Câu hỏi": question,
                "Câu trả lời chuẩn": expected_answer,
                "Người thực hiện": tester,
                "Độ chính xác": accuracy_default,
                "Kết quả thực tế": status,
                "Kết quả đầu ra thực tế (API)": actual_output,
                "Thời gian xử lý": processing_time,
                "Ghi chú câu trả lời thực tế": note,
            }
            rows.append(row_dict)
            if row_callback is not None:
                try:
                    row_callback(row_dict)
                except Exception:
                    pass
            if progress_callback is not None:
                progress_callback(processed_count + len(rows), overall_total)
            if save_progress_each_question:
                progress_df = _build_final_dataframe(existing_df, rows)
                progress_df = _merge_user_review_from_current_output(progress_df, output_excel_path)
                progress_df.to_excel(output_excel_path, index=False)

        if save_progress_each_batch:
            progress_df = _build_final_dataframe(existing_df, rows)
            progress_df = _merge_user_review_from_current_output(progress_df, output_excel_path)
            progress_df.to_excel(output_excel_path, index=False)

    final_df = _build_final_dataframe(existing_df, rows)
    final_df = _merge_user_review_from_current_output(final_df, output_excel_path)
    final_df.to_excel(output_excel_path, index=False)
    _style_excel(output_excel_path)
    return final_df


def call_chat_list(
    list_question: list[str] | str,
    list_expected_answer: list[str] | None = None,
    output_excel_path: str = "chat_test_result.xlsx",
    data_type: str = "HDSD",
    category: str = "",
    tester: str = "",
    test_date: str | None = None,
    accuracy_default: str = "",
    append: bool = True,
    resume_from_partial: bool = False,
    batch_size: int = 20,
    save_progress_each_batch: bool = True,
    save_progress_each_question: bool = False,
    progress_callback: Callable[[int, int], None] | None = None,
    base_url: str | None = None,
    agent_id: str | None = None,
    row_callback: Callable[[dict], None] | None = None,
):
    return run_questions_to_excel(
        questions=list_question,
        output_excel_path=output_excel_path,
        expected_wiki_links=list_expected_answer,
        data_type=data_type,
        category=category,
        tester=tester,
        test_date=test_date,
        accuracy_default=accuracy_default,
        append=append,
        resume_from_partial=resume_from_partial,
        batch_size=batch_size,
        save_progress_each_batch=save_progress_each_batch,
        save_progress_each_question=save_progress_each_question,
        progress_callback=progress_callback,
        base_url=base_url,
        agent_id=agent_id,
        row_callback=row_callback,
    )


def run_questions_from_file(
    input_path: str,
    question_column: str = "question",
    expected_answer_column: str = "expected_answer",
    input_sheet_name: str | int = 0,
    output_excel_path: str = "chat_test_result.xlsx",
    data_type: str = "HDSD",
    category: str = "",
    tester: str = "",
    test_date: str | None = None,
    accuracy_default: str = "",
    append: bool = True,
    resume_from_partial: bool = False,
    batch_size: int = 20,
    save_progress_each_batch: bool = True,
    save_progress_each_question: bool = False,
    progress_callback: Callable[[int, int], None] | None = None,
    base_url: str | None = None,
    agent_id: str | None = None,
    row_callback: Callable[[dict], None] | None = None,
):
    questions, expected_answers = load_questions_and_expected_from_file(
        input_path=input_path,
        question_column=question_column,
        expected_answer_column=expected_answer_column,
        sheet_name=input_sheet_name,
    )
    return call_chat_list(
        list_question=questions,
        list_expected_answer=expected_answers,
        output_excel_path=output_excel_path,
        data_type=data_type,
        category=category,
        tester=tester,
        test_date=test_date,
        accuracy_default=accuracy_default,
        append=append,
        resume_from_partial=resume_from_partial,
        batch_size=batch_size,
        save_progress_each_batch=save_progress_each_batch,
        save_progress_each_question=save_progress_each_question,
        progress_callback=progress_callback,
        base_url=base_url,
        agent_id=agent_id,
        row_callback=row_callback,
    )


def run_questions_from_excel(
    input_excel_path: str,
    question_column: str = "question",
    expected_answer_column: str = "expected_answer",
    input_sheet_name: str | int = 0,
    output_excel_path: str = "chat_test_result.xlsx",
    data_type: str = "HDSD",
    category: str = "",
    tester: str = "",
    test_date: str | None = None,
    accuracy_default: str = "",
    append: bool = True,
    resume_from_partial: bool = False,
    batch_size: int = 20,
    save_progress_each_batch: bool = True,
    save_progress_each_question: bool = False,
    progress_callback: Callable[[int, int], None] | None = None,
    base_url: str | None = None,
    agent_id: str | None = None,
    row_callback: Callable[[dict], None] | None = None,
):
    return run_questions_from_file(
        input_path=input_excel_path,
        question_column=question_column,
        expected_answer_column=expected_answer_column,
        input_sheet_name=input_sheet_name,
        output_excel_path=output_excel_path,
        data_type=data_type,
        category=category,
        tester=tester,
        test_date=test_date,
        accuracy_default=accuracy_default,
        append=append,
        resume_from_partial=resume_from_partial,
        batch_size=batch_size,
        save_progress_each_batch=save_progress_each_batch,
        save_progress_each_question=save_progress_each_question,
        progress_callback=progress_callback,
        base_url=base_url,
        agent_id=agent_id,
        row_callback=row_callback,
    )


if __name__ == "__main__":
    sample_questions = [
        "Huong dan su dung To khai dang ky",
        "Huong dan su dung Dang ky phat hanh - Mau da dang ky",
    ]
    sample_wiki_links = [
        "https://help.easyinvoice.com.vn/vi/HDSD-Thao-tac-chuc-nang/Hoa-don-dau-ra/To-khai-dang-ky",
        "https://help.easyinvoice.com.vn/vi/HDSD-Thao-tac-chuc-nang/Hoa-don-dau-ra/Dang-ky-phat-hanh-mau-da-dang-ky",
    ]

    result_df = run_questions_from_excel(
        input_excel_path="test1.xlsx",
        output_excel_path="chat_test_result.xlsx",
        data_type="HDSD",
        category="HOÁ ĐƠN ĐẦU RA",
        tester="ÁC QUỶ TESTER",
    )
    print(f"Da tao file: chat_test_result.xlsx ({len(result_df)} dong)")
