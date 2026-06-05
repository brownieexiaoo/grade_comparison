from __future__ import annotations

import os
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parents[1]
SOURCE_DIR = Path(os.getenv("SOURCE_DIR", str(BASE_DIR / "inputs")))
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", str(BASE_DIR / "outputs")))
OUTPUT_EXCEL_NAME = "高一年级数学周考试得分变化分析.xlsx"
WEEKLY_KEYWORDS = ("周测", "周考")
EXPECTED_METRICS = ["得分", "班级排名", "年级排名"]
COLORS = {
    "navy": "183B4E",
    "green": "1F6F5B",
    "green_dark": "144F42",
    "teal": "2D7F82",
    "teal_light": "DCEEEF",
    "blue": "426B8A",
    "blue_light": "E2EBF2",
    "gold": "C58A1A",
    "gold_light": "FFF2CC",
    "paper": "FFFDF7",
    "stripe": "F7FAF8",
    "line": "D5DED8",
    "muted": "68766D",
    "white": "FFFFFF",
}


def to_number(value):
    if value is None or value == "":
        return None
    try:
        return float(str(value).strip())
    except ValueError:
        return None


def round_number(value, digits=2):
    if value is None:
        return None
    return round(float(value), digits)


def average(values):
    valid = [value for value in values if value is not None]
    if not valid:
        return None
    return sum(valid) / len(valid)


def is_weekly_exam(exam_name: str) -> bool:
    return any(keyword in exam_name for keyword in WEEKLY_KEYWORDS)


def extract_class_name(filename: str) -> str:
    match = re.search(r"高一（\d+）班", filename)
    return match.group(0) if match else Path(filename).stem[:24]


def unique_sheet_name(base_name: str, used_names: set[str]) -> str:
    clean_name = re.sub(r"[:\\/?*\[\]]", "_", base_name).strip() or "班级"
    clean_name = clean_name[:31]
    candidate = clean_name
    index = 2
    while candidate in used_names:
        suffix = f"-{index}"
        candidate = f"{clean_name[:31 - len(suffix)]}{suffix}"
        index += 1
    used_names.add(candidate)
    return candidate


def parse_workbook(path: Path) -> dict:
    workbook = load_workbook(path, data_only=False)
    worksheet = workbook[workbook.sheetnames[0]]
    if worksheet.max_row < 4 or worksheet.max_column < 5:
        raise ValueError(f"{path.name} 的表格结构不完整。")

    all_exams = []
    weekly_exams = []
    for start_col in range(3, worksheet.max_column + 1, 3):
        exam_name = worksheet.cell(2, start_col).value
        if not exam_name:
            continue
        exam_name = str(exam_name).strip()
        metrics = [worksheet.cell(3, start_col + offset).value for offset in range(3)]
        if metrics != EXPECTED_METRICS:
            raise ValueError(
                f"{path.name} 的表头不符合模板：第 3 行每场考试应固定为 得分 / 班级排名 / 年级排名。"
            )
        exam = {"name": exam_name, "source_col": start_col}
        all_exams.append(exam)
        if is_weekly_exam(exam_name):
            weekly_exams.append(exam)

    if not all_exams:
        raise ValueError(f"{path.name} 未读取到考试列。")
    if not weekly_exams:
        raise ValueError(f"{path.name} 没有包含“周测”或“周考”的周考试。")

    students = []
    for row_idx in range(4, worksheet.max_row + 1):
        student_name = worksheet.cell(row_idx, 2).value
        if student_name in (None, ""):
            continue
        scores = [to_number(worksheet.cell(row_idx, exam["source_col"]).value) for exam in weekly_exams]
        valid_scores = [score for score in scores if score is not None]
        progress = valid_scores[-1] - valid_scores[0] if len(valid_scores) >= 2 else None
        students.append(
            {
                "source_row": row_idx,
                "name": str(student_name).strip(),
                "scores": scores,
                "progress": progress,
            }
        )

    if not students:
        raise ValueError(f"{path.name} 未读取到学生数据。")

    exam_averages = {}
    for exam_index, exam in enumerate(weekly_exams):
        exam_averages[exam["name"]] = average([student["scores"][exam_index] for student in students])

    progress_values = [student["progress"] for student in students if student["progress"] is not None]
    return {
        "path": path,
        "filename": path.name,
        "class_name": extract_class_name(path.name),
        "workbook": workbook,
        "worksheet": worksheet,
        "weekly_exams": weekly_exams,
        "students": students,
        "progress_values": progress_values,
        "exam_averages": exam_averages,
        "summary": {
            "班级": extract_class_name(path.name),
            "学生人数": len(students),
            "完整对比人数": len(progress_values),
            "平均分变化": average(progress_values),
            "参与考试次数": len(weekly_exams),
            "分数提升人数": sum(1 for value in progress_values if value > 0),
        },
    }


def collect_source_files(source_dir: Path = SOURCE_DIR) -> list[Path]:
    return sorted(
        [
            path
            for path in source_dir.glob("*.xlsx")
            if not path.name.startswith("~") and not path.name.startswith(".~")
        ]
    )


def build_exam_union(class_data: list[dict]) -> list[str]:
    most_complete = max(class_data, key=lambda data: len(data["weekly_exams"]))
    exam_names = [exam["name"] for exam in most_complete["weekly_exams"]]
    for data in class_data:
        for exam in data["weekly_exams"]:
            if exam["name"] not in exam_names:
                exam_names.append(exam["name"])
    return exam_names


def build_overview_rows(class_data: list[dict], exam_names: list[str]) -> list[dict]:
    rows = []
    for data in class_data:
        row = dict(data["summary"])
        for exam_name in exam_names:
            row[f"{exam_name}平均分"] = data["exam_averages"].get(exam_name)
        rows.append(row)

    all_progress = []
    all_exam_scores = {exam_name: [] for exam_name in exam_names}
    for data in class_data:
        all_progress.extend(data["progress_values"])
        exam_index = {exam["name"]: index for index, exam in enumerate(data["weekly_exams"])}
        for exam_name in exam_names:
            if exam_name not in exam_index:
                continue
            index = exam_index[exam_name]
            all_exam_scores[exam_name].extend(
                student["scores"][index]
                for student in data["students"]
                if student["scores"][index] is not None
            )

    overall = {
        "班级": "全部班级",
        "学生人数": sum(data["summary"]["学生人数"] for data in class_data),
        "完整对比人数": len(all_progress),
        "平均分变化": average(all_progress),
        "参与考试次数": len(exam_names),
        "分数提升人数": sum(1 for value in all_progress if value > 0),
    }
    for exam_name in exam_names:
        overall[f"{exam_name}平均分"] = average(all_exam_scores[exam_name])
    rows.append(overall)
    return rows


def create_overview_sheet(workbook: Workbook, class_data: list[dict], exam_names: list[str]):
    worksheet = workbook.active
    worksheet.title = "结果总览"
    headers = [
        "班级",
        "学生人数",
        "完整对比人数",
        "平均分变化",
        "参与考试次数",
        "分数提升人数",
        *[f"{exam_name}平均分" for exam_name in exam_names],
    ]
    rows = build_overview_rows(class_data, exam_names)

    last_col = len(headers)
    worksheet.cell(1, 1, "周考试得分变化结果总览")
    worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    worksheet.cell(2, 1, "仅保留名称包含“周测”或“周考”的考试；得分进步 = 最后一个有效周考试得分 - 首个有效周考试得分")
    worksheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)

    for col_idx, header in enumerate(headers, start=1):
        worksheet.cell(3, col_idx, header)
    for row_idx, row in enumerate(rows, start=4):
        for col_idx, header in enumerate(headers, start=1):
            value = row.get(header)
            worksheet.cell(row_idx, col_idx, value if header == "班级" else round_number(value))

    title_fill = PatternFill("solid", fgColor=COLORS["navy"])
    title_font = Font(name="Microsoft YaHei", color=COLORS["white"], bold=True, size=16)
    subtitle_fill = PatternFill("solid", fgColor="E9F1ED")
    subtitle_font = Font(name="Microsoft YaHei", color=COLORS["green_dark"], italic=True, size=10)
    summary_header_fill = PatternFill("solid", fgColor=COLORS["green_dark"])
    exam_header_fill = PatternFill("solid", fgColor=COLORS["teal"])
    header_font = Font(name="Microsoft YaHei", color=COLORS["white"], bold=True, size=10)
    body_font = Font(name="Microsoft YaHei", color="243229", size=10)
    overall_fill = PatternFill("solid", fgColor="DDEBE4")
    stripe_fill = PatternFill("solid", fgColor=COLORS["stripe"])
    thin = Side(style="thin", color=COLORS["line"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    worksheet["A1"].fill = title_fill
    worksheet["A1"].font = title_font
    worksheet["A1"].alignment = Alignment(horizontal="left", vertical="center")
    worksheet["A2"].fill = subtitle_fill
    worksheet["A2"].font = subtitle_font
    worksheet["A2"].alignment = Alignment(horizontal="left", vertical="center")

    for row in worksheet.iter_rows(min_row=3, max_row=worksheet.max_row):
        for cell in row:
            cell.border = border
            cell.alignment = center
            cell.font = body_font
    for col_idx, cell in enumerate(worksheet[3], start=1):
        cell.fill = summary_header_fill if col_idx <= 6 else exam_header_fill
        cell.font = header_font

    for row_idx in range(4, worksheet.max_row):
        if row_idx % 2 == 0:
            for cell in worksheet[row_idx]:
                cell.fill = stripe_fill
    for cell in worksheet[worksheet.max_row]:
        cell.fill = overall_fill
        cell.font = Font(name="Microsoft YaHei", color=COLORS["green_dark"], bold=True, size=10)

    for row_idx in range(4, worksheet.max_row + 1):
        worksheet.cell(row_idx, 1).font = Font(name="Microsoft YaHei", color=COLORS["green_dark"], bold=True, size=10)
        for col_idx in range(2, last_col + 1):
            worksheet.cell(row_idx, col_idx).number_format = "0.00"
        for col_idx in [2, 3, 5, 6]:
            worksheet.cell(row_idx, col_idx).number_format = "0"

    worksheet.row_dimensions[1].height = 30
    worksheet.row_dimensions[2].height = 24
    worksheet.row_dimensions[3].height = 42
    worksheet.freeze_panes = "A4"
    worksheet.auto_filter.ref = f"A3:{get_column_letter(last_col)}{worksheet.max_row}"
    worksheet.sheet_view.showGridLines = False
    worksheet.sheet_properties.tabColor = COLORS["green"]
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.print_title_rows = "1:3"

    for col_idx, header in enumerate(headers, start=1):
        width = 14 if col_idx <= 6 else max(16, min(len(header) + 4, 24))
        worksheet.column_dimensions[get_column_letter(col_idx)].width = width

    apply_change_formatting(worksheet, 4, 4, worksheet.max_row)


def create_class_sheet(workbook: Workbook, data: dict, used_names: set[str]):
    source = data["worksheet"]
    sheet_name = unique_sheet_name(data["class_name"], used_names)
    worksheet = workbook.create_sheet(sheet_name)
    weekly_exams = data["weekly_exams"]
    last_col = 3 + len(weekly_exams) * 3

    worksheet.cell(1, 1, data["filename"])
    worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)

    fixed_headers = ["序号", "学生姓名", "得分进步"]
    for col_idx, header in enumerate(fixed_headers, start=1):
        worksheet.cell(2, col_idx, header)
        worksheet.merge_cells(start_row=2, start_column=col_idx, end_row=3, end_column=col_idx)

    for exam_index, exam in enumerate(weekly_exams):
        dest_start = 4 + exam_index * 3
        worksheet.cell(2, dest_start, exam["name"])
        worksheet.merge_cells(start_row=2, start_column=dest_start, end_row=2, end_column=dest_start + 2)
        for offset, metric in enumerate(EXPECTED_METRICS):
            worksheet.cell(3, dest_start + offset, metric)

    for output_row, student in enumerate(data["students"], start=4):
        source_row = student["source_row"]
        for dest_col, source_col in [(1, 1), (2, 2)]:
            dest_cell = worksheet.cell(output_row, dest_col, source.cell(source_row, source_col).value)

        progress_cell = worksheet.cell(output_row, 3, round_number(student["progress"]))

        for exam_index, exam in enumerate(weekly_exams):
            dest_start = 4 + exam_index * 3
            for offset in range(3):
                source_cell = source.cell(source_row, exam["source_col"] + offset)
                worksheet.cell(output_row, dest_start + offset, source_cell.value)

        source_height = source.row_dimensions[source_row].height
        if source_height is not None:
            worksheet.row_dimensions[output_row].height = source_height

    for row_idx in [1, 2, 3]:
        source_height = source.row_dimensions[row_idx].height
        if source_height is not None:
            worksheet.row_dimensions[row_idx].height = source_height

    for dest_col, source_col in [(1, 1), (2, 2)]:
        source_width = source.column_dimensions[get_column_letter(source_col)].width
        if source_width is not None:
            worksheet.column_dimensions[get_column_letter(dest_col)].width = source_width
    worksheet.column_dimensions["A"].width = 8
    worksheet.column_dimensions["B"].width = 14
    worksheet.column_dimensions["C"].width = 12
    for exam_index, exam in enumerate(weekly_exams):
        dest_start = 4 + exam_index * 3
        worksheet.column_dimensions[get_column_letter(dest_start)].width = 11
        worksheet.column_dimensions[get_column_letter(dest_start + 1)].width = 10
        worksheet.column_dimensions[get_column_letter(dest_start + 2)].width = 11

    style_class_sheet(worksheet, weekly_exams, last_col)
    worksheet.freeze_panes = "D4"
    worksheet.sheet_view.showGridLines = False
    worksheet.sheet_properties.tabColor = COLORS["teal"]
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.print_title_rows = "1:3"
    apply_change_formatting(worksheet, 3, 4, worksheet.max_row)


def style_class_sheet(worksheet, weekly_exams: list[dict], last_col: int):
    thin = Side(style="thin", color=COLORS["line"])
    medium = Side(style="medium", color="9FB3A7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    title_fill = PatternFill("solid", fgColor=COLORS["navy"])
    title_font = Font(name="Microsoft YaHei", color=COLORS["white"], bold=True, size=14)
    fixed_fill = PatternFill("solid", fgColor=COLORS["green_dark"])
    progress_fill = PatternFill("solid", fgColor=COLORS["gold"])
    header_font = Font(name="Microsoft YaHei", color=COLORS["white"], bold=True, size=10)
    body_font = Font(name="Microsoft YaHei", color="243229", size=10)
    muted_font = Font(name="Microsoft YaHei", color=COLORS["muted"], size=9)
    stripe_fill = PatternFill("solid", fgColor=COLORS["stripe"])
    progress_body_fill = PatternFill("solid", fgColor="FFF9E8")
    score_fill = PatternFill("solid", fgColor="F0F7F4")
    rank_fill = PatternFill("solid", fgColor="F7F8F7")
    group_fills = [
        (PatternFill("solid", fgColor=COLORS["teal"]), PatternFill("solid", fgColor=COLORS["teal_light"])),
        (PatternFill("solid", fgColor=COLORS["blue"]), PatternFill("solid", fgColor=COLORS["blue_light"])),
    ]

    worksheet["A1"].fill = title_fill
    worksheet["A1"].font = title_font
    worksheet["A1"].alignment = Alignment(horizontal="left", vertical="center")
    worksheet.row_dimensions[1].height = 30
    worksheet.row_dimensions[2].height = 30
    worksheet.row_dimensions[3].height = 24

    for col_idx in range(1, 4):
        cell = worksheet.cell(2, col_idx)
        cell.fill = progress_fill if col_idx == 3 else fixed_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    for exam_index, _ in enumerate(weekly_exams):
        dest_start = 4 + exam_index * 3
        group_fill, subheader_fill = group_fills[exam_index % len(group_fills)]
        group_cell = worksheet.cell(2, dest_start)
        group_cell.fill = group_fill
        group_cell.font = header_font
        group_cell.alignment = center
        group_cell.border = border
        for offset in range(3):
            cell = worksheet.cell(3, dest_start + offset)
            cell.fill = subheader_fill
            cell.font = Font(
                name="Microsoft YaHei",
                color=COLORS["green_dark"] if exam_index % 2 == 0 else COLORS["navy"],
                bold=True,
                size=9,
            )
            cell.alignment = center
            cell.border = border

    for row_idx in range(4, worksheet.max_row + 1):
        if worksheet.row_dimensions[row_idx].height is None:
            worksheet.row_dimensions[row_idx].height = 22
        for col_idx in range(1, last_col + 1):
            cell = worksheet.cell(row_idx, col_idx)
            cell.font = body_font
            cell.alignment = left if col_idx == 2 else center
            cell.border = border
            if row_idx % 2 == 0:
                cell.fill = stripe_fill

        worksheet.cell(row_idx, 3).fill = progress_body_fill
        worksheet.cell(row_idx, 3).font = Font(name="Microsoft YaHei", color=COLORS["gold"], bold=True, size=10)
        worksheet.cell(row_idx, 3).number_format = "0.00"

        for exam_index, _ in enumerate(weekly_exams):
            dest_start = 4 + exam_index * 3
            score_cell = worksheet.cell(row_idx, dest_start)
            score_cell.fill = score_fill
            score_cell.font = Font(name="Microsoft YaHei", color=COLORS["green_dark"], bold=True, size=10)
            for rank_col in [dest_start + 1, dest_start + 2]:
                rank_cell = worksheet.cell(row_idx, rank_col)
                rank_cell.fill = rank_fill
                rank_cell.font = muted_font

    for exam_index, _ in enumerate(weekly_exams):
        group_end = 6 + exam_index * 3
        for row_idx in range(2, worksheet.max_row + 1):
            cell = worksheet.cell(row_idx, group_end)
            current = cell.border
            cell.border = Border(
                left=current.left,
                right=medium,
                top=current.top,
                bottom=current.bottom,
            )


def apply_change_formatting(worksheet, column_index: int, start_row: int, end_row: int):
    if end_row < start_row:
        return
    column_letter = get_column_letter(column_index)
    cell_range = f"{column_letter}{start_row}:{column_letter}{end_row}"
    green_fill = PatternFill("solid", fgColor="E2F0D9")
    red_fill = PatternFill("solid", fgColor="FCE4D6")
    gray_fill = PatternFill("solid", fgColor="E7E6E6")
    green_font = Font(color="006100", bold=True)
    red_font = Font(color="9C0006", bold=True)
    gray_font = Font(color="666666")
    worksheet.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=green_font),
    )
    worksheet.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=red_font),
    )
    worksheet.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=["0"], fill=gray_fill, font=gray_font),
    )


def analyze_files(
    source_files: list[Path],
    excel_output: Path,
    summary_output: Path | None = None,
    skip_invalid: bool = False,
) -> dict[str, int | str]:
    valid_files = [
        Path(path)
        for path in source_files
        if Path(path).suffix.lower() == ".xlsx"
        and not Path(path).name.startswith("~")
        and not Path(path).name.startswith(".~")
    ]
    if not valid_files:
        raise ValueError("未找到可分析的 Excel 文件。")

    class_data = []
    skipped_count = 0
    for path in valid_files:
        try:
            class_data.append(parse_workbook(path))
        except ValueError:
            if not skip_invalid:
                raise
            skipped_count += 1

    if not class_data:
        raise ValueError("未找到符合模板且包含周考试的原始成绩 Excel 文件。")

    exam_names = build_exam_union(class_data)
    output_workbook = Workbook()
    create_overview_sheet(output_workbook, class_data, exam_names)
    used_names = {"结果总览"}
    for data in class_data:
        create_class_sheet(output_workbook, data, used_names)

    excel_output.parent.mkdir(parents=True, exist_ok=True)
    output_workbook.save(excel_output)

    return {
        "file_count": len(class_data),
        "student_count": sum(data["summary"]["学生人数"] for data in class_data),
        "weekly_exam_count": len(exam_names),
        "output_name": excel_output.name,
        "skipped_count": skipped_count,
    }


def main():
    source_files = collect_source_files()
    if not source_files:
        raise SystemExit("未找到可分析的 Excel 文件。")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    excel_output = OUTPUT_DIR / OUTPUT_EXCEL_NAME
    stats = analyze_files(source_files, excel_output, skip_invalid=True)
    print(f"Excel 输出: {excel_output}")
    print(f"班级文件数: {stats['file_count']}")
    print(f"学生数: {stats['student_count']}")
    print(f"保留周考试数: {stats['weekly_exam_count']}")
    if stats["skipped_count"]:
        print(f"已跳过非模板或无周考试文件数: {stats['skipped_count']}")


if __name__ == "__main__":
    main()
