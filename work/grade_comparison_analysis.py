from __future__ import annotations

import math
import os
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows


BASE_DIR = Path(__file__).resolve().parents[1]
SOURCE_DIR = Path(os.getenv("SOURCE_DIR", str(BASE_DIR / "inputs")))
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", str(BASE_DIR / "outputs")))
OUTPUT_EXCEL_NAME = "高一年级数学成绩首末场对比分析.xlsx"
OUTPUT_SUMMARY_NAME = "高一年级数学成绩首末场对比摘要.md"
PYTHON_CMD = os.getenv("PYTHON_CMD", "python")
CHANGE_COLUMNS = [
    "分数变化(终-起)",
    "班级排名变化(起-终,正数=进步)",
    "年级排名变化(起-终,正数=进步)",
    "平均分数变化",
    "平均班级排名变化",
    "平均年级排名变化",
]


def to_number(value):
    if value is None or value == "":
        return math.nan
    try:
        return float(str(value).strip())
    except ValueError:
        return math.nan


def fmt_number(value, digits=2):
    if pd.isna(value):
        return None
    return round(float(value), digits)


def conclusion(value):
    if pd.isna(value):
        return "缺失"
    if value > 0:
        return "进步"
    if value < 0:
        return "退步"
    return "持平"


def extract_class_name(filename: str) -> str:
    match = re.search(r"高一（\d+）班", filename)
    return match.group(0) if match else filename


def parse_workbook(path: Path) -> tuple[pd.DataFrame, list[str]]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    rows = list(sheet.values)

    exam_header = rows[1]
    metric_header = rows[2]
    class_name = extract_class_name(path.name)

    exams = []
    col = 2
    while col < len(exam_header):
        exam_name = exam_header[col]
        metrics = metric_header[col : col + 3]
        if exam_name and list(metrics) == ["得分", "班级排名", "年级排名"]:
            exams.append((col, str(exam_name).strip()))
        col += 3

    if not exams:
        raise ValueError(
            f"{path.name} 的表头不符合模板：第 2 行应为考试名称，第 3 行每场考试应固定为 得分 / 班级排名 / 年级排名。"
        )

    records = []
    for row in rows[3:]:
        student_no = row[0] if len(row) > 0 else None
        student_name = row[1] if len(row) > 1 else None
        if student_name in (None, ""):
            continue

        for exam_order, (col, exam_name) in enumerate(exams, start=1):
            score = to_number(row[col]) if col < len(row) else math.nan
            class_rank = to_number(row[col + 1]) if col + 1 < len(row) else math.nan
            grade_rank = to_number(row[col + 2]) if col + 2 < len(row) else math.nan
            if pd.isna(score) and pd.isna(class_rank) and pd.isna(grade_rank):
                continue

            records.append(
                {
                    "班级": class_name,
                    "学生序号": int(student_no) if student_no not in (None, "") else None,
                    "学生姓名": str(student_name).strip(),
                    "考试顺序": exam_order,
                    "考试名称": exam_name,
                    "得分": score,
                    "班级排名": class_rank,
                    "年级排名": grade_rank,
                }
            )

    if not records:
        raise ValueError(f"{path.name} 未读取到有效学生成绩记录。")

    return pd.DataFrame(records), [exam_name for _, exam_name in exams]


def build_attempts(long_df: pd.DataFrame) -> pd.DataFrame:
    valid = long_df[long_df["得分"].notna()].copy()
    return (
        valid.groupby(["班级", "学生姓名"], as_index=False)
        .agg(参与考试次数=("考试名称", "count"))
        .sort_values(["班级", "学生姓名"])
        .reset_index(drop=True)
    )


def build_first_last_effective(long_df: pd.DataFrame, attempts_df: pd.DataFrame) -> pd.DataFrame:
    valid = long_df[long_df["得分"].notna()].copy()
    valid = valid.sort_values(["班级", "学生姓名", "考试顺序"])

    first_df = valid.groupby(["班级", "学生姓名"], as_index=False).first()
    last_df = valid.groupby(["班级", "学生姓名"], as_index=False).last()

    return build_comparison_table(
        first_df=first_df,
        last_df=last_df,
        attempts_df=attempts_df,
        method_name="首个有效考试 vs 最后一个有效考试",
    )


def build_strict_first_last(
    long_df: pd.DataFrame,
    attempts_df: pd.DataFrame,
    canonical_exam_sequence: list[str],
) -> pd.DataFrame:
    first_exam = canonical_exam_sequence[0]
    last_exam = canonical_exam_sequence[-1]

    students = (
        long_df[["班级", "学生序号", "学生姓名"]]
        .drop_duplicates()
        .sort_values(["班级", "学生序号", "学生姓名"])
        .reset_index(drop=True)
    )

    first_df = long_df[long_df["考试名称"] == first_exam].copy()
    last_df = long_df[long_df["考试名称"] == last_exam].copy()

    first_df = students.merge(first_df, on=["班级", "学生序号", "学生姓名"], how="left")
    last_df = students.merge(last_df, on=["班级", "学生序号", "学生姓名"], how="left")

    return build_comparison_table(
        first_df=first_df,
        last_df=last_df,
        attempts_df=attempts_df,
        method_name=f"严格口径：{first_exam} vs {last_exam}",
    )


def build_comparison_table(
    first_df: pd.DataFrame,
    last_df: pd.DataFrame,
    attempts_df: pd.DataFrame,
    method_name: str,
) -> pd.DataFrame:
    base_keys = ["班级", "学生姓名"]
    first_cols = {
        "考试名称": "起点考试",
        "得分": "起点得分",
        "班级排名": "起点班级排名",
        "年级排名": "起点年级排名",
    }
    last_cols = {
        "考试名称": "终点考试",
        "得分": "终点得分",
        "班级排名": "终点班级排名",
        "年级排名": "终点年级排名",
    }

    first_use = first_df[base_keys + list(first_cols)].rename(columns=first_cols)
    last_use = last_df[base_keys + list(last_cols)].rename(columns=last_cols)

    merged = first_use.merge(last_use, on=base_keys, how="outer")
    merged = merged.merge(attempts_df, on=base_keys, how="left")

    merged["对比方法"] = method_name
    merged["分数变化(终-起)"] = merged["终点得分"] - merged["起点得分"]
    merged["班级排名变化(起-终,正数=进步)"] = merged["起点班级排名"] - merged["终点班级排名"]
    merged["年级排名变化(起-终,正数=进步)"] = merged["起点年级排名"] - merged["终点年级排名"]
    merged["分数结论"] = merged["分数变化(终-起)"].apply(conclusion)
    merged["班排结论"] = merged["班级排名变化(起-终,正数=进步)"].apply(conclusion)
    merged["年排结论"] = merged["年级排名变化(起-终,正数=进步)"].apply(conclusion)

    preferred_order = [
        "班级",
        "学生姓名",
        "起点考试",
        "起点得分",
        "起点班级排名",
        "起点年级排名",
        "终点考试",
        "终点得分",
        "终点班级排名",
        "终点年级排名",
        "分数变化(终-起)",
        "班级排名变化(起-终,正数=进步)",
        "年级排名变化(起-终,正数=进步)",
        "分数结论",
        "班排结论",
        "年排结论",
        "参与考试次数",
    ]
    merged = (
        merged[preferred_order]
        .sort_values(
            ["班级", "班级排名变化(起-终,正数=进步)", "分数变化(终-起)", "学生姓名"],
            ascending=[True, False, False, True],
        )
        .reset_index(drop=True)
    )

    numeric_cols = [
        col
        for col in merged.columns
        if col not in {"班级", "学生姓名", "起点考试", "终点考试", "分数结论", "班排结论", "年排结论"}
    ]
    for col in numeric_cols:
        merged[col] = merged[col].apply(fmt_number)
    return merged


def build_exam_stats(long_df: pd.DataFrame) -> pd.DataFrame:
    exam_stats = (
        long_df.groupby(["班级", "考试顺序", "考试名称"], as_index=False)
        .agg(
            参考人数=("得分", "count"),
            平均分=("得分", "mean"),
            中位数=("得分", "median"),
            最低分=("得分", "min"),
            最高分=("得分", "max"),
        )
        .sort_values(["班级", "考试顺序"])
        .reset_index(drop=True)
    )

    for col in ["平均分", "中位数", "最低分", "最高分"]:
        exam_stats[col] = exam_stats[col].apply(fmt_number)
    return exam_stats


def build_class_summary(comparison_df: pd.DataFrame) -> pd.DataFrame:
    summary = (
        comparison_df.groupby("班级", as_index=False)
        .agg(
            学生数=("学生姓名", "count"),
            完整对比人数=("分数变化(终-起)", lambda s: int(s.notna().sum())),
            平均分数变化=("分数变化(终-起)", "mean"),
            平均班级排名变化=("班级排名变化(起-终,正数=进步)", "mean"),
            平均年级排名变化=("年级排名变化(起-终,正数=进步)", "mean"),
            平均参与考试次数=("参与考试次数", "mean"),
            分数提升人数=("分数变化(终-起)", lambda s: int((s > 0).sum())),
            班排进步人数=("班级排名变化(起-终,正数=进步)", lambda s: int((s > 0).sum())),
            年排进步人数=("年级排名变化(起-终,正数=进步)", lambda s: int((s > 0).sum())),
        )
    )

    overall = pd.DataFrame(
        [
            {
                "班级": "全部班级",
                "学生数": int(comparison_df["学生姓名"].count()),
                "完整对比人数": int(comparison_df["分数变化(终-起)"].notna().sum()),
                "平均分数变化": comparison_df["分数变化(终-起)"].mean(),
                "平均班级排名变化": comparison_df["班级排名变化(起-终,正数=进步)"].mean(),
                "平均年级排名变化": comparison_df["年级排名变化(起-终,正数=进步)"].mean(),
                "平均参与考试次数": comparison_df["参与考试次数"].mean(),
                "分数提升人数": int((comparison_df["分数变化(终-起)"] > 0).sum()),
                "班排进步人数": int((comparison_df["班级排名变化(起-终,正数=进步)"] > 0).sum()),
                "年排进步人数": int((comparison_df["年级排名变化(起-终,正数=进步)"] > 0).sum()),
            }
        ]
    )

    summary = pd.concat([summary, overall], ignore_index=True)
    for col in summary.columns:
        if col != "班级":
            summary[col] = summary[col].apply(fmt_number)
    return summary


def build_top_tables(comparison_df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    display_cols = [
        "班级",
        "学生姓名",
        "起点得分",
        "终点得分",
        "分数变化(终-起)",
        "起点班级排名",
        "终点班级排名",
        "班级排名变化(起-终,正数=进步)",
        "参与考试次数",
    ]
    score_top = (
        comparison_df.dropna(subset=["分数变化(终-起)"])
        .sort_values("分数变化(终-起)", ascending=False)
        .head(10)[display_cols]
        .reset_index(drop=True)
    )
    rank_top = (
        comparison_df.dropna(subset=["班级排名变化(起-终,正数=进步)"])
        .sort_values("班级排名变化(起-终,正数=进步)", ascending=False)
        .head(10)[display_cols]
        .reset_index(drop=True)
    )

    attention = comparison_df.copy()
    attention["关注指数"] = (
        attention["班级排名变化(起-终,正数=进步)"].apply(lambda x: max(-x, 0) if pd.notna(x) else 0)
        + attention["分数变化(终-起)"].apply(lambda x: max(-x, 0) if pd.notna(x) else 0)
    )
    attention = (
        attention[attention["关注指数"] > 0]
        .sort_values(["关注指数", "班级排名变化(起-终,正数=进步)", "分数变化(终-起)"], ascending=[False, True, True])
        .head(10)[display_cols + ["关注指数"]]
        .reset_index(drop=True)
    )
    return {
        "分数提升 Top 10": score_top,
        "班排进步 Top 10": rank_top,
        "需要关注 Top 10": attention,
    }


def build_rule_note(canonical_exam_sequence: list[str]) -> pd.DataFrame:
    rows = [
        {"分类": "主口径", "内容": "每个学生取第一次出现有效成绩的考试作为起点，取最后一次出现有效成绩的考试作为终点。"},
        {"分类": "严格口径", "内容": f"整张表最左侧第一场考试是“{canonical_exam_sequence[0]}”，最右侧最后一场考试是“{canonical_exam_sequence[-1]}”。"},
        {"分类": "字段说明", "内容": "分数变化 = 终点得分 - 起点得分。"},
        {"分类": "字段说明", "内容": "班级排名变化 = 起点班级排名 - 终点班级排名，正数表示进步。"},
        {"分类": "字段说明", "内容": "年级排名变化 = 起点年级排名 - 终点年级排名，正数表示进步。"},
        {"分类": "字段说明", "内容": "参与考试次数 = 该学生在表中出现有效成绩的考试场次数，用于识别缺考或中途加入。"},
        {"分类": "结论列", "内容": "变化值 > 0 显示“进步”，< 0 显示“退步”，= 0 显示“持平”，为空显示“缺失”。"},
        {"分类": "颜色说明", "内容": "绿色表示进步或提升，红色表示退步或下降，灰色表示持平或缺失。"},
        {"分类": "总览页", "内容": "“结果总览”中的需要关注 Top 10 只作为提醒，不作为最终评价。"},
        {"分类": "适用前提", "内容": "每个班级 1 个 Excel 文件，每个文件只有 1 个有效工作表。"},
        {"分类": "适用前提", "内容": "第 2 行是考试名称，第 3 行每场考试固定 3 列，依次为 得分 / 班级排名 / 年级排名。"},
        {"分类": "复用步骤", "内容": "把同结构 Excel 放入源目录。"},
        {"分类": "复用步骤", "内容": "如目录变化，修改脚本中的 SOURCE_DIR。"},
        {"分类": "复用步骤", "内容": "如输出目录变化，修改脚本中的 OUTPUT_DIR。"},
        {"分类": "复用步骤", "内容": f"执行命令：{PYTHON_CMD} work/grade_comparison_analysis.py"},
        {"分类": "复用步骤", "内容": "结果生成后，优先查看“明细_首末有效”和“班级汇总”。"},
        {"分类": "不适用场景", "内容": "表头不是两层结构，或子列不是固定 得分 / 班级排名 / 年级排名。"},
        {"分类": "不适用场景", "内容": "一个文件里混有多个班或多个不同模板，或考试顺序不是从左到右排列。"},
    ]
    return pd.DataFrame(rows)


def write_overview_sheet(workbook, class_summary_df: pd.DataFrame, top_tables: dict[str, pd.DataFrame]):
    if "结果总览" in workbook.sheetnames:
        del workbook["结果总览"]
    ws = workbook.create_sheet("结果总览", 0)

    title_fill = PatternFill("solid", fgColor="1F4E79")
    title_font = Font(color="FFFFFF", bold=True, size=14)
    subtitle_fill = PatternFill("solid", fgColor="D9EAF7")
    subtitle_font = Font(color="1F4E79", bold=True)
    thin = Side(style="thin", color="D9E2EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "成绩首末场对比结果总览"
    ws["A1"].fill = title_fill
    ws["A1"].font = title_font
    ws.merge_cells("A1:J1")

    overall = class_summary_df[class_summary_df["班级"] == "全部班级"].iloc[0]
    overview = pd.DataFrame(
        [
            ["学生数", overall["学生数"]],
            ["完整对比人数", overall["完整对比人数"]],
            ["平均分数变化", overall["平均分数变化"]],
            ["平均班级排名变化", overall["平均班级排名变化"]],
            ["平均年级排名变化", overall["平均年级排名变化"]],
            ["平均参与考试次数", overall["平均参与考试次数"]],
        ],
        columns=["指标", "结果"],
    )

    row = 3
    row = write_section(ws, row, "全体概览", overview, subtitle_fill, subtitle_font, border)
    row = write_section(ws, row + 1, "班级汇总", class_summary_df, subtitle_fill, subtitle_font, border)
    for title, table_df in top_tables.items():
        row = write_section(ws, row + 1, title, table_df, subtitle_fill, subtitle_font, border)

    apply_basic_sheet_style(ws)
    ws.freeze_panes = "A3"


def write_section(ws, start_row, title, df, title_fill, title_font, border):
    ws.cell(start_row, 1, title)
    ws.cell(start_row, 1).fill = title_fill
    ws.cell(start_row, 1).font = title_font
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=max(2, len(df.columns)))

    row = start_row + 1
    for row_values in dataframe_to_rows(df, index=False, header=True):
        for col_idx, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col_idx, value)
            cell.border = border
        row += 1
    return row


def apply_workbook_styles(workbook):
    for ws in workbook.worksheets:
        apply_basic_sheet_style(ws)
        if ws.title not in {"结果总览", "字段说明_复用规则"}:
            ws.freeze_panes = "D2" if ws.title.startswith("明细_") else "A2"
            ws.auto_filter.ref = ws.dimensions
        apply_change_column_formatting(ws)
        apply_conclusion_formatting(ws)


def apply_basic_sheet_style(ws):
    header_fill = PatternFill("solid", fgColor="244062")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = center
            cell.border = border

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font

    for column_cells in ws.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_length = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 10), 32)

    ws.sheet_view.showGridLines = False


def apply_change_column_formatting(ws):
    green_fill = PatternFill("solid", fgColor="E2F0D9")
    red_fill = PatternFill("solid", fgColor="FCE4D6")
    gray_fill = PatternFill("solid", fgColor="E7E6E6")
    green_font = Font(color="006100", bold=True)
    red_font = Font(color="9C0006", bold=True)
    gray_font = Font(color="666666")

    for header_row in range(1, ws.max_row + 1):
        headers = {cell.value: cell.column for cell in ws[header_row] if cell.value}
        if not any(header in headers for header in CHANGE_COLUMNS):
            continue
        section_end = find_section_end(ws, header_row + 1)
        if section_end < header_row + 1:
            continue
        for header in CHANGE_COLUMNS:
            col_idx = headers.get(header)
            if not col_idx:
                continue
            column_letter = get_column_letter(col_idx)
            cell_range = f"{column_letter}{header_row + 1}:{column_letter}{section_end}"
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=green_font),
            )
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=red_font),
            )
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator="equal", formula=["0"], fill=gray_fill, font=gray_font),
            )


def find_section_end(ws, start_row):
    row_idx = start_row
    while row_idx <= ws.max_row:
        has_value = any(ws.cell(row_idx, col_idx).value is not None for col_idx in range(1, ws.max_column + 1))
        if not has_value:
            break
        row_idx += 1
    return row_idx - 1


def apply_conclusion_formatting(ws):
    fills = {
        "进步": PatternFill("solid", fgColor="E2F0D9"),
        "退步": PatternFill("solid", fgColor="FCE4D6"),
        "持平": PatternFill("solid", fgColor="E7E6E6"),
        "缺失": PatternFill("solid", fgColor="E7E6E6"),
    }
    fonts = {
        "进步": Font(color="006100", bold=True),
        "退步": Font(color="9C0006", bold=True),
        "持平": Font(color="666666"),
        "缺失": Font(color="666666"),
    }

    for header_row in range(1, ws.max_row + 1):
        headers = {cell.value: cell.column for cell in ws[header_row] if cell.value}
        if not any(header in headers for header in ["分数结论", "班排结论", "年排结论"]):
            continue
        section_end = find_section_end(ws, header_row + 1)
        for header in ["分数结论", "班排结论", "年排结论"]:
            col_idx = headers.get(header)
            if not col_idx:
                continue
            for row_idx in range(header_row + 1, section_end + 1):
                cell = ws.cell(row_idx, col_idx)
                if cell.value in fills:
                    cell.fill = fills[cell.value]
                    cell.font = fonts[cell.value]


def build_summary_markdown(
    class_summary: pd.DataFrame,
    first_last_df: pd.DataFrame,
    canonical_exam_sequence: list[str],
) -> str:
    overall = class_summary[class_summary["班级"] == "全部班级"].iloc[0]
    top_score = (
        first_last_df.dropna(subset=["分数变化(终-起)"])
        .sort_values("分数变化(终-起)", ascending=False)
        .head(10)[["班级", "学生姓名", "分数变化(终-起)"]]
    )
    top_rank = (
        first_last_df.dropna(subset=["班级排名变化(起-终,正数=进步)"])
        .sort_values("班级排名变化(起-终,正数=进步)", ascending=False)
        .head(10)[["班级", "学生姓名", "班级排名变化(起-终,正数=进步)"]]
    )

    lines = [
        "# 成绩首末场对比摘要",
        "",
        "## 怎么比",
        "- 主表使用“首个有效考试 vs 最后一个有效考试”，保证所有学生都能进入对比。",
        f"- 补充表使用“严格第一场 vs 最后一场”，即 `{canonical_exam_sequence[0]}` 对比 `{canonical_exam_sequence[-1]}`。",
        "- 如果学生中间有缺考，主表会自动寻找该学生最早和最晚的有效成绩；严格表不会补值。",
        "- 打开 Excel 后优先看 `结果总览`，再看 `明细_首末有效`。",
        "",
        "## 怎么看",
        f"- 学生总数：{int(overall['学生数'])}",
        f"- 有完整主口径对比人数：{int(overall['完整对比人数'])}",
        f"- 平均分数变化：{overall['平均分数变化']}",
        f"- 平均班级排名变化：{overall['平均班级排名变化']}（正数表示进步）",
        f"- 平均年级排名变化：{overall['平均年级排名变化']}（正数表示进步）",
        f"- 平均参与考试次数：{overall['平均参与考试次数']}",
        "- `参与考试次数` 只用于辅助解释数据是否完整，不参与成绩优劣判断。",
        "- 绿色表示进步或提升，红色表示退步或下降，灰色表示持平或缺失。",
        "- `分数结论 / 班排结论 / 年排结论` 会直接显示进步、退步、持平或缺失。",
        "",
        "## 分数提升 Top 10",
    ]

    for _, row in top_score.iterrows():
        lines.append(f"- {row['班级']} {row['学生姓名']}：{row['分数变化(终-起)']} 分")

    lines.extend(["", "## 班排进步 Top 10"])
    for _, row in top_rank.iterrows():
        lines.append(f"- {row['班级']} {row['学生姓名']}：提升 {row['班级排名变化(起-终,正数=进步)']} 名")

    lines.extend(
        [
            "",
            "## 如何复用执行",
            "- 适用前提：每个班级 1 个 Excel 文件，每个文件只有 1 个有效工作表。",
            "- 表头要求：第 2 行是考试名称，第 3 行每场考试固定 3 列，依次为 `得分 / 班级排名 / 年级排名`。",
            "- 如源数据目录变化，修改脚本中的 `SOURCE_DIR`；如输出目录变化，修改 `OUTPUT_DIR`。",
            f"- 执行命令：`{PYTHON_CMD} work/grade_comparison_analysis.py`。",
            "- 结果生成后，默认先看 `结果总览`、`明细_首末有效` 和 `班级汇总`。",
            "- 不适用场景：表头结构不同、一个文件混有多个模板、考试顺序不是从左到右。",
        ]
    )
    return "\n".join(lines) + "\n"


def collect_source_files(source_dir: Path = SOURCE_DIR) -> list[Path]:
    return sorted(
        [
            path
            for path in source_dir.glob("*.xlsx")
            if not path.name.startswith("~") and not path.name.startswith(".~")
        ]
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

    frames = []
    sequences = []
    skipped_files = []
    for path in valid_files:
        try:
            df, exam_sequence = parse_workbook(path)
        except ValueError:
            if not skip_invalid:
                raise
            skipped_files.append(path.name)
            continue
        frames.append(df)
        sequences.append(exam_sequence)

    if not frames:
        raise ValueError("未找到符合模板的原始成绩 Excel 文件。")

    canonical_exam_sequence = max(sequences, key=len)
    long_df = pd.concat(frames, ignore_index=True)
    order_map = {name: idx for idx, name in enumerate(canonical_exam_sequence, start=1)}
    long_df["考试顺序"] = long_df["考试名称"].map(order_map)
    long_df = long_df.sort_values(["班级", "学生姓名", "考试顺序"]).reset_index(drop=True)

    attempts_df = build_attempts(long_df)
    first_last_df = build_first_last_effective(long_df, attempts_df)
    strict_df = build_strict_first_last(long_df, attempts_df, canonical_exam_sequence)
    class_summary_df = build_class_summary(first_last_df)
    exam_stats_df = build_exam_stats(long_df)
    top_tables = build_top_tables(first_last_df)
    rule_note_df = build_rule_note(canonical_exam_sequence)
    summary_md = build_summary_markdown(class_summary_df, first_last_df, canonical_exam_sequence)

    excel_output.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(excel_output, engine="openpyxl") as writer:
        first_last_df.to_excel(writer, sheet_name="明细_首末有效", index=False)
        strict_df.to_excel(writer, sheet_name="明细_严格首末", index=False)
        class_summary_df.to_excel(writer, sheet_name="班级汇总", index=False)
        exam_stats_df.to_excel(writer, sheet_name="考试统计", index=False)
        rule_note_df.to_excel(writer, sheet_name="字段说明_复用规则", index=False)
        long_df.to_excel(writer, sheet_name="长表_原始展开", index=False)
        write_overview_sheet(writer.book, class_summary_df, top_tables)
        apply_workbook_styles(writer.book)

    if summary_output is not None:
        summary_output.parent.mkdir(parents=True, exist_ok=True)
        summary_output.write_text(summary_md, encoding="utf-8")

    return {
        "file_count": len(valid_files),
        "student_count": int(first_last_df["学生姓名"].count()),
        "main_rows": len(first_last_df),
        "long_rows": len(long_df),
        "output_name": excel_output.name,
        "skipped_count": len(skipped_files),
    }


def main():
    source_files = collect_source_files()
    if not source_files:
        raise SystemExit("未找到可分析的 Excel 文件。")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    excel_output = OUTPUT_DIR / OUTPUT_EXCEL_NAME
    summary_output = OUTPUT_DIR / OUTPUT_SUMMARY_NAME
    stats = analyze_files(source_files, excel_output, summary_output, skip_invalid=True)

    print(f"Excel 输出: {excel_output}")
    print(f"摘要输出: {summary_output}")
    print(f"总记录数: {stats['long_rows']}")
    print(f"学生数: {stats['student_count']}")
    if stats["skipped_count"]:
        print(f"已跳过非模板文件数: {stats['skipped_count']}")


if __name__ == "__main__":
    main()
