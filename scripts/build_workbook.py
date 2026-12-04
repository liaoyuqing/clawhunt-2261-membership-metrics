"""由 metrics_spec.py 生成 deliverables/metrics_definition.xlsx。

用法: python scripts/build_workbook.py [--out deliverables/metrics_definition.xlsx]
所有内容来自 metrics_spec.py，脚本本身不写业务口径，避免文档与表格两处漂移。
"""

from __future__ import annotations

import argparse
import os
import sys

def _ensure_console_encoding() -> None:
    """Windows 控制台默认 cp936，遇到 U+2212 这类字符会抛 UnicodeEncodeError。

    输出到终端时保留本地编码，只把无法编码的字符降级为问号；
    输出被重定向到文件或管道时统一用 UTF-8，保证日志可读、可复跑。
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is None or not hasattr(stream, "reconfigure"):
                continue
            if stream.isatty():
                stream.reconfigure(errors="replace")
            else:
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_ensure_console_encoding()

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from metrics_spec import (  # noqa: E402
    AVAILABILITY,
    BASELINE_DEFAULT,
    BASELINE_FALLBACK_RULE,
    FIELD_LABELS,
    METRICS,
    PITFALLS,
    RENEWAL_SCENARIOS,
)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="2E75B6")
NOTE_FILL = PatternFill("solid", fgColor="DDEBF7")
TITLE_FONT = Font(name="Microsoft YaHei", size=14, bold=True, color="1F4E78")
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Microsoft YaHei", size=10)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(wrap_text=True, vertical="center", horizontal="center")


def style_header(ws, row: int, cols: int, height: int = 30) -> None:
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = height


def style_body(ws, first_row: int, last_row: int, cols: int) -> None:
    for row in ws.iter_rows(min_row=first_row, max_row=last_row, max_col=cols):
        for cell in row:
            cell.font = BODY_FONT
            cell.alignment = WRAP
            cell.border = BORDER


def set_widths(ws, widths) -> None:
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def build_overview(ws) -> None:
    ws.title = "说明"
    ws["A1"] = "会员与服务侧基线指标口径表（虚构示例数据）"
    ws["A1"].font = TITLE_FONT
    lines = [
        ("文件用途", "定义会员与服务侧 16 个基线指标的口径、分子分母、取数可行性、易错点与续约率双口径说明，供核心团队口径评审与上线前后基线采集使用。"),
        ("数据性质", "全部数值示例均为虚构，不含任何真实企业、个人信息或客户名称；指标本身描述的是通用口径。"),
        ("工作表", "指标口径 / 分子分母 / 取数可行性 / 易错点 / 续约率口径说明，共 5 张口径表，另有本说明页。"),
        ("字段数", "指标口径表每行 12 个必填字段，另加序号列；12 字段由 scripts/check_metrics.py 逐格断言非空。"),
        ("基线期默认", BASELINE_DEFAULT + "；理由与逐指标选择见 deliverables/baseline_plan.md 第 2 节。"),
        ("基线期例外", BASELINE_FALLBACK_RULE + "。"),
        ("校验命令", "python scripts/check_metrics.py，末行输出 metrics=16 fields=12 missing=0 pitfalls=9。"),
        ("口径变更", "任何口径调整需核心团队书面确认，并在本表与 baseline_plan.md 同步升版本号，历史口径不覆盖。"),
    ]
    row = 3
    for key, value in lines:
        ws.cell(row=row, column=1, value=key).font = Font(name="Microsoft YaHei", size=10, bold=True)
        ws.cell(row=row, column=2, value=value).font = BODY_FONT
        ws.cell(row=row, column=1).fill = NOTE_FILL
        ws.cell(row=row, column=1).alignment = WRAP
        ws.cell(row=row, column=2).alignment = WRAP
        ws.cell(row=row, column=1).border = BORDER
        ws.cell(row=row, column=2).border = BORDER
        ws.row_dimensions[row].height = 48
        row += 1
    set_widths(ws, [16, 110])


def build_metrics_sheet(ws) -> None:
    ws.title = "指标口径"
    ws.cell(row=1, column=1, value="序号")
    for idx, (label, key) in enumerate(FIELD_LABELS, start=2):
        ws.cell(row=1, column=idx, value=label)
        ws.cell(row=2, column=idx, value=key)
    ws.cell(row=2, column=1, value="row_no")
    style_header(ws, 1, len(FIELD_LABELS) + 1, height=34)
    style_header(ws, 2, len(FIELD_LABELS) + 1, height=22)
    for col in range(1, len(FIELD_LABELS) + 2):
        ws.cell(row=2, column=col).fill = SUBHEADER_FILL
    for offset, metric in enumerate(METRICS):
        row = 3 + offset
        ws.cell(row=row, column=1, value=offset + 1)
        for idx, (_, key) in enumerate(FIELD_LABELS, start=2):
            ws.cell(row=row, column=idx, value=metric[key])
        ws.row_dimensions[row].height = 96
    style_body(ws, 3, 2 + len(METRICS), len(FIELD_LABELS) + 1)
    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(FIELD_LABELS) + 1)}{2 + len(METRICS)}"
    set_widths(ws, [6, 22, 34, 60, 40, 46, 40, 22, 54, 50, 30, 24, 26])


def build_numerator_sheet(ws) -> None:
    ws.title = "分子分母"
    headers = ["序号", "英文标识", "指标名", "部分", "取数口径", "数据来源表与字段", "过滤与排除"]
    for idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=value)
    style_header(ws, 1, len(headers))
    row = 2
    seq = 0
    for metric in METRICS:
        for part, content in (("分子", metric["numerator"]), ("分母", metric["denominator"])):
            seq += 1
            ws.cell(row=row, column=1, value=seq)
            ws.cell(row=row, column=2, value=metric["metric_key"])
            ws.cell(row=row, column=3, value=metric["metric_name"])
            ws.cell(row=row, column=4, value=part)
            ws.cell(row=row, column=5, value=content)
            ws.cell(row=row, column=6, value=metric["data_source"])
            ws.cell(row=row, column=7, value=metric["exclusions"])
            ws.row_dimensions[row].height = 60
            row += 1
    style_body(ws, 2, row - 1, len(headers))
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:G{row - 1}"
    set_widths(ws, [6, 34, 24, 8, 56, 50, 54])


def build_availability_sheet(ws) -> None:
    ws.title = "取数可行性"
    headers = ["序号", "英文标识", "指标名", "可得性", "可信度", "当前数据来源（对象与字段）", "可信度依据", "基线期", "上线后补齐方式"]
    for idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=value)
    style_header(ws, 1, len(headers))
    by_key = {item["metric_key"]: item for item in AVAILABILITY}
    row = 2
    for seq, metric in enumerate(METRICS, start=1):
        item = by_key[metric["metric_key"]]
        values = [
            seq,
            metric["metric_key"],
            metric["metric_name"],
            item["availability"],
            item["confidence"],
            item["current_source"],
            item["confidence_basis"],
            item["baseline_window"],
            item["collection_plan"],
        ]
        for idx, value in enumerate(values, start=1):
            ws.cell(row=row, column=idx, value=value)
        ws.row_dimensions[row].height = 66
        row += 1
    last = row - 1
    style_body(ws, 2, last, len(headers))
    for r in range(2, last + 1):
        ws.cell(row=r, column=4).alignment = CENTER
        ws.cell(row=r, column=5).alignment = CENTER
    dv_available = DataValidation(type="list", formula1="\"available,post_launch\"", allow_blank=False)
    dv_available.error = "只能填 available 或 post_launch"
    dv_available.errorTitle = "可得性取值错误"
    dv_available.prompt = "available=当前可取得；post_launch=上线后采集"
    dv_available.promptTitle = "可得性"
    ws.add_data_validation(dv_available)
    dv_available.add(f"D2:D{last}")
    dv_confidence = DataValidation(type="list", formula1="\"高,中,低,上线后采集\"", allow_blank=False)
    dv_confidence.error = "只能填写 高 / 中 / 低 / 上线后采集"
    dv_confidence.errorTitle = "可信度取值错误"
    dv_confidence.prompt = "available 行填高/中/低；post_launch 行填上线后采集"
    dv_confidence.promptTitle = "可信度"
    ws.add_data_validation(dv_confidence)
    dv_confidence.add(f"E2:E{last}")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:I{last}"
    set_widths(ws, [6, 34, 24, 12, 12, 62, 40, 34, 52])


def build_pitfalls_sheet(ws) -> None:
    ws.title = "易错点"
    headers = ["编号", "易错点", "错误口径", "正确口径", "虚构数值示例", "影响", "涉及指标"]
    for idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=value)
    style_header(ws, 1, len(headers))
    row = 2
    for item in PITFALLS:
        values = [item["id"], item["title"], item["wrong"], item["right"], item["example"], item["impact"], item["metrics"]]
        for idx, value in enumerate(values, start=1):
            ws.cell(row=row, column=idx, value=value)
        ws.row_dimensions[row].height = 96
        row += 1
    style_body(ws, 2, row - 1, len(headers))
    for r in range(2, row):
        ws.cell(row=r, column=1).alignment = CENTER
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:G{row - 1}"
    set_widths(ws, [8, 34, 44, 48, 70, 48, 40])


def build_renewal_sheet(ws) -> None:
    ws.title = "续约率口径说明"
    ws["A1"] = "会员续约率：企业数口径与面积口径的差异、适用场景与并列呈现规则"
    ws["A1"].font = TITLE_FONT
    row = 3
    for values in RENEWAL_SCENARIOS:
        for idx, value in enumerate(values, start=1):
            ws.cell(row=row, column=idx, value=value)
        row += 1
    style_header(ws, 3, 3, height=26)
    style_body(ws, 4, row - 1, 3)
    for r in range(4, row):
        ws.cell(row=r, column=1).font = Font(name="Microsoft YaHei", size=10, bold=True)
    ws.row_dimensions[4].height = 30
    note_row = row + 1
    ws.cell(row=note_row, column=1, value="使用规则")
    ws.cell(row=note_row, column=2, value="内部控制与考核可自由选择口径，但对外披露、对外报表与年度目标只认企业数口径；两口径差异超过 15 个百分点时，报表必须附注说明差异来自哪几家大面积企业。")
    ws.cell(row=note_row, column=1).font = Font(name="Microsoft YaHei", size=10, bold=True)
    ws.cell(row=note_row, column=1).fill = NOTE_FILL
    ws.cell(row=note_row, column=2).alignment = WRAP
    ws.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=3)
    ws.row_dimensions[note_row].height = 54
    set_widths(ws, [16, 78, 62])


def main() -> int:
    parser = argparse.ArgumentParser(description="生成会员与服务侧指标口径表")
    parser.add_argument("--out", default=os.path.join("deliverables", "metrics_definition.xlsx"))
    args = parser.parse_args()

    wb = Workbook()
    build_overview(wb.active)
    build_metrics_sheet(wb.create_sheet())
    build_numerator_sheet(wb.create_sheet())
    build_availability_sheet(wb.create_sheet())
    build_pitfalls_sheet(wb.create_sheet())
    build_renewal_sheet(wb.create_sheet())

    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)
    wb.save(args.out)
    size_kb = os.path.getsize(args.out) / 1024
    print(f"workbook={args.out}")
    print(f"sheets={wb.sheetnames}")
    print(f"metrics={len(METRICS)} pitfalls={len(PITFALLS)} size_kb={size_kb:.1f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
