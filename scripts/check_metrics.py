"""口径表一致性校验：字段齐全、公式可算、双口径在场、可得性合规、易错点带数值。

用法: python scripts/check_metrics.py [--xlsx deliverables/metrics_definition.xlsx]
退出码 0 表示全部检查通过；任何一条 FAILED 退出码 1。
末行固定输出 metrics=<n> fields=12 missing=<n> pitfalls=<n>，供 REVIEW 与正文引用真实实测值。
"""

from __future__ import annotations

import argparse
import os
import re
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

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from metrics_spec import FIELD_LABELS, REQUIRED_FIELD_KEYS  # noqa: E402

REQUIRED_SHEETS = ["指标口径", "分子分母", "取数可行性", "易错点", "续约率口径说明"]
SNAKE_CASE = re.compile(r"^[a-z][a-z0-9_]*$")

failures: list[str] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    status = "PASS" if ok else "FAILED"
    line = "[{}] {}".format(status, name)
    if detail:
        line += " :: " + detail
    print(line)
    if not ok:
        failures.append(name)


def read_metrics(ws):
    """指标口径表前两行是中文/英文字段名双行表头，数据从第 3 行开始。"""
    header_cn = [ws.cell(row=1, column=c).value for c in range(2, 2 + len(FIELD_LABELS))]
    header_en = [ws.cell(row=2, column=c).value for c in range(2, 2 + len(FIELD_LABELS))]
    rows = []
    for r in range(3, ws.max_row + 1):
        name = ws.cell(row=r, column=2).value
        if not name:
            continue
        record = {key: ws.cell(row=r, column=2 + idx).value for idx, key in enumerate(REQUIRED_FIELD_KEYS)}
        record["_row"] = r
        rows.append(record)
    return header_cn, header_en, rows


def read_availability(ws):
    records = []
    for r in range(2, ws.max_row + 1):
        key = ws.cell(row=r, column=2).value
        if not key:
            continue
        records.append({
            "metric_key": str(key),
            "availability": str(ws.cell(row=r, column=4).value or "").strip(),
            "confidence": str(ws.cell(row=r, column=5).value or "").strip(),
            "source": str(ws.cell(row=r, column=6).value or "").strip(),
            "baseline": str(ws.cell(row=r, column=8).value or "").strip(),
            "plan": str(ws.cell(row=r, column=9).value or "").strip(),
        })
    return records


def read_pitfalls(ws):
    items = []
    for r in range(2, ws.max_row + 1):
        pid = ws.cell(row=r, column=1).value
        if not pid:
            continue
        items.append({
            "id": str(pid).strip(),
            "title": str(ws.cell(row=r, column=2).value or ""),
            "example": str(ws.cell(row=r, column=5).value or ""),
            "impact": str(ws.cell(row=r, column=6).value or ""),
        })
    return items


def main() -> int:
    parser = argparse.ArgumentParser(description="校验指标口径表")
    parser.add_argument("--xlsx", default=os.path.join("deliverables", "metrics_definition.xlsx"))
    parser.add_argument("--docs", default="deliverables")
    args = parser.parse_args()

    wb = load_workbook(args.xlsx)

    print("== 结构 ==")
    check("工作簿可打开", True, args.xlsx)
    missing_sheets = [s for s in REQUIRED_SHEETS if s not in wb.sheetnames]
    check("必需工作表齐全", not missing_sheets, "sheets={} missing={}".format(wb.sheetnames, missing_sheets))
    if missing_sheets:
        print("FATAL: 缺少工作表，后续检查跳过")
        return 1

    ws_metrics = wb["指标口径"]
    header_cn, header_en, metrics = read_metrics(ws_metrics)
    expected_cn = [label for label, _ in FIELD_LABELS]
    check("中文字段表头与规范一致", header_cn == expected_cn, "header={}".format(header_cn))
    check("英文字段表头与规范一致", header_en == REQUIRED_FIELD_KEYS, "header={}".format(header_en))

    print("== 指标数量与字段完整性 ==")
    metric_count = len(metrics)
    check("指标数不少于 14", metric_count >= 14, "metrics={}".format(metric_count))
    missing_cells = []
    for record in metrics:
        row_no = record["_row"]
        for key in REQUIRED_FIELD_KEYS:
            value = record.get(key)
            if value is None or str(value).strip() == "":
                missing_cells.append("row{}.{}".format(row_no, key))
    check("12 个字段逐格非空", not missing_cells,
          "fields={} missing={} {}".format(len(REQUIRED_FIELD_KEYS), len(missing_cells), missing_cells[:5]))

    keys = [str(record["metric_key"]).strip() for record in metrics]
    check("英文标识唯一", len(keys) == len(set(keys)), "unique={}".format(len(set(keys))))
    bad_keys = [k for k in keys if not SNAKE_CASE.match(k)]
    check("英文标识为 snake_case", not bad_keys, "bad={}".format(bad_keys))

    print("== 公式与分子分母一致性 ==")
    formula_issues = []
    for record in metrics:
        formula = str(record["formula"]).strip()
        numerator = str(record["numerator"]).strip()
        denominator = str(record["denominator"]).strip()
        metric_key = str(record["metric_key"]).strip()
        if numerator == denominator:
            formula_issues.append(metric_key + ": 分子与分母文本相同")
        if formula == numerator or formula == denominator:
            formula_issues.append(metric_key + ": 公式与分子或分母文本相同")
        if "÷" not in formula and "百分位" not in formula:
            formula_issues.append(metric_key + ": 公式缺少除号也未声明分位数")
    check("公式不能由分子或分母原文照抄", not formula_issues, "issues={}".format(formula_issues))

    declared = [str(r["formula"]) for r in metrics]
    check("每个指标的计算公式非模板复用", len(declared) == len(set(declared)), "unique={}".format(len(set(declared))))

    print("== 续约率双口径（AC2）==")
    by_key = {str(record["metric_key"]).strip(): record for record in metrics}
    company = by_key.get("membership_renewal_rate_by_company")
    area = by_key.get("membership_renewal_rate_by_area")
    check("存在企业数口径续约率", company is not None, "membership_renewal_rate_by_company")
    check("存在面积口径续约率", area is not None, "membership_renewal_rate_by_area")
    if company and area:
        check("企业数口径写明适用场景", "适用场景" in str(company["definition"]), str(company["definition"])[-36:])
        check("面积口径写明适用场景", "适用场景" in str(area["definition"]), str(area["definition"])[-36:])
        check("两口径公式不同", company["formula"] != area["formula"], str(company["formula"]) + " / " + str(area["formula"]))
        ws_renewal = wb["续约率口径说明"]
        scenario_rows = []
        for r in range(3, ws_renewal.max_row + 1):
            first = ws_renewal.cell(row=r, column=1).value
            if first and str(first) != "使用规则":
                col2 = str(ws_renewal.cell(row=r, column=2).value or "")
                col3 = str(ws_renewal.cell(row=r, column=3).value or "")
                scenario_rows.append((str(first), col2, col3))
        labels = [row[0] for row in scenario_rows]
        check("续约率说明表含适用场景行", "适用场景" in labels, "labels={}".format(labels))
        check("续约率说明表两列口径均非空", all(row[1] and row[2] for row in scenario_rows),
              "rows={}".format(len(scenario_rows)))

    print("== 取数可得性与可信度（AC3）==")
    ws_avail = wb["取数可行性"]
    avail_records = read_availability(ws_avail)
    check("可行性表行数与指标数一致", len(avail_records) == metric_count,
          "rows={} metrics={}".format(len(avail_records), metric_count))
    covered = {record["metric_key"] for record in avail_records}
    check("每个指标都有可得性记录", covered == set(keys), "missing={}".format(sorted(set(keys) - covered)))
    bad_availability = [r["metric_key"] for r in avail_records if r["availability"] not in {"available", "post_launch"}]
    check("可得性取值合法", not bad_availability, "bad={}".format(bad_availability))
    available_rows = [r for r in avail_records if r["availability"] == "available"]
    post_rows = [r for r in avail_records if r["availability"] == "post_launch"]
    check("available 行都有来源与高中低可信度",
          all(r["source"] and r["confidence"] in {"高", "中", "低"} for r in available_rows),
          "available={}".format(len(available_rows)))
    check("post_launch 行标注上线后采集且有补齐方式",
          all(r["confidence"] == "上线后采集" and r["plan"] for r in post_rows),
          "post_launch={}".format(len(post_rows)))
    check("可得性两类都有样例", bool(available_rows) and bool(post_rows),
          "available={} post_launch={}".format(len(available_rows), len(post_rows)))
    check("每行都写了基线期", all(r["baseline"] for r in avail_records), "baseline 列非空")
    dv_formulas = [str(dv.formula1) for dv in ws_avail.data_validations.dataValidation]
    check("可得性/可信度有下拉校验", len(dv_formulas) >= 2, "validations={}".format(dv_formulas))

    print("== 易错点清单（AC4）==")
    ws_pit = wb["易错点"]
    pitfalls = read_pitfalls(ws_pit)
    check("易错点不少于 6 条", len(pitfalls) >= 6, "pitfalls={}".format(len(pitfalls)))
    for item in pitfalls:
        pid = item["id"]
        has_number = bool(re.search(r"\d", item["example"]))
        check(pid + " 虚构示例含数值", has_number, item["example"][:36])
        check(pid + " 写了影响判断", bool(item["impact"].strip()), item["impact"][:24])
    ids = [item["id"] for item in pitfalls]
    check("易错点编号唯一", len(ids) == len(set(ids)), "ids={}".format(ids))

    print("== 文档与工作簿一致 ==")
    pit_md = os.path.join(args.docs, "metric_pitfalls.md")
    plan_md = os.path.join(args.docs, "baseline_plan.md")
    if os.path.exists(pit_md):
        with open(pit_md, encoding="utf-8") as fh:
            text = fh.read()
        md_ids = re.findall(r"^## (P\d+)", text, flags=re.MULTILINE)
        check("易错点 Markdown 编号与表内一致", sorted(md_ids) == sorted(ids),
              "md={} xlsx={}".format(md_ids, ids))
        parts = re.split(r"^## (P\d+) ", text, flags=re.MULTILINE)
        sections = {}
        for i in range(1, len(parts) - 1, 2):
            sections[parts[i]] = parts[i + 1]
        missing_example = [pid for pid in ids
                           if "虚构数值示例" not in sections.get(pid, "")
                           or not re.search(r"\d", sections.get(pid, ""))]
        check("易错点 Markdown 每条含带数值的虚构示例", not missing_example, "missing={}".format(missing_example))
        missing_side = [pid for pid in ids
                        if "错误口径" not in sections.get(pid, "") or "正确口径" not in sections.get(pid, "")]
        check("易错点 Markdown 每条例标错误与正确口径", not missing_side, "missing={}".format(missing_side))
    else:
        check("易错点 Markdown 存在", False, pit_md)
    if os.path.exists(plan_md):
        with open(plan_md, encoding="utf-8") as fh:
            plan = fh.read()
        check("采集方案写明默认基线期", "上线前最近 3 个自然月" in plan, "baseline default")
        check("采集方案写明备选基线期与切换规则", "上线后首个完整自然月" in plan and "30%" in plan, "fallback rule")
        check("采集方案写明续约率双口径适用场景", "适用场景" in plan and "面积" in plan, "renewal scenario")
    else:
        check("采集方案 Markdown 存在", False, plan_md)

    print("== 汇总 ==")
    print("metrics={} fields={} missing={} pitfalls={}".format(metric_count, len(REQUIRED_FIELD_KEYS), len(missing_cells), len(pitfalls)))
    print("available={} post_launch={} sheets={}".format(len(available_rows), len(post_rows), len(wb.sheetnames)))
    floor_ok = "true" if metric_count >= 14 and len(pitfalls) >= 6 else "false"
    print("ac_floor_ok=" + floor_ok)
    if failures:
        print("RESULT=FAILED failed_checks={}".format(len(failures)))
        for name in failures:
            print("  - " + name)
        return 1
    print("RESULT=PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
