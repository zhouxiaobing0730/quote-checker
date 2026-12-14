"""Compare two quotations offline. Run python quote_check.py --help."""
import argparse
import csv
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ALIASES = {
    "id": ("零件编号", "零件号", "物料编码", "物料编号", "图号", "sku", "part number", "part no"),
    "name": ("零件名称", "产品名称", "名称", "品名", "item", "description"),
    "finish": ("表面处理", "规格/表面处理", "表面工艺", "finish"),
    "qty": ("数量", "数量(件)", "数量(个)", "qty", "quantity"),
    "gross_unit": ("含税单价", "含税单价(元)", "单价(含税)", "gross unit"),
    "gross_total": ("含税总价", "含税总价(元)", "含税金额", "总价(含税)", "gross total"),
    "net_unit": ("未税单价", "未税单价(元)", "不含税单价", "单价(未税)", "net unit"),
    "net_total": ("未税总价", "未税总价(元)", "未税金额", "不含税总价", "总价(未税)", "net total"),
    "rate": ("税率", "增值税率", "vat", "tax rate"),
}
REQUIRED = {"qty", "gross_unit", "gross_total"}
NUM = ("qty", "gross_unit", "gross_total", "net_unit", "net_total", "rate")
CENT = Decimal("0.01")
LIMIT = 10000


def clean(v):
    return " ".join(unicodedata.normalize("NFKC", str(v) if v is not None else "").split())


def header(v):
    return re.sub(r"\s+", "", clean(v)).casefold()


def money(v):
    return v.quantize(CENT, rounding=ROUND_HALF_UP)


def number(raw, is_rate=False):
    s = clean(raw)
    if not s:
        return None
    percent = s.endswith("%")
    if percent:
        s = s[:-1]
    s = s.removeprefix("¥")
    if not re.fullmatch(r"[+-]?(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?", s):
        raise ValueError("不是可识别的数字")
    d = Decimal(s.replace(",", ""))
    if abs(d) > Decimal("1000000000000") or d.as_tuple().exponent < -12:
        raise ValueError("数字过大或小数位过多")
    if is_rate:
        if percent:
            d /= 100
        if not 0 <= d <= 1:
            raise ValueError("税率须用 13% 或 0.13 这样的格式")
    elif percent:
        raise ValueError("数量和金额不能是百分数")
    return d


def input_rows(path, sheet):
    if path.suffix.casefold() == ".csv":
        if sheet:
            raise ValueError("CSV 不支持指定工作表")
        with path.open(encoding="utf-8-sig", newline="") as fp:
            for row in csv.reader(fp):
                yield row, set()
        return
    if path.suffix.casefold() != ".xlsx":
        raise ValueError(f"仅支持 .xlsx 和 UTF-8 CSV：{path.name}")
    cached = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        source = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            if sheet not in cached.sheetnames and sheet is not None:
                raise ValueError(f"找不到工作表：{sheet}")
            choice = sheet or cached.sheetnames[0]
            for values, orig in zip(cached[choice].iter_rows(values_only=True), source[choice].iter_rows()):
                frozen = {i for i, c in enumerate(orig) if c.data_type == "f" and values[i] is None}
                yield values, frozen
        finally:
            source.close()
    finally:
        cached.close()


def columns(row):
    found = {}
    for i, val in enumerate(row):
        for key, aliases in ALIASES.items():
            if header(val) in {header(a) for a in aliases}:
                if key in found:
                    raise ValueError(f"表头有重复列：{clean(val)}")
                found[key] = i
    return found


def read_quote(path, sheet, label, issues, default_rate):
    rows = {}
    duplicates = set()
    idx = None
    for line, (raw, pending) in enumerate(input_rows(path, sheet), start=1):
        if line > LIMIT:
            raise ValueError(f"{label}超过 {LIMIT} 行，请拆分后再核对")
        if idx is None:
            if line > 30:
                break
            candidate = columns(raw)
            if REQUIRED <= candidate.keys() and {"id", "name"} & candidate.keys():
                idx = candidate
            continue

        def get(field):
            i = idx.get(field, -1)
            return raw[i] if 0 <= i < len(raw) else None

        if not any(clean(v) for v in raw) and not pending:
            continue
        ident, name, finish = [clean(get(k)) for k in ("id", "name", "finish")]
        if (ident or name) in {"合计", "总计", "小计", "含税合计", "含税总计"}:
            continue
        if not any(clean(get(k)) or idx.get(k) in pending for k in NUM):
            continue
        if not (ident or name):
            issues.append([label, line, "", "缺少零件编号或名称，未匹配"])
            continue
        key = ("编号" if ident else "名称", (ident or name).casefold(), finish.casefold())
        d = {"line": line, "id": ident, "name": name, "finish": finish}
        for k in NUM:
            try:
                if idx.get(k) in pending:
                    raise ValueError("公式没有缓存结果，请用 Excel 重新计算并保存")
                value = number(get(k), k == "rate")
                if value is None and k in REQUIRED:
                    raise ValueError("必填数字为空")
                if value is None and k == "rate":
                    value = default_rate
                d[k] = value
            except ValueError as exc:
                issues.append([label, line, ident or name, f"{ALIASES[k][0]}：{exc}"])
                d[k] = None
        audit(label, d, issues)
        if key in rows:
            if key not in duplicates:
                issues.append([label, rows[key]["line"], ident or name, "匹配键重复，所有同键行均不自动比对"])
            duplicates.add(key)
        if key in duplicates:
            issues.append([label, line, ident or name, "同键重复，未比对"])
        else:
            rows[key] = d
    if idx is None:
        raise ValueError(f"{label}前 30 行未找到表头：需有零件编号或名称、数量、含税单价、含税总价")
    return {k: v for k, v in rows.items() if k not in duplicates}, duplicates


def audit(label, d, issues):
    q, g, gt, n, nt, tax = [d[k] for k in NUM]

    def check(actual, expected, title):
        if abs(actual - expected) > CENT:
            issues.append([label, d["line"], d["id"] or d["name"],
                           f"{title}：表内 {actual}，计算 {expected}"])

    if None not in (q, g, gt):
        check(gt, money(q * g), "含税总价 vs 数量×含税单价")
    if None not in (q, n, nt):
        check(nt, money(q * n), "未税总价 vs 数量×未税单价")
    if tax is not None:
        if None not in (g, n):
            check(g, money(n * (1 + tax)), "含税单价 vs 未税单价×(1+税率)")
        if None not in (gt, nt):
            check(gt, money(nt * (1 + tax)), "含税总价 vs 未税总价×(1+税率)")


def compare(old, new, excluded):
    for key in sorted((old.keys() | new.keys()) - excluded):
        a, b = old.get(key), new.get(key)
        item = b or a
        checked = NUM[:-1]
        pairs = [(a.get(k) if a else None, b.get(k) if b else None) for k in checked]
        flags = []
        if a and b:
            for k, (x, y) in zip(checked, pairs):
                if None not in (x, y) and x != y:
                    flags.append(ALIASES[k][0])
            if a["name"] != b["name"]:
                flags.append("名称")
            missing = any(None in p for p in pairs[:3]) or any((x is None) != (y is None) for x, y in pairs[3:])
            state = "、".join(flags) + "变化" if flags else "无已知变化" if missing else "无变化"
            if missing:
                state += "（部分缺数）"
        else:
            state = "新增" if b else "移除"
        yield [state, item["id"], item["name"], item["finish"], a and a["line"], b and b["line"]] + [
            value for x, y in pairs for value in (x, y, y - x if None not in (x, y) else None)
        ]


def add_row(sheet, values):
    sheet.append(values)
    for c in sheet[sheet.max_row]:
        # Treat every user-derived text cell as literal, including a leading equals sign.
        if isinstance(c.value, str):
            c.data_type = "s"


def run(old_path, new_path, out, old_sheet=None, new_sheet=None, default_rate=None):
    if out.suffix.casefold() != ".xlsx":
        raise ValueError("输出文件必须是 .xlsx")
    if out.resolve() in {old_path.resolve(), new_path.resolve()} or out.exists():
        raise ValueError("输出文件已存在或指向原表，请使用一个新文件名")
    issues = []
    old, old_dupes = read_quote(old_path, old_sheet, "旧版", issues, default_rate)
    new, new_dupes = read_quote(new_path, new_sheet, "新版", issues, default_rate)
    excluded = old_dupes | new_dupes
    for label, source, other_dupes, own_dupes in (("旧版", old, new_dupes, old_dupes),
                                                  ("新版", new, old_dupes, new_dupes)):
        for key in (source.keys() & other_dupes) - own_dupes:
            d = source[key]
            issues.append([label, d["line"], d["id"] or d["name"], "另一版本同键重复，本行未比对"])
    if not old and not new and not issues:
        raise ValueError("两份表均未发现报价明细")
    wb = Workbook()
    diff = wb.active
    diff.title = "版本对比"
    add_row(diff, ["结果", "零件编号", "零件名称", "表面处理", "旧表行", "新表行"] + [
        label + ALIASES[key][0] for key in NUM[:-1] for label in ("旧", "新", "差额")
    ])
    count = 0
    for record in compare(old, new, excluded):
        add_row(diff, record)
        count += 1
    review = wb.create_sheet("待复核")
    add_row(review, ["版本", "原表行", "零件", "复核原因"])
    for issue in issues:
        add_row(review, issue)
    notes = wb.create_sheet("读我")
    for note in ("使用说明", "差额＝新版减旧版。增删行不计算差额。",
                 "以零件编号＋表面处理为匹配键；没有编号才用名称＋表面处理。表面处理变更将列为增删。",
                 "审核容差为 0.01 元，金额四舍五入保留两位。税率缺失且未提供默认税率时不校验税额。",
                 "待复核不是报价错误的最终结论；先确认舍入方式、公式和重复件。",
                 "本工具只处理报价明细，不校验人工合计、运费或整单折扣。"):
        add_row(notes, [note])
    for ws in wb:
        ws.freeze_panes = "B2" if ws == diff else "A2"
        if ws != notes:
            ws.auto_filter.ref = ws.dimensions
        for c in ws[1]:
            c.font = Font(color="FFFFFF", bold=True)
            c.fill = PatternFill("solid", fgColor="183B56")
        for i in range(1, ws.max_column + 1):
            widths = {1: 35, 2: 18, 3: 24, 4: 20} if ws == diff else {1: 95} if ws == notes else {1: 12, 2: 12, 3: 24, 4: 74}
            ws.column_dimensions[get_column_letter(i)].width = widths.get(i, 15)
        if ws == review:
            for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
                row[0].alignment = Alignment(wrap_text=True)
    with out.open("xb") as sink:
        wb.save(sink)
    return count, len(issues)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("old", type=Path)
    p.add_argument("new", type=Path)
    p.add_argument("-o", "--output", type=Path, default=Path("核对结果.xlsx"))
    p.add_argument("--old-sheet")
    p.add_argument("--new-sheet")
    p.add_argument("--tax", help="默认税率，例如 13%%；报价行自带税率优先")
    args = p.parse_args()
    try:
        count, warnings = run(args.old, args.new, args.output, args.old_sheet, args.new_sheet, number(args.tax, True))
    except (ValueError, OSError, InvalidOperation, csv.Error) as e:
        print(f"未生成报告：{e}", file=sys.stderr)
        return 1
    print(f"已生成 {args.output}：{count} 条比对记录，{warnings} 条待复核。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
