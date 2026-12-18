#!/usr/bin/env python3
"""Excel/CSV 数据清洗与汇总报表工具。

功能：
- 读取 CSV 或 XLSX（XLSX 需要 openpyxl，CSV 仅用标准库）
- 去除字段首尾空格、统一空值表示、删除完全重复行
- 自动识别并规范化数字（去掉千分位逗号、货币符号）与日期（统一为 YYYY-MM-DD）
- 输出清洗后的 CSV，以及一份 Markdown 汇总报表（行数变化、每列缺失率、
  数值列统计、可选的按列分组求和）

用法：
    python3 data_cleaner.py 输入.csv --out-dir output
    python3 data_cleaner.py 输入.xlsx --group-by 城市 --sum 金额
"""
import argparse
import csv
import json
import re
import statistics
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S")
NUMBER_RE = re.compile(r"^[¥$€]?\s*-?[\d,]+(\.\d+)?%?$")


def read_rows(path: Path):
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            sys.exit("读取 XLSX 需要 openpyxl：pip install openpyxl（CSV 不需要）")
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = [["" if c is None else str(c) for c in row] for row in ws.iter_rows(values_only=True)]
    else:
        text = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                decoded = text.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            decoded = text.decode("utf-8", errors="replace")
        rows = list(csv.reader(decoded.splitlines()))
    rows = [r for r in rows if any(cell.strip() for cell in r)]
    if not rows:
        sys.exit("输入文件没有数据行")
    header = [h.strip() or f"列{i+1}" for i, h in enumerate(rows[0])]
    width = len(header)
    data = [(r + [""] * width)[:width] for r in rows[1:]]
    return header, data


def normalize_cell(value: str) -> str:
    v = value.strip()
    if v.lower() in ("", "null", "none", "nan", "n/a", "-", "--"):
        return ""
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(v, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    if NUMBER_RE.match(v):
        cleaned = v.replace(",", "").lstrip("¥$€").strip()
        if cleaned.endswith("%"):
            cleaned = cleaned[:-1]
        try:
            num = float(cleaned)
        except ValueError:
            return v
        return str(int(num)) if num == int(num) else f"{num:g}"
    return v


def clean(header, data):
    cleaned, seen, dupes = [], set(), 0
    for row in data:
        new_row = [normalize_cell(c) for c in row]
        key = tuple(new_row)
        if key in seen:
            dupes += 1
            continue
        seen.add(key)
        cleaned.append(new_row)
    return cleaned, dupes


def column_stats(header, data):
    stats = []
    for i, name in enumerate(header):
        values = [r[i] for r in data]
        missing = sum(1 for v in values if v == "")
        nums = []
        for v in values:
            try:
                nums.append(float(v))
            except ValueError:
                pass
        entry = {
            "column": name,
            "missing": missing,
            "missing_rate": round(missing / len(data), 4) if data else 0,
            "unique": len(set(values)),
        }
        if nums and len(nums) >= max(1, len(values) - missing) * 0.8:
            entry.update({
                "numeric_count": len(nums),
                "sum": round(sum(nums), 2),
                "mean": round(statistics.mean(nums), 2),
                "min": min(nums),
                "max": max(nums),
            })
        stats.append(entry)
    return stats


def group_sum(header, data, group_by, sum_col):
    gi, si = header.index(group_by), header.index(sum_col)
    totals, counts = defaultdict(float), Counter()
    for row in data:
        try:
            totals[row[gi] or "(空)"] += float(row[si])
            counts[row[gi] or "(空)"] += 1
        except ValueError:
            continue
    return sorted(
        ({"group": k, "count": counts[k], "sum": round(v, 2)} for k, v in totals.items()),
        key=lambda x: -x["sum"],
    )


def main():
    ap = argparse.ArgumentParser(description="Excel/CSV 清洗、去重与汇总报表")
    ap.add_argument("input", help="输入 CSV 或 XLSX 文件")
    ap.add_argument("--out-dir", default="output", help="输出目录（默认 output）")
    ap.add_argument("--group-by", help="按哪一列分组汇总")
    ap.add_argument("--sum", dest="sum_col", help="分组时对哪一列求和")
    args = ap.parse_args()

    src = Path(args.input)
    header, data = read_rows(src)
    cleaned, dupes = clean(header, data)
    stats = column_stats(header, cleaned)
    groups = []
    if args.group_by and args.sum_col:
        if args.group_by not in header or args.sum_col not in header:
            sys.exit(f"分组列或求和列不存在，可用列：{header}")
        groups = group_sum(header, cleaned, args.group_by, args.sum_col)

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    clean_csv = out / f"{src.stem}_clean.csv"
    with clean_csv.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(cleaned)

    report = {
        "source": str(src),
        "rows_before": len(data),
        "rows_after": len(cleaned),
        "duplicates_removed": dupes,
        "columns": stats,
        "group_summary": groups,
    }
    (out / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        f"# 数据清洗报表：{src.name}",
        "",
        f"- 原始数据行：{len(data)}，清洗后：{len(cleaned)}，删除重复行：{dupes}",
        "",
        "| 列 | 缺失数 | 缺失率 | 唯一值数 | 数值合计 | 均值 | 最小 | 最大 |",
        "|---|---|---|---|---|---|---|---|",
    ]
    for s in stats:
        lines.append(
            f"| {s['column']} | {s['missing']} | {s['missing_rate']:.1%} | {s['unique']} | "
            f"{s.get('sum', '-')} | {s.get('mean', '-')} | {s.get('min', '-')} | {s.get('max', '-')} |"
        )
    if groups:
        lines += ["", f"## 按「{args.group_by}」分组，对「{args.sum_col}」求和", "",
                  "| 分组 | 记录数 | 合计 |", "|---|---|---|"]
        lines += [f"| {g['group']} | {g['count']} | {g['sum']} |" for g in groups]
    (out / "report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    print(f"完成：{len(data)} 行 -> {len(cleaned)} 行（去重 {dupes} 行）")
    print(f"清洗结果：{clean_csv}")
    print(f"汇总报表：{out / 'report.md'} / {out / 'report.json'}")


if __name__ == "__main__":
    main()
