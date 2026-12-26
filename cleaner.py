#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
表格整理小工具

干的活很简单：把一份乱糟糟的 xlsx / csv 读进来，
去掉空行、去掉重复行、把日期统一成 2026-12-26 这种格式，
还能按某一列分类汇总，最后输出整理好的文件和一份汇总。

用法看 README.md，或者运行：python3 cleaner.py --help
"""

import argparse
import csv
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

# 常见的日期写法，都试着认一认
DATE_FORMATS = [
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%Y年%m月%d日",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
]


def normalize_date(value):
    """能认出来的日期，统一成 YYYY-MM-DD；认不出来就原样返回。"""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if not isinstance(value, str):
        return value
    text = value.strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return value


def clean_cell(value):
    """单元格清理：去首尾空格，日期统一格式，空字符串变成空。"""
    if value is None:
        return ""
    if isinstance(value, str):
        value = value.strip()
        if value == "":
            return ""
    return normalize_date(value)


def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [list(row) for row in csv.reader(f)]


def read_xlsx(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        sys.exit("读 xlsx 需要 openpyxl，先装一下：pip install openpyxl")
    wb = load_workbook(path, data_only=True)
    ws = wb.active  # 只处理第一个工作表，够用了
    return [[cell for cell in row] for row in ws.iter_rows(values_only=True)]


def read_table(path):
    suffix = Path(path).suffix.lower()
    if suffix == ".csv":
        return read_csv(path)
    if suffix in (".xlsx", ".xlsm"):
        return read_xlsx(path)
    sys.exit(f"只支持 .xlsx 和 .csv，这个文件是 {suffix}，处理不了。")


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f).writerows(rows)


def write_xlsx(path, rows):
    try:
        from openpyxl import Workbook
    except ImportError:
        sys.exit("写 xlsx 需要 openpyxl，先装一下：pip install openpyxl")
    wb = Workbook()
    ws = wb.active
    ws.title = "整理后"
    for row in rows:
        ws.append(row)
    wb.save(path)


def write_table(path, rows):
    suffix = Path(path).suffix.lower()
    if suffix == ".csv":
        write_csv(path, rows)
    elif suffix in (".xlsx", ".xlsm"):
        write_xlsx(path, rows)
    else:
        sys.exit(f"输出只支持 .xlsx 和 .csv，你给的是 {suffix}。")


def clean_rows(rows):
    """去空行、去重（保留第一次出现的顺序），返回 (表头, 数据行, 统计)。"""
    if not rows:
        return [], [], {"原始行数": 0, "空行": 0, "重复行": 0, "剩下": 0}
    header = [str(clean_cell(c)) for c in rows[0]]
    seen = set()
    data = []
    empty = dup = 0
    for raw in rows[1:]:
        row = [clean_cell(c) for c in raw]
        # 补齐到和表头一样长，免得后面错位
        row += [""] * (len(header) - len(row))
        row = row[: len(header)]
        if all(c == "" for c in row):
            empty += 1
            continue
        key = tuple(str(c) for c in row)
        if key in seen:
            dup += 1
            continue
        seen.add(key)
        data.append(row)
    stats = {"原始行数": len(rows) - 1, "空行": empty, "重复行": dup, "剩下": len(data)}
    return header, data, stats


def summarize(header, data, group_by, sum_by=None):
    """按 group_by 列分类计数；给了 sum_by 就再把那列的数字加起来。"""
    if group_by not in header:
        sys.exit(f"找不到列「{group_by}」，表头是：{header}")
    gi = header.index(group_by)
    si = None
    if sum_by:
        if sum_by not in header:
            sys.exit(f"找不到列「{sum_by}」，表头是：{header}")
        si = header.index(sum_by)

    counts = Counter()
    totals = defaultdict(float)
    for row in data:
        key = str(row[gi]) if row[gi] != "" else "(空)"
        counts[key] += 1
        if si is not None:
            try:
                totals[key] += float(str(row[si]).replace(",", ""))
            except ValueError:
                pass  # 不是数字就不加，不报错

    lines = [f"按「{group_by}」分类汇总："]
    for key, n in counts.most_common():
        line = f"  {key}：{n} 行"
        if si is not None:
            total = totals[key]
            total_text = f"{total:.2f}".rstrip("0").rstrip(".")
            line += f"，{sum_by} 合计 {total_text}"
        lines.append(line)
    return lines


def main():
    parser = argparse.ArgumentParser(description="表格整理：去空行、去重、统一日期、分类汇总")
    parser.add_argument("input", help="输入文件，.xlsx 或 .csv")
    parser.add_argument("-o", "--output", help="输出文件，.xlsx 或 .csv；不写就自动起名")
    parser.add_argument("--group-by", help="按哪一列分类汇总，比如：类别")
    parser.add_argument("--sum-by", help="汇总时把哪一列数字加起来，比如：金额（要配合 --group-by）")
    args = parser.parse_args()

    rows = read_table(args.input)
    header, data, stats = clean_rows(rows)

    if args.output:
        output = args.output
    else:
        p = Path(args.input)
        output = str(p.with_name(p.stem + "_整理后" + p.suffix))
    write_table(output, [header] + data)

    print(f"整理完了：{args.input} -> {output}")
    print(f"  原始 {stats['原始行数']} 行，去掉空行 {stats['空行']} 行、重复 {stats['重复行']} 行，剩下 {stats['剩下']} 行")
    if args.group_by:
        for line in summarize(header, data, args.group_by, args.sum_by):
            print(line)


if __name__ == "__main__":
    main()
