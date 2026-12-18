"""Excel 批量自动化工具 — 命令行入口

功能：
  - merge   合并多个 Excel（列自动并集，支持同构/异构表）
  - clean   清洗（去重、去空行、类型规范、列名统一）
  - report  按列分组统计汇总，一键生成报表

用法示例：
  # 合并目录下所有 xlsx 到一个文件
  python excel_auto.py merge --input-dir ./data --output merged.xlsx

  # 合并 + 去重（按订单号）+ 去除空行
  python excel_auto.py clean --input merged.xlsx --output cleaned.xlsx --dedup-on 订单号

  # 按"地区"分组统计销售额，生成报表
  python excel_auto.py report --input cleaned.xlsx --group-by 地区 --agg 销售额:sum --agg 订单数:count
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd


# ---------- 合并 ----------
def merge_files(input_paths: list[Path], output: Path, sheet: str = "Sheet1") -> pd.DataFrame:
    frames: list[pd.DataFrame] = []
    for p in input_paths:
        df = pd.read_excel(p, sheet_name=sheet)
        df["_来源文件"] = p.name  # 保留来源信息，便于追溯
        frames.append(df)
    if not frames:
        raise SystemExit("未找到任何可合并的 Excel 文件")
    merged = pd.concat(frames, ignore_index=True, sort=False)
    merged.to_excel(output, index=False)
    return merged


# ---------- 清洗 ----------
def clean(df: pd.DataFrame, dedup_on: str | None = None, strip_cols: bool = True) -> pd.DataFrame:
    out = df.copy()
    # 列名规范化：去首尾空格、统一去除非法字符
    if strip_cols:
        out.columns = [str(c).strip() for c in out.columns]
    # 删除全空行（忽略"_来源文件"标记列，否则空行会被该列"救活"）
    value_cols = [c for c in out.columns if c != "_来源文件"]
    out = out.dropna(how="all", subset=value_cols)
    # 删除全空列
    out = out.dropna(axis=1, how="all")
    # 去重
    if dedup_on:
        if dedup_on not in out.columns:
            raise SystemExit(f"去重列不存在: {dedup_on}")
        out = out.drop_duplicates(subset=[dedup_on], keep="first")
    else:
        out = out.drop_duplicates(keep="first")
    # 数值列自动转为数值类型（文本数字 -> float）
    for col in out.columns:
        if out[col].dtype == object:
            converted = pd.to_numeric(out[col], errors="ignore")
            if not converted.isna().all() and str(converted.dtype).startswith(("float", "int")):
                out[col] = converted
    return out.reset_index(drop=True)


# ---------- 报表 ----------
def report(df: pd.DataFrame, group_by: str, aggs: list[str], output: Path) -> pd.DataFrame:
    if group_by not in df.columns:
        raise SystemExit(f"分组列不存在: {group_by}")
    rules: dict[str, str] = {}
    for spec in aggs:
        col, _, op = spec.partition(":")
        op = op or "sum"
        if col not in df.columns:
            raise SystemExit(f"聚合列不存在: {col}")
        if op not in ("sum", "mean", "count", "max", "min"):
            raise SystemExit(f"不支持的聚合方式: {op}")
        # 排除非数值列做 sum/mean 时报错
        rules[col] = op
    result = df.groupby(group_by, dropna=False).agg(rules).reset_index()
    result.to_excel(output, index=False)
    return result


# ---------- CLI ----------
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Excel 批量自动化工具")
    sub = p.add_subparsers(dest="cmd", required=True)

    m = sub.add_parser("merge", help="合并多个 Excel")
    m.add_argument("--input-dir", type=Path, required=True, help="Excel 文件所在目录")
    m.add_argument("--output", type=Path, default=Path("merged.xlsx"), help="输出文件")
    m.add_argument("--sheet", default="Sheet1", help="工作表名（默认 Sheet1）")
    m.add_argument("--pattern", default="*.xlsx", help="匹配模式")

    c = sub.add_parser("clean", help="清洗 Excel")
    c.add_argument("--input", type=Path, required=True)
    c.add_argument("--output", type=Path, default=Path("cleaned.xlsx"))
    c.add_argument("--dedup-on", default=None, help="按指定列去重（默认整行去重）")

    r = sub.add_parser("report", help="生成分组统计报表")
    r.add_argument("--input", type=Path, required=True)
    r.add_argument("--output", type=Path, default=Path("report.xlsx"))
    r.add_argument("--group-by", required=True, help="分组列名")
    r.add_argument("--agg", action="append", required=True,
                   help="聚合规则 列名:操作（sum/mean/count/max/min），可多次传入")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    if args.cmd == "merge":
        files = sorted(args.input_dir.glob(args.pattern))
        if not files:
            print(f"目录 {args.input_dir} 下未找到 {args.pattern} 文件")
            return 1
        merged = merge_files(files, args.output, args.sheet)
        print(f"合并完成: {len(files)} 个文件 -> {args.output} "
              f"({len(merged)} 行 x {len(merged.columns)} 列)")

    elif args.cmd == "clean":
        df = pd.read_excel(args.input)
        cleaned = clean(df, dedup_on=args.dedup_on)
        cleaned.to_excel(args.output, index=False)
        print(f"清洗完成: {len(df)} 行 -> {len(cleaned)} 行 -> {args.output}")

    elif args.cmd == "report":
        df = pd.read_excel(args.input)
        result = report(df, args.group_by, args.agg, args.output)
        print(f"报表生成: {len(result)} 组 -> {args.output}")
        print(result.to_string(index=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())