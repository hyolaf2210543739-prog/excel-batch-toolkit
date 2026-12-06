#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlkit — Excel/CSV 批量处理工具（合并 / 拆分 / 去重 / 匹配 / 汇总 / 清洗）

只用 pandas + openpyxl，无其他依赖。
命令行用法见 README.md，图形界面见 gui.py。
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd

SUPPORTED = {".xlsx", ".xlsm", ".xls", ".csv"}


# ---------------------------------------------------------------- 基础读写
def read_table(path, sheet=0, header=0) -> pd.DataFrame:
    """读 xlsx/xlsm/csv。csv 自动尝试 utf-8-sig / gb18030 / utf-8 编码。"""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在：{p}")
    if p.suffix.lower() == ".csv":
        last = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                return pd.read_csv(p, encoding=enc, header=header)
            except UnicodeDecodeError as e:  # 换编码重试
                last = e
        raise ValueError(f"CSV 编码无法识别：{p}（{last}）")
    return pd.read_excel(p, sheet_name=sheet, header=header)


def write_table(df: pd.DataFrame, path, sheet_name="Sheet1") -> Path:
    """按扩展名写 xlsx 或 csv（csv 用 utf-8-sig，Excel 打开不乱码）。"""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    if p.suffix.lower() == ".csv":
        df.to_csv(p, index=False, encoding="utf-8-sig")
    else:
        with pd.ExcelWriter(p, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet_name[:31] or "Sheet1")
            ws = writer.sheets[sheet_name[:31] or "Sheet1"]
            # 粗略自适应列宽，交付给客户的表更好看
            for idx, col in enumerate(df.columns, start=1):
                width = max(10, min(40, int(df[col].astype(str).str.len().quantile(0.9) or 10) + 2))
                ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = width
    return p


def _safe_name(value) -> str:
    text = str(value)
    text = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", text).strip()
    return text[:80] or "空值"


# ---------------------------------------------------------------- 功能
def merge_tables(paths, add_source=True, header=0) -> pd.DataFrame:
    """把多个表纵向合并成一个；列名不一致时自动补齐（空值为 NaN）。"""
    if not paths:
        raise ValueError("没有选择任何文件")
    frames = []
    for path in paths:
        df = read_table(path, header=header)
        if add_source:
            df.insert(0, "来源文件", Path(path).name)
        frames.append(df)
    merged = pd.concat(frames, ignore_index=True, sort=False)
    # 合并后丢掉完全空白的行
    return merged.dropna(how="all").reset_index(drop=True)


def split_by_column(df: pd.DataFrame, column: str, outdir, prefix="拆分") -> list[Path]:
    """按某列的值拆成多个文件，返回生成的文件列表。"""
    if column not in df.columns:
        raise KeyError(f"找不到列「{column}」，现有列：{list(df.columns)}")
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    files = []
    for value, group in df.groupby(column, dropna=False, sort=True):
        name = f"{prefix}_{_safe_name(value)}.xlsx"
        files.append(write_table(group.reset_index(drop=True), outdir / name))
    return files


def dedupe(df: pd.DataFrame, keys, keep="first") -> pd.DataFrame:
    """按一列或多列去重。keys 可以是字符串（逗号分隔）或列表。"""
    keys = _as_list(keys)
    missing = [k for k in keys if k not in df.columns]
    if missing:
        raise KeyError(f"找不到去重列：{missing}，现有列：{list(df.columns)}")
    if keep not in ("first", "last"):
        keep = False
    return df.drop_duplicates(subset=keys, keep=keep).reset_index(drop=True)


def vlookup(left: pd.DataFrame, right: pd.DataFrame, on, how="left",
            right_suffix="_匹配") -> pd.DataFrame:
    """两表按 key 匹配（类似 VLOOKUP / 左连接）。右表 key 重复时只保留第一条。"""
    on = _as_list(on)
    for name, df in (("左表", left), ("右表", right)):
        missing = [k for k in on if k not in df.columns]
        if missing:
            raise KeyError(f"{name}找不到列：{missing}，现有列：{list(df.columns)}")
    right_dedup = right.drop_duplicates(subset=on, keep="first")
    out = left.merge(right_dedup, on=on, how=how, suffixes=("", right_suffix))
    return out.reset_index(drop=True)


def clean_table(df: pd.DataFrame, drop_empty_rows=True, smart_number=True) -> pd.DataFrame:
    """清洗：去列名空白、去单元格首尾空格、全角空格、删除整行空白、数字文本转数值。"""
    out = df.copy()
    out.columns = [str(c).replace("\n", " ").strip() for c in out.columns]
    keep_text = re.compile(r"单号|编号|手机|电话|身份证|证件|卡号|账号|邮编|编码|code|id|no\b", re.I)
    numeric_pattern = re.compile(r"^-?(0|[1-9]\d*)(\.\d+)?$")
    for col in out.columns:
        dtype = out[col].dtype
        if pd.api.types.is_numeric_dtype(out[col]) or pd.api.types.is_datetime64_any_dtype(out[col]):
            continue
        s = out[col].astype("string").str.replace("\u3000", " ", regex=False).str.strip()
        if smart_number and not keep_text.search(str(col)):
            plain = (s.str.replace(",", "", regex=False).str.replace("￥", "", regex=False)
                      .str.replace("¥", "", regex=False).str.replace("%", "", regex=False))
            converted = pd.to_numeric(plain, errors="coerce")
            # 所有非空值都像数字，且没有前导 0（避免把 00123 这类编号变成 123）
            all_numeric = plain.notna().equals(converted.notna()) or (
                converted.notna().sum() == plain.notna().sum())
            no_leading_zero = not plain.dropna().str.match(r"^0\d+$").any()
            if all_numeric and no_leading_zero and converted.notna().any():
                out[col] = converted
                continue
        out[col] = s
    if drop_empty_rows:
        out = out.dropna(how="all")
    return out.reset_index(drop=True)


def summary_tables(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """生成字段概览与数值汇总两张表。"""
    rows = []
    for col in df.columns:
        s = df[col]
        rows.append({
            "字段": col,
            "类型": str(s.dtype),
            "非空数": int(s.notna().sum()),
            "空值数": int(s.isna().sum()),
            "唯一值": int(s.nunique(dropna=True)),
            "示例": str(s.dropna().iloc[0])[:30] if s.notna().any() else "",
        })
    overview = pd.DataFrame(rows)

    numeric = df.select_dtypes(include="number")
    stat_rows = []
    for col in numeric.columns:
        s = numeric[col].dropna()
        if s.empty:
            continue
        stat_rows.append({
            "字段": col, "非空数": int(s.size), "最小值": s.min(), "最大值": s.max(),
            "平均值": round(float(s.mean()), 4), "合计": round(float(s.sum()), 4),
        })
    stats = pd.DataFrame(stat_rows) if stat_rows else pd.DataFrame(columns=["字段", "非空数", "最小值", "最大值", "平均值", "合计"])
    return {"字段概览": overview, "数值汇总": stats}


def write_summary(df: pd.DataFrame, path) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    sheets = summary_tables(df)
    with pd.ExcelWriter(p, engine="openpyxl") as writer:
        for name, table in sheets.items():
            table.to_excel(writer, index=False, sheet_name=name)
    return p


def _as_list(value) -> list[str]:
    if isinstance(value, str):
        return [x.strip() for x in re.split(r"[,，;；\s]+", value) if x.strip()]
    return list(value)


# ---------------------------------------------------------------- 命令行
def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlkit", description="Excel/CSV 批量处理：合并、拆分、去重、匹配、汇总、清洗")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("merge", help="多个表纵向合并")
    p.add_argument("files", nargs="+", help="要合并的文件（可多个）")
    p.add_argument("-o", "--out", required=True, help="输出文件，如 合并结果.xlsx")
    p.add_argument("--no-source", action="store_true", help="不添加『来源文件』列")

    p = sub.add_parser("split", help="按某列拆分成多个文件")
    p.add_argument("file")
    p.add_argument("-c", "--column", required=True, help="按哪一列拆分")
    p.add_argument("-o", "--outdir", required=True, help="输出文件夹")
    p.add_argument("--prefix", default="拆分", help="文件名前缀")

    p = sub.add_parser("dedupe", help="按列去重")
    p.add_argument("file")
    p.add_argument("-k", "--keys", required=True, help="去重列，多个用逗号分隔")
    p.add_argument("-o", "--out", required=True)
    p.add_argument("--keep", default="first", choices=["first", "last"], help="保留第一条还是最后一条")

    p = sub.add_parser("match", help="两表匹配（VLOOKUP）")
    p.add_argument("left")
    p.add_argument("right")
    p.add_argument("-k", "--keys", required=True, help="匹配键，多个用逗号分隔")
    p.add_argument("-o", "--out", required=True)
    p.add_argument("--how", default="left", choices=["left", "inner", "outer"], help="连接方式")

    p = sub.add_parser("report", help="生成字段概览与数值汇总")
    p.add_argument("file")
    p.add_argument("-o", "--out", required=True)

    p = sub.add_parser("clean", help="清洗：空格、空行、数字转数值")
    p.add_argument("file")
    p.add_argument("-o", "--out", required=True)

    return parser


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    try:
        if args.command == "merge":
            df = merge_tables(args.files, add_source=not args.no_source)
            out = write_table(df, args.out)
            print(f"已合并 {len(args.files)} 个文件 → {len(df)} 行 → {out}")
        elif args.command == "split":
            df = read_table(args.file)
            files = split_by_column(df, args.column, args.outdir, args.prefix)
            print(f"已拆成 {len(files)} 个文件 → {args.outdir}")
            for f in files:
                print("  -", f.name)
        elif args.command == "dedupe":
            df = read_table(args.file)
            before = len(df)
            out_df = dedupe(df, args.keys, keep=args.keep)
            out = write_table(out_df, args.out)
            print(f"去重：{before} 行 → {len(out_df)} 行（删除 {before - len(out_df)} 行）→ {out}")
        elif args.command == "match":
            out_df = vlookup(read_table(args.left), read_table(args.right), args.keys, how=args.how)
            out = write_table(out_df, args.out)
            print(f"匹配完成：{len(out_df)} 行 → {out}")
        elif args.command == "report":
            out = write_summary(read_table(args.file), args.out)
            print(f"汇总已生成 → {out}")
        elif args.command == "clean":
            df = clean_table(read_table(args.file))
            out = write_table(df, args.out)
            print(f"清洗完成：{len(df)} 行 × {len(df.columns)} 列 → {out}")
    except Exception as exc:  # 给命令行用户一句人话，而不是 traceback
        print(f"出错了：{exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
