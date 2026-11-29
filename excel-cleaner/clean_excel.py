#!/usr/bin/env python3
"""
Excel 批量清洗工具（作品 2）
用法：
    python3 clean_excel.py examples/messy_orders.xlsx -o output/
    python3 clean_excel.py input.xlsx --sheet 订单 --dedupe-on 手机号 --out output/

功能：
  1. 去除首尾空格、统一全角标点、清理多余空白
  2. 规范手机号（去掉空格、横杠、+86，11 位校验，非法标为无效）
  3. 解析日期（支持 2026/11/29、2026-11-29、20261129 等）
  4. 金额转数字（去掉 ¥、逗号、空格）
  5. 按指定列去重（默认：手机号；手机号为空时按 姓名+日期）
  6. 填充缺失：城市按渠道众数填，金额缺失填 0 并标记
  7. 输出：clean.xlsx（清洗后明细）+ summary.md（汇总报告）

依赖：pandas, openpyxl
    pip install pandas openpyxl
"""
import argparse
import re
import sys
from pathlib import Path

import pandas as pd


def clean_str(v):
    if pd.isna(v):
        return ""
    s = str(v).strip()
    s = s.translate(str.maketrans("，。：；！？（）【】", ",.:;!?()[]"))
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def clean_phone(v):
    if pd.isna(v):
        return ""
    s = re.sub(r"[\s\-()]", "", str(v))
    s = re.sub(r"^\+?86", "", s)
    s = re.sub(r"\D", "", s)
    return s if re.fullmatch(r"1\d{10}", s) else ""


def clean_money(v):
    if pd.isna(v) or str(v).strip() == "":
        return None
    s = re.sub(r"[¥￥,\s]", "", str(v))
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def main():
    ap = argparse.ArgumentParser(description="Excel 批量清洗工具")
    ap.add_argument("input", help="输入 Excel 文件")
    ap.add_argument("-o", "--out", default="output", help="输出目录（默认 output）")
    ap.add_argument("--sheet", default=0, help="工作表名或序号，默认第一个")
    ap.add_argument("--dedupe-on", default="手机号", help="去重列，默认 手机号")
    args = ap.parse_args()

    in_path = Path(args.input)
    if not in_path.exists():
        print(f"找不到输入文件：{in_path}", file=sys.stderr)
        sys.exit(1)
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(in_path, sheet_name=args.sheet)
    total_in = len(df)
    df.columns = [clean_str(c) for c in df.columns]

    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].map(clean_str)

    phone_invalid = 0
    if "手机号" in df.columns:
        raw = df["手机号"].copy()
        df["手机号"] = df["手机号"].map(clean_phone)
        phone_invalid = int(((raw.astype(str).str.strip() != "") & (df["手机号"] == "")).sum())

    if "日期" in df.columns:
        df["日期"] = pd.to_datetime(df["日期"], format="mixed", errors="coerce").dt.date

    money_missing = 0
    if "金额" in df.columns:
        df["金额"] = df["金额"].map(clean_money)
        money_missing = int(df["金额"].isna().sum())
        df["金额"] = df["金额"].fillna(0)

    if "城市" in df.columns and "渠道" in df.columns:
        mode_by_channel = df.groupby("渠道")["城市"].agg(
            lambda s: s[s != ""].mode().iloc[0] if (s != "").any() else ""
        )
        mask = df["城市"] == ""
        df.loc[mask, "城市"] = df.loc[mask, "渠道"].map(mode_by_channel).fillna("")

    dup_removed = 0
    if args.dedupe_on in df.columns:
        before = len(df)
        key = df[args.dedupe_on].astype(str)
        empty_key = key.str.strip().isin(["", "nan"])
        if "姓名" in df.columns and "日期" in df.columns:
            alt = df["姓名"].astype(str) + "|" + df["日期"].astype(str)
            key = key.where(~empty_key, alt)
        df["_dedupe_key"] = key
        df = df.drop_duplicates(subset=["_dedupe_key"], keep="first").drop(columns=["_dedupe_key"])
        dup_removed = before - len(df)

    clean_path = out_dir / "clean.xlsx"
    df.to_excel(clean_path, index=False)

    summary = []
    summary.append("# 清洗汇总报告\n")
    summary.append(f"- 输入文件：{in_path.name}")
    summary.append(f"- 输入行数：{total_in}")
    summary.append(f"- 输出行数：{len(df)}")
    summary.append(f"- 删除重复：{dup_removed} 行")
    summary.append(f"- 手机号无效/缺失：{phone_invalid} 行")
    summary.append(f"- 金额缺失（已填 0）：{money_missing} 行")
    if "金额" in df.columns:
        summary.append(f"- 金额合计：¥{df['金额'].sum():,.2f}")
        summary.append(f"- 金额均值：¥{df['金额'].mean():,.2f}")
    if "渠道" in df.columns:
        summary.append("\n## 按渠道汇总\n")
        g = df.groupby("渠道").agg(订单数=("渠道", "size"), 金额合计=("金额", "sum"))
        summary.append(g.to_string())
    if "城市" in df.columns:
        summary.append("\n## 按城市汇总（前 10）\n")
        summary.append(df["城市"].value_counts().head(10).to_string())
    summary_path = out_dir / "summary.md"
    summary_path.write_text("\n".join(summary), encoding="utf-8")

    print(f"完成：输入 {total_in} 行 → 输出 {len(df)} 行")
    print(f"  删除重复 {dup_removed} 行，手机号无效 {phone_invalid} 行，金额缺失 {money_missing} 行")
    print(f"  明细：{clean_path}")
    print(f"  汇总：{summary_path}")


if __name__ == "__main__":
    main()
