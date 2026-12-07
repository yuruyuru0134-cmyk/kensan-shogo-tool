#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel・CSV 検算・照合ツール

2つのファイル（CSV または Excel .xlsx）を読み込み、指定したキー列で
突き合わせて、指定した数値列（金額・件数など）のずれを一覧で出します。

使い方:
    python3 kensan.py ファイルA ファイルB --key 列名 --check 列名1,列名2
                      [--tol 0] [--out レポート.csv]

終了コード:
    0 = ずれなし
    2 = ずれあり
    1 = 使い方やファイルのエラー
"""

import argparse
import csv
import sys
from pathlib import Path


# ---------------------------------------------------------------- 読み込み

def read_csv_file(path):
    """CSVを utf-8-sig → cp932 の順で読みを試す。"""
    raw = Path(path).read_bytes()
    text = None
    for enc in ("utf-8-sig", "cp932"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError(f"{path}: 文字コードを判定できませんでした（utf-8 / cp932 のどちらでも読めません）")
    rows = [r for r in csv.reader(text.splitlines()) if any(c.strip() for c in r)]
    return rows_to_table(rows, path)


def read_excel_file(path):
    """Excel (.xlsx) の先頭シートを読む。"""
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        cells = ["" if c is None else c for c in row]
        if any(str(c).strip() for c in cells):
            rows.append(cells)
    wb.close()
    return rows_to_table(rows, path)


def rows_to_table(rows, path):
    """先頭行を見出しとして、(見出しリスト, 行の辞書リスト) を返す。"""
    if not rows:
        raise ValueError(f"{path}: 中身が空です")
    headers = [str(h).strip() for h in rows[0]]
    table = []
    for r in rows[1:]:
        record = {}
        for i, h in enumerate(headers):
            record[h] = r[i] if i < len(r) else ""
        table.append(record)
    return headers, table


def read_table(path):
    suffix = Path(path).suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return read_excel_file(path)
    if suffix == ".csv":
        return read_csv_file(path)
    raise ValueError(f"{path}: 対応していないファイル形式です（.csv か .xlsx を指定してください）")


# ---------------------------------------------------------------- 値の扱い

def normalize_key(value):
    """キー列の値を照合用にそろえる（前後の空白を取る）。"""
    if value is None:
        return ""
    return str(value).strip().replace("　", " ")


def parse_number(value):
    """数値として読めれば float、読めなければ None を返す。
    カンマ・空白・「円」・通貨記号は取り除いてから判定する。"""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    for ch in (",", "，", " ", "　", "円", "¥", "￥"):
        s = s.replace(ch, "")
    if s in ("", "-", "―"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def fmt_num(x):
    """表示用: 整数なら整数らしく、小数ならそのまま。"""
    if x is None:
        return ""
    if float(x).is_integer():
        return f"{int(x):,}"
    return f"{x:,.2f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------- 照合

def aggregate(table, key_col, check_cols):
    """キーごとに、チェック列の合計と件数をまとめる。"""
    result = {}
    for record in table:
        key = normalize_key(record.get(key_col, ""))
        bucket = result.setdefault(key, {"count": 0, "sums": {c: 0.0 for c in check_cols},
                                         "bad": {c: 0 for c in check_cols}})
        bucket["count"] += 1
        for c in check_cols:
            num = parse_number(record.get(c, ""))
            if num is None:
                bucket["bad"][c] += 1
            else:
                bucket["sums"][c] += num
    return result


def compare(name_a, agg_a, name_b, agg_b, check_cols, tol):
    """ずれの一覧を作る。各要素は (種別, キー, 列, Aの値, Bの値, 差)。"""
    diffs = []
    keys_a = set(agg_a)
    keys_b = set(agg_b)

    for key in sorted(keys_a - keys_b):
        diffs.append(("Aのみ（Bに無い）", key, "", "", "", ""))
    for key in sorted(keys_b - keys_a):
        diffs.append(("Bのみ（Aに無い）", key, "", "", "", ""))

    for key in sorted(keys_a & keys_b):
        for c in check_cols:
            va = agg_a[key]["sums"][c]
            vb = agg_b[key]["sums"][c]
            if agg_a[key]["bad"][c] or agg_b[key]["bad"][c]:
                diffs.append(("数値として読めないセルあり", key, c, fmt_num(va), fmt_num(vb), ""))
            elif abs(va - vb) > tol:
                diffs.append(("値のずれ", key, c, fmt_num(va), fmt_num(vb), fmt_num(vb - va)))
    return diffs


# ---------------------------------------------------------------- メイン

def main(argv=None):
    parser = argparse.ArgumentParser(
        description="2つのCSV/Excelファイルをキー列で突き合わせ、数値列のずれを出します。")
    parser.add_argument("file_a", help="ファイルA（.csv または .xlsx）")
    parser.add_argument("file_b", help="ファイルB（.csv または .xlsx）")
    parser.add_argument("--key", required=True, help="突き合わせに使う列名（例: コード）")
    parser.add_argument("--check", required=True,
                        help="検算する数値列名。複数はカンマ区切り（例: 数量,金額）")
    parser.add_argument("--tol", type=float, default=0.0,
                        help="許容誤差。この範囲内の差は「ずれ」としません（初期値 0）")
    parser.add_argument("--out", default=None, help="結果レポートのCSV出力先（任意）")
    args = parser.parse_args(argv)

    check_cols = [c.strip() for c in args.check.split(",") if c.strip()]
    if not check_cols:
        print("エラー: --check に列名がありません", file=sys.stderr)
        return 1

    try:
        headers_a, table_a = read_table(args.file_a)
        headers_b, table_b = read_table(args.file_b)
    except (OSError, ValueError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 1

    for label, headers in ((args.file_a, headers_a), (args.file_b, headers_b)):
        for col in [args.key] + check_cols:
            if col not in headers:
                print(f"エラー: {label} に列「{col}」がありません（ある列: {', '.join(headers)}）",
                      file=sys.stderr)
                return 1

    agg_a = aggregate(table_a, args.key, check_cols)
    agg_b = aggregate(table_b, args.key, check_cols)
    diffs = compare(args.file_a, agg_a, args.file_b, agg_b, check_cols, args.tol)

    # ---- 画面表示
    print("=" * 60)
    print("検算・照合 結果")
    print("=" * 60)
    print(f"ファイルA: {args.file_a}（{len(table_a)} 行 / キー {len(agg_a)} 件）")
    print(f"ファイルB: {args.file_b}（{len(table_b)} 行 / キー {len(agg_b)} 件）")
    print(f"キー列: {args.key} ／ 検算列: {', '.join(check_cols)} ／ 許容誤差: {fmt_num(args.tol)}")
    print()

    print("■ 合計の検算（ファイル全体）")
    total_rows = []
    totals_differ = False
    for c in check_cols:
        sum_a = sum(b["sums"][c] for b in agg_a.values())
        sum_b = sum(b["sums"][c] for b in agg_b.values())
        mark = "一致" if abs(sum_a - sum_b) <= args.tol else "★ずれ"
        if mark != "一致":
            totals_differ = True
        total_rows.append((c, sum_a, sum_b, sum_b - sum_a, mark))
        print(f"  {c}: A合計 {fmt_num(sum_a)} ／ B合計 {fmt_num(sum_b)} ／ 差 {fmt_num(sum_b - sum_a)} … {mark}")
    print(f"  行数: A {len(table_a)} 行 ／ B {len(table_b)} 行"
          + (" … 一致" if len(table_a) == len(table_b) else " … ★ずれ"))
    if len(table_a) != len(table_b):
        totals_differ = True
    print()

    if diffs:
        print(f"■ ずれている箇所（{len(diffs)} 件）")
        for kind, key, col, va, vb, d in diffs:
            if col:
                print(f"  [{kind}] キー={key} 列={col} : A={va} ／ B={vb}" + (f" ／ 差={d}" if d != "" else ""))
            else:
                print(f"  [{kind}] キー={key}")
    else:
        print("■ ずれている箇所はありませんでした")
    print()

    has_diff = bool(diffs) or totals_differ
    print("判定: " + ("★ ずれがあります" if has_diff else "○ すべて一致しました"))

    # ---- レポート出力
    if args.out:
        with open(args.out, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["種別", "キー", "列", "ファイルAの値", "ファイルBの値", "差（B-A）"])
            for row in diffs:
                w.writerow(row)
            for c, sum_a, sum_b, d, mark in total_rows:
                w.writerow([f"合計（{mark}）", "（全体）", c, fmt_num(sum_a), fmt_num(sum_b), fmt_num(d)])
            w.writerow(["行数", "（全体）", "", len(table_a), len(table_b), len(table_b) - len(table_a)])
        print(f"レポートを書き出しました: {args.out}")

    return 2 if has_diff else 0


if __name__ == "__main__":
    sys.exit(main())
