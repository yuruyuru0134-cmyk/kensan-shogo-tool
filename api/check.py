# -*- coding: utf-8 -*-
"""
検算・照合ツールの Web API（Vercel Python サーバーレス関数）。

JSON を受け取り、リポジトリ直下の kensan.py の読み込み・集計・比較の
関数をそのまま使って照合し、結果を JSON で返します。

受け取る JSON:
    file_a_name, file_a_b64, file_b_name, file_b_b64,
    key（キー列名）, check（検算列名・カンマ区切り）, tol（許容誤差）,
    transpose_a / transpose_b（真偽。縦持ちファイルのとき true）

返す JSON:
    totals: [{column, a, b, diff, match}], rows_a, rows_b, rows_match,
    diffs:  [{type, key, column, a, b, diff}],
    verdict: "すべて一致しました" / "ずれがあります", has_diff
エラー時は {"error": "理由"} を返します。
"""

import base64
import json
import os
import sys
import tempfile
from http.server import BaseHTTPRequestHandler

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import kensan  # noqa: E402


def _write_temp(name, b64):
    suffix = os.path.splitext(name or "")[1].lower()
    if suffix not in (".csv", ".xlsx", ".xlsm"):
        raise ValueError(f"{name}: 対応していないファイル形式です（.csv か .xlsx を指定してください）")
    try:
        data = base64.b64decode(b64, validate=True)
    except Exception:
        raise ValueError(f"{name}: ファイルのデータ（base64）を読み取れませんでした")
    fd, path = tempfile.mkstemp(suffix=suffix)
    with os.fdopen(fd, "wb") as f:
        f.write(data)
    return path


def run_check(payload):
    """照合を実行して結果 dict を返す。入力が不正なら ValueError。"""
    key_col = str(payload.get("key") or "").strip()
    check_raw = str(payload.get("check") or "")
    check_cols = [c.strip() for c in check_raw.split(",") if c.strip()]
    try:
        tol = float(payload.get("tol") or 0)
    except (TypeError, ValueError):
        raise ValueError("許容誤差は数値で入力してください")
    if not key_col:
        raise ValueError("キー列名が指定されていません")
    if not check_cols:
        raise ValueError("検算列名が指定されていません")

    path_a = path_b = None
    try:
        path_a = _write_temp(payload.get("file_a_name"), payload.get("file_a_b64") or "")
        path_b = _write_temp(payload.get("file_b_name"), payload.get("file_b_b64") or "")
        headers_a, table_a = kensan.read_table(path_a, transpose=bool(payload.get("transpose_a")))
        headers_b, table_b = kensan.read_table(path_b, transpose=bool(payload.get("transpose_b")))
    finally:
        for p in (path_a, path_b):
            if p and os.path.exists(p):
                os.unlink(p)

    for label, headers in (("ファイルA", headers_a), ("ファイルB", headers_b)):
        for col in [key_col] + check_cols:
            if col not in headers:
                raise ValueError(f"{label} に列「{col}」がありません（ある列: {', '.join(headers)}）")

    agg_a = kensan.aggregate(table_a, key_col, check_cols)
    agg_b = kensan.aggregate(table_b, key_col, check_cols)
    raw_diffs = kensan.compare("A", agg_a, "B", agg_b, check_cols, tol)

    totals = []
    totals_differ = False
    for c in check_cols:
        sum_a = sum(b["sums"][c] for b in agg_a.values())
        sum_b = sum(b["sums"][c] for b in agg_b.values())
        match = abs(sum_a - sum_b) <= tol
        if not match:
            totals_differ = True
        totals.append({
            "column": c,
            "a": kensan.fmt_num(sum_a),
            "b": kensan.fmt_num(sum_b),
            "diff": kensan.fmt_num(sum_b - sum_a),
            "match": match,
        })

    rows_match = len(table_a) == len(table_b)
    has_diff = bool(raw_diffs) or totals_differ or not rows_match

    return {
        "totals": totals,
        "rows_a": len(table_a),
        "rows_b": len(table_b),
        "rows_match": rows_match,
        "diffs": [
            {"type": kind, "key": key, "column": col, "a": va, "b": vb, "diff": d}
            for kind, key, col, va, vb, d in raw_diffs
        ],
        "verdict": "ずれがあります" if has_diff else "すべて一致しました",
        "has_diff": has_diff,
    }


class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
            payload = json.loads(self.rfile.read(length) or b"{}")
            result = run_check(payload)
            status = 200
        except ValueError as e:
            result, status = {"error": str(e)}, 400
        except Exception as e:  # 想定外も理由を JSON で返す
            result, status = {"error": f"処理中にエラーが発生しました: {e}"}, 500
        body = json.dumps(result, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        pass
