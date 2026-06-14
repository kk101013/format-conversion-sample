# -*- coding: utf-8 -*-
"""
受注データのフォーマット変換サンプル。

百貨店やECモールから受け取ったCSVを、物流・在庫管理システムへ取り込む
CSV形式に変換する想定のサンプルです。
"""

import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent
RAW = BASE / "raw" / "department_store_orders.csv"
OUT_DIR = BASE / "output"
OUT_CSV = OUT_DIR / "logistics_import.csv"
OUT_XLSX = OUT_DIR / "conversion_result.xlsx"
OUT_ERRORS = OUT_DIR / "error_rows.csv"
OUT_REPORT = OUT_DIR / "conversion_report.txt"

PAYMENT_MAP = {
    "クレジット": "credit_card",
    "代引き": "cash_on_delivery",
    "銀行振込": "bank_transfer",
}


def nfkc(value) -> str:
    if pd.isna(value):
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip()


def digits_only(value) -> str:
    return re.sub(r"\D", "", nfkc(value))


def normalize_date(value) -> str:
    s = nfkc(value)
    if not s:
        return ""
    dt = pd.to_datetime(s, errors="coerce")
    if pd.isna(dt):
        return ""
    return dt.strftime("%Y-%m-%d")


def validate(row: pd.Series) -> list[str]:
    errors = []
    if not row["order_id"]:
        errors.append("注文番号が空")
    if not row["order_date"]:
        errors.append("注文日が不正")
    if not row["customer_name"]:
        errors.append("購入者名が空")
    if len(row["postal_code"]) != 7:
        errors.append("郵便番号が7桁ではない")
    if not row["phone"]:
        errors.append("電話番号が空")
    if row["quantity"] <= 0:
        errors.append("数量が0以下")
    if row["unit_price"] < 0:
        errors.append("単価がマイナス")
    if not row["desired_delivery_date"]:
        errors.append("配送希望日が空または不正")
    if not row["payment_method"]:
        errors.append("支払方法が未対応")
    return errors


def main():
    if not RAW.exists():
        raise SystemExit(f"入力ファイルが見つかりません: {RAW}")

    source = pd.read_csv(RAW, dtype=str, keep_default_na=False)

    converted = pd.DataFrame({
        "order_id": source["注文番号"].map(nfkc),
        "order_date": source["注文日"].map(normalize_date),
        "customer_name": source["購入者名"].map(nfkc),
        "postal_code": source["郵便番号"].map(digits_only),
        "address": source["住所"].map(nfkc),
        "phone": source["電話番号"].map(digits_only),
        "sku": source["商品コード"].map(nfkc),
        "item_name": source["商品名"].map(nfkc),
        "quantity": pd.to_numeric(source["数量"].map(nfkc), errors="coerce").fillna(0).astype(int),
        "unit_price": pd.to_numeric(source["単価"].map(nfkc), errors="coerce").fillna(-1).astype(int),
        "desired_delivery_date": source["配送希望日"].map(normalize_date),
        "payment_method": source["支払方法"].map(lambda x: PAYMENT_MAP.get(nfkc(x), "")),
    })
    converted["line_total"] = converted["quantity"] * converted["unit_price"]

    error_messages = converted.apply(validate, axis=1)
    ok_mask = error_messages.map(len) == 0

    valid_rows = converted[ok_mask].copy()
    error_rows = converted[~ok_mask].copy()
    if not error_rows.empty:
        error_rows.insert(0, "error_reason", error_messages[~ok_mask].map("; ".join))

    OUT_DIR.mkdir(exist_ok=True)
    valid_rows.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")
    error_rows.to_csv(OUT_ERRORS, index=False, encoding="utf-8-sig")

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        valid_rows.to_excel(writer, sheet_name="import_rows", index=False)
        error_rows.to_excel(writer, sheet_name="error_rows", index=False)
        source.to_excel(writer, sheet_name="source", index=False)

    report = f"""フォーマット変換レポート
====================================
- 入力行数       : {len(source)} 行
- 変換成功行数   : {len(valid_rows)} 行
- エラー行数     : {len(error_rows)} 行
- 出力CSV        : {OUT_CSV.name}
- エラーCSV      : {OUT_ERRORS.name}
- 確認用Excel    : {OUT_XLSX.name}
"""
    OUT_REPORT.write_text(report, encoding="utf-8")
    print(report)


if __name__ == "__main__":
    main()
