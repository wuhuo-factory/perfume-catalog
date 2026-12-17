#!/usr/bin/env python3
"""
Parse WMS Excel export into stock_ab.json for all 301 A/B catalog SKUs.
Usage:
  python update_ab_stock.py path/to/export.xlsx
  python update_ab_stock.py                  # auto-picks most recently committed/modified .xlsx in ./ab_stock/
"""
import json
import re
import subprocess
import sys
import warnings
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd

warnings.filterwarnings("ignore")

AB_301_KEYS = [f"A{i}" for i in range(1, 291)] + [f"B{i}" for i in range(201, 212)]
AB_301_SET = set(AB_301_KEYS)

# Minimum sellable quantity required to count as in stock (< 28 treated as Restocking)
MIN_IN_STOCK_QTY = 28

# Unicode-escaped tokens for matching source WMS spreadsheet headers and status flags
TOK_AVAIL_CN = "\u53ef\u7528\u5e93\u5b58"
TOK_PROP_CN = "\u5e93\u5b58\u5c5e\u6027"
TOK_DEFECTIVE_CN = "\u6b21\u54c1"
TOK_FULLSTOP_CN = "\u3002"


def normalize_ab_sku(raw_val) -> str:
    s = str(raw_val or "").strip().upper()
    # Strip trailing dots/spaces (e.g. "A80." -> "A80", "A300." -> "A300")
    s = re.sub(rf"[\s\.{TOK_FULLSTOP_CN}]+$", "", s)
    m = re.match(r"^([AB])-?0*(\d+)$", s)
    if m:
        return f"{m.group(1)}{int(m.group(2))}"
    return s


def find_column(columns, keywords):
    for col in columns:
        c_low = str(col).strip().lower()
        if any(kw in c_low for kw in keywords):
            return col
    return None


def get_git_commit_ts(path: Path) -> int:
    try:
        res = subprocess.run(
            ["git", "log", "-1", "--format=%ct", "--", str(path)],
            capture_output=True,
            text=True,
            check=False,
        )
        out = res.stdout.strip()
        return int(out) if out.isdigit() else 0
    except Exception:
        return 0


def pick_latest_excel(folder: Path) -> Path:
    candidates = [
        p for p in folder.glob("*.xlsx")
        if not p.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"No .xlsx file found in {folder}")

    # Pick by latest git commit timestamp (immune to Dec->Jan filename rollover), fallback to mtime
    def sort_key(p: Path):
        return (get_git_commit_ts(p), p.stat().st_mtime, p.name)

    return sorted(candidates, key=sort_key)[-1]


def parse_wms_excel(xlsx_path: Path) -> dict:
    xls = pd.ExcelFile(xlsx_path)
    avail_by_sku: dict[str, int] = {}
    rows_used = 0
    skipped_defective = 0

    for sheet in xls.sheet_names:
        df = pd.read_excel(xlsx_path, sheet_name=sheet)
        if df.empty:
            continue

        sku_col = find_column(df.columns, ["sku"])
        avail_col = find_column(df.columns, ["available inventory", TOK_AVAIL_CN])
        prop_col = find_column(df.columns, ["stock property", TOK_PROP_CN])

        if not sku_col or not avail_col:
            continue

        for _, row in df.iterrows():
            sku = normalize_ab_sku(row.get(sku_col))
            if sku not in AB_301_SET:
                continue

            # Exclude defective inventory so only sellable goods count
            if prop_col is not None:
                prop_val = str(row.get(prop_col, "")).strip()
                if prop_val and (TOK_DEFECTIVE_CN in prop_val or "defective" in prop_val.lower()):
                    skipped_defective += 1
                    continue

            raw_qty = row.get(avail_col, 0)
            try:
                qty = int(float(raw_qty)) if pd.notna(raw_qty) else 0
            except (ValueError, TypeError):
                qty = 0

            # Sum available stock across all rows/warehouses for the same SKU
            avail_by_sku[sku] = avail_by_sku.get(sku, 0) + max(0, qty)
            rows_used += 1

    # Safety guard: abort if no valid A/B rows were parsed
    if rows_used == 0:
        raise RuntimeError(f"No valid A/B SKU rows found in {xlsx_path.name}")

    # Fill all 301 catalog A/B keys (missing SKUs default to 0 -> Restocking)
    final_stock = {k: avail_by_sku.get(k, 0) for k in AB_301_KEYS}
    in_stock_count = sum(1 for v in final_stock.values() if v >= MIN_IN_STOCK_QTY)

    # Keep ASCII-safe date tag if present in filename (e.g. "12.12")
    m_date = re.search(r"(\d{1,4}[.\-_]\d{1,2}(?:[.\-_]\d{1,2})?)", xlsx_path.stem)
    snapshot_tag = m_date.group(1) if m_date else "latest"

    return {
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "snapshot_tag": snapshot_tag,
        "warehouse_code": "WH-WEST",
        "total_skus": len(final_stock),
        "min_in_stock_qty": MIN_IN_STOCK_QTY,
        "in_stock_skus": in_stock_count,
        "restocking_skus": len(final_stock) - in_stock_count,
        "skipped_defective_rows": skipped_defective,
        "stock": final_stock,
    }


def main():
    if len(sys.argv) >= 2:
        xlsx_path = Path(sys.argv[1])
    else:
        xlsx_path = pick_latest_excel(Path("ab_stock"))

    out_path = Path(sys.argv[2]) if len(sys.argv) >= 3 else Path("stock_ab.json")
    payload = parse_wms_excel(xlsx_path)
    out_path.write_text(json.dumps(payload, ensure_ascii=True, indent=2) + "\n", encoding="utf-8")
    print(
        f"[OK] Generated {out_path} (snapshot={payload['snapshot_tag']}) | "
        f"total={payload['total_skus']}, in_stock={payload['in_stock_skus']}, "
        f"restocking={payload['restocking_skus']}"
    )


if __name__ == "__main__":
    main()
