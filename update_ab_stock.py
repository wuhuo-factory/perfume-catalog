#!/usr/bin/env python3
"""
Parse WMS Excel export (e.g. 12.12库存.xlsx) into stock_ab.json for all 301 A/B catalog SKUs.
Usage:
  python update_ab_stock.py 12.12库存.xlsx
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


def normalize_ab_sku(raw_val) -> str:
    s = str(raw_val or "").strip().upper()
    # Remove trailing dots/spaces (e.g. "A80." -> "A80", "A300." -> "A300")
    s = re.sub(r"[\s\.。]+$", "", s)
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

    # Pick by latest git commit timestamp (immune to Dec->Jan filename rollover), fallback to mtime & name
    def sort_key(p: Path):
        return (get_git_commit_ts(p), p.stat().st_mtime, p.name)

    return sorted(candidates, key=sort_key)[-1]


def parse_wms_excel(xlsx_path: Path) -> dict:
    xls = pd.ExcelFile(xlsx_path)
    avail_by_sku: dict[str, int] = {}
    warehouses_seen = set()
    rows_used = 0
    skipped_defective = 0

    for sheet in xls.sheet_names:
        df = pd.read_excel(xlsx_path, sheet_name=sheet)
        if df.empty:
            continue

        sku_col = find_column(df.columns, ["sku"])
        avail_col = find_column(df.columns, ["available inventory", "可用库存"])
        prop_col = find_column(df.columns, ["stock property", "库存属性"])
        wh_col = find_column(df.columns, ["warehouse", "仓库"])

        if not sku_col or not avail_col:
            continue

        for _, row in df.iterrows():
            sku = normalize_ab_sku(row.get(sku_col))
            if sku not in AB_301_SET:
                continue

            # Exclude defective (次品) stock so only sellable 正品 counts
            if prop_col is not None:
                prop_val = str(row.get(prop_col, "")).strip()
                if prop_val and ("次品" in prop_val or "defective" in prop_val.lower()):
                    skipped_defective += 1
                    continue

            raw_qty = row.get(avail_col, 0)
            try:
                qty = int(float(raw_qty)) if pd.notna(raw_qty) else 0
            except (ValueError, TypeError):
                qty = 0

            # Sum available stock across all warehouses/rows for the same SKU
            avail_by_sku[sku] = avail_by_sku.get(sku, 0) + max(0, qty)
            rows_used += 1

            if wh_col is not None and pd.notna(row.get(wh_col)):
                warehouses_seen.add(str(row.get(wh_col)).strip())

    # Safety guard: abort if no valid A/B rows were parsed
    if rows_used == 0:
        raise RuntimeError(f"No valid A/B SKU rows found in {xlsx_path}")

    # Fill all 301 catalog A/B keys (missing SKUs explicitly set to 0 -> Restocking)
    final_stock = {k: avail_by_sku.get(k, 0) for k in AB_301_KEYS}
    in_stock_count = sum(1 for v in final_stock.values() if v > 0)

    return {
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source_file": xlsx_path.name,
        "warehouses": sorted(warehouses_seen),
        "total_skus": len(final_stock),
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
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(
        f"[OK] {xlsx_path.name} -> {out_path} | "
        f"total={payload['total_skus']}, in_stock={payload['in_stock_skus']}, "
        f"restocking={payload['restocking_skus']}"
    )


if __name__ == "__main__":
    main()
