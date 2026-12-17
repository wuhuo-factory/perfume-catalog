import os
import re
import sys
import json
import time
import base64
import shutil
from io import BytesIO
import requests
import openpyxl
from openpyxl.styles.fills import Fill, PatternFill
from PIL import Image

# Handle empty <fill/> style nodes exported from Tencent Docs spreadsheets
_orig_fill_from_tree = Fill.from_tree


@classmethod
def _safe_fill_from_tree(cls, node):
    res = _orig_fill_from_tree(node)
    return res if res is not None else PatternFill()


Fill.from_tree = _safe_fill_from_tree

# ==================== Configuration (all secrets from env) ====================
def _clean_cookie_env(val):
    s = (val or "").strip()
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1].strip()
    s = re.sub(r'"\s*[\r\n]+\s*"', "", s)
    s = re.sub(r"[\r\n\t]+", " ", s).strip()
    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        s = s[1:-1].strip()
    return s


def _clean_line_env(val, default=""):
    s = re.sub(r"[\r\n\t]+", "", (val or default)).strip()
    return s.strip('"').strip("'")


GITHUB_TOKEN = _clean_line_env(os.environ.get("GITHUB_TOKEN"))
GITHUB_OWNER = "wuhuo-factory"
GITHUB_REPO = "perfume-catalog"
GITHUB_FILE_PATH = "stock.json"

# Tencent Docs export endpoints and credentials (configured via GitHub Secrets)
EXPORT_OFFICE_URL = "https://docs.qq.com/v1/export/export_office"
QUERY_PROGRESS_URL = "https://docs.qq.com/v1/export/query_progress"
TENCENT_COOKIE = _clean_cookie_env(os.environ.get("TENCENT_COOKIE"))
TENCENT_DOC_ID = _clean_line_env(os.environ.get("TENCENT_DOC_ID"))
TENCENT_REFERER_URL = _clean_line_env(os.environ.get("TENCENT_REFERER_URL"), "https://docs.qq.com/")

# Four direct US warehouses tracked both individually (WH-CA/WH-YX/WH-CJ/WH-03CA) and aggregated
DIRECT_WAREHOUSE_ROWS = ["CA", "YX", "CJ", "03CA"]

# Minimum sellable quantity required to count as in stock (< 28 treated as Restocking)
MIN_IN_STOCK_QTY = 28

# 376 real-time SKUs synced into stock.json (176 Direct + 200 Partner WH-L; WH-WEST 301 SKUs via stock_ab.json)
DIRECT_KEYS = [f"YYX-{i:02d}" if i < 100 else f"YYX-{i}" for i in range(1, 177)]
PARTNER_KEYS = [f"L-{i:03d}" for i in range(1, 201)]

# Unicode-escaped tokens for matching source workbook sheet names and SKU prefixes
TOK_PERFUME = "\u9999\u6c34"
TOK_US_WH = "\u7f8e\u4ed3"
TOK_PARTNER_TAG = "\u8001\u7f57"
TOK_PARTNER_SHEET = "\u8001\u7f57\u501f\u8d27\u5e93\u5b58"

# Runtime paths
LOCAL_XLSX_PATH = os.environ.get("LOCAL_XLSX_PATH", "inventory_source.xlsx")
LOCAL_STOCK_JSON = "stock.json"
IMAGES_OUTPUT_DIR = "images"
# ==============================================================================


def normalize_direct_key(raw_val):
    s = str(raw_val or "").strip().upper().replace(" ", "")
    m = re.match(r"^YYX-?0*(\d+)$", s)
    if not m:
        return None
    n = int(m.group(1))
    if 1 <= n <= 176:
        return f"YYX-{n:02d}" if n < 100 else f"YYX-{n}"
    return None


def normalize_partner_key(raw_val):
    s = str(raw_val or "").strip().upper().replace(" ", "")
    m = re.match(rf"^(?:{TOK_PERFUME}|L-?)0*(\d+)$", s)
    if not m:
        return None
    n = int(m.group(1))
    if 1 <= n <= 200:
        return f"L-{n:03d}"
    return None


def download_tencent_xlsx(save_path):
    """Export spreadsheet asynchronously: submit job -> poll status -> download xlsx."""
    if not TENCENT_COOKIE:
        raise RuntimeError("Missing env var TENCENT_COOKIE in GitHub Actions Secrets.")
    if not TENCENT_DOC_ID:
        raise RuntimeError("Missing env var TENCENT_DOC_ID in GitHub Actions Secrets.")

    encoded_doc_id = TENCENT_DOC_ID.replace("$", "%24")
    export_payload = (
        f"exportType=0&switches=%7B%22embedFonts%22%3Afalse%7D"
        f"&exportSource=client&docId={encoded_doc_id}&version=2"
    )

    session = requests.Session()
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "en-US,en;q=0.9",
        "content-type": "application/x-www-form-urlencoded;charset=UTF-8",
        "origin": "https://docs.qq.com",
        "referer": TENCENT_REFERER_URL,
        "user-agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36"
        ),
        "cookie": TENCENT_COOKIE,
    }

    r1 = session.post(EXPORT_OFFICE_URL, headers=headers, data=export_payload.encode("utf-8"), timeout=20)
    r1.raise_for_status()
    res1 = r1.json()
    op_id = res1.get("operationId") or (res1.get("data") or {}).get("operationId")
    if not op_id:
        raise RuntimeError(f"Export request failed (TENCENT_COOKIE may be expired): {res1}")

    file_url = None
    last_res2 = {}
    for _ in range(30):
        time.sleep(1)
        r2 = session.get(QUERY_PROGRESS_URL, headers=headers, params={"operationId": op_id}, timeout=20)
        r2.raise_for_status()
        last_res2 = r2.json()
        data2 = last_res2.get("data") if isinstance(last_res2.get("data"), dict) else last_res2
        file_url = data2.get("file_url") or data2.get("url") or data2.get("download_url")
        if file_url:
            break

    if not file_url:
        raise RuntimeError(f"Timed out waiting for export file URL. Last response: {last_res2}")

    dl_headers = {
        "user-agent": headers["user-agent"],
        "referer": "https://docs.qq.com/",
    }
    if "docs.qq.com" in file_url:
        dl_headers["cookie"] = TENCENT_COOKIE

    r3 = session.get(file_url, headers=dl_headers, timeout=60)
    r3.raise_for_status()
    if r3.content[:2] != b"PK":
        raise RuntimeError("Downloaded file is not a valid XLSX archive. Refresh TENCENT_COOKIE.")

    tmp_path = save_path + ".tmp"
    with open(tmp_path, "wb") as f:
        f.write(r3.content)
    shutil.move(tmp_path, save_path)
    print(f"[OK] Downloaded spreadsheet ({len(r3.content) // 1024} KB)")


def to_int_qty(val):
    if isinstance(val, (int, float)):
        return max(0, int(round(val)))
    if isinstance(val, str):
        s = val.strip()
        if re.match(r"^-?\d+(\.\d+)?$", s):
            return max(0, int(round(float(s))))
    return None


def parse_direct_sheet(wb, target_labels=None):
    """Parse Direct US Warehouse sheet (YYX-01..YYX-176) into aggregated totals and per-warehouse maps."""
    if target_labels is None:
        target_labels = list(DIRECT_WAREHOUSE_ROWS)
    elif isinstance(target_labels, str):
        target_labels = [target_labels]

    sheet_name = next(
        (s for s in wb.sheetnames if (TOK_PERFUME in s or TOK_US_WH in s) and TOK_PARTNER_TAG not in s),
        None,
    )
    if not sheet_name:
        print(f"[WARN] Direct warehouse sheet not found. Total sheets: {len(wb.sheetnames)}")
        return {}, {}, 0

    ws = wb[sheet_name]
    yyx_cols = {}
    label_rows_map = {lbl: [] for lbl in target_labels}

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            norm_code = normalize_direct_key(val)
            if norm_code:
                yyx_cols[c] = norm_code
            if val in label_rows_map:
                label_rows_map[val].append(r)

    if not yyx_cols:
        print("[WARN] No YYX SKU columns matched in direct warehouse sheet.")
        return {}, {}, 0

    sample_cols = sorted(yyx_cols.keys())[:5]
    parsed_total = {code: 0 for code in yyx_cols.values()}
    per_warehouse = {f"WH-{lbl}": {k: 0 for k in DIRECT_KEYS} for lbl in target_labels}
    matched_labels = []

    for lbl in target_labels:
        wh_code = f"WH-{lbl}"
        stock_row_idx = None
        for base_r in label_rows_map.get(lbl, []):
            for offset in range(0, 4):
                check_r = base_r + offset
                if check_r > ws.max_row:
                    break
                if any(to_int_qty(ws.cell(check_r, sc).value) is not None for sc in sample_cols):
                    stock_row_idx = check_r
                    break
            if stock_row_idx:
                break

        if not stock_row_idx:
            print(f"[WARN] Could not locate quantity row for warehouse '{lbl}'")
            continue

        matched_labels.append(lbl)
        for col_idx, code in yyx_cols.items():
            qty = to_int_qty(ws.cell(stock_row_idx, col_idx).value)
            clean_qty = qty if qty is not None else 0
            per_warehouse[wh_code][code] = clean_qty
            parsed_total[code] += clean_qty

    # Fill all 176 direct keys explicitly (missing entries default to 0 -> Restocking)
    result_total = {k: parsed_total.get(k, 0) for k in DIRECT_KEYS}
    in_stock = sum(1 for v in result_total.values() if v >= MIN_IN_STOCK_QTY)
    wh_summary = ", ".join(
        f"{wh}={sum(1 for v in m.values() if v >= MIN_IN_STOCK_QTY)}"
        for wh, m in per_warehouse.items()
    )
    print(
        f"[OK] Direct sheet ({'+'.join(matched_labels)}) parsed: "
        f"matched={len(parsed_total)}, total_in_stock={in_stock}/176 ({wh_summary})"
    )
    return result_total, per_warehouse, len(parsed_total)


def parse_partner_sheet(wb):
    """Parse Partner WH-L sheet (200 styles -> L-001..L-200)."""
    if TOK_PARTNER_SHEET not in wb.sheetnames:
        print("[WARN] Partner inventory sheet not found.")
        return {}, 0

    ws = wb[TOK_PARTNER_SHEET]
    parsed = {}

    for r in range(1, ws.max_row):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            l_code = normalize_partner_key(val)
            if l_code:
                qty = to_int_qty(ws.cell(r + 1, c).value)
                parsed[l_code] = qty if qty is not None else 0

    # Fill all 200 partner keys explicitly (missing entries default to 0 -> Restocking)
    result = {k: parsed.get(k, 0) for k in PARTNER_KEYS}
    in_stock = sum(1 for v in result.values() if v >= MIN_IN_STOCK_QTY)
    print(f"[OK] Partner WH-L sheet parsed: matched={len(parsed)}, in_stock={in_stock}/200")
    return result, len(parsed)


def extract_partner_images(xlsx_path, out_dir):
    """One-time helper to extract L-001.webp..L-200.webp images from source workbook."""
    os.makedirs(out_dir, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if TOK_PARTNER_SHEET not in wb.sheetnames:
        raise RuntimeError("Partner inventory sheet not found in workbook.")

    ws = wb[TOK_PARTNER_SHEET]
    model_positions = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            l_code = normalize_partner_key(val)
            if l_code:
                model_positions[(r - 1, c - 1)] = l_code

    saved_count = 0
    for img in getattr(ws, "_images", []):
        anchor = getattr(img, "anchor", None)
        if not anchor or not hasattr(anchor, "_from"):
            continue
        img_row = anchor._from.row
        img_col = anchor._from.col

        matched_code = None
        for delta in (2, 1, 3, 0):
            if (img_row - delta, img_col) in model_positions:
                matched_code = model_positions[(img_row - delta, img_col)]
                break

        if not matched_code:
            continue

        raw_bytes = img._data()
        pil_img = Image.open(BytesIO(raw_bytes))
        if pil_img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", pil_img.size, (255, 255, 255))
            if pil_img.mode == "P":
                pil_img = pil_img.convert("RGBA")
            bg.paste(pil_img, mask=pil_img.split()[-1])
            pil_img = bg
        elif pil_img.mode != "RGB":
            pil_img = pil_img.convert("RGB")

        pil_img.thumbnail((800, 800), Image.Resampling.LANCZOS)
        out_file = os.path.join(out_dir, f"{matched_code}.webp")
        pil_img.save(out_file, "WEBP", quality=84)
        saved_count += 1

    print(f"[DONE] Extracted {saved_count} images to {os.path.abspath(out_dir)}")


def push_stock_to_github(payload_str, merged_stock, warehouses_map):
    """Push stock.json via GitHub API for local runs; skip inside GitHub Actions."""
    if os.environ.get("GITHUB_ACTIONS", "").lower() == "true":
        print("[INFO] Running inside GitHub Actions; skipping direct API push.")
        return

    if not GITHUB_TOKEN:
        print("[INFO] GITHUB_TOKEN not set; saved local stock.json only.")
        return

    api_url = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/contents/{GITHUB_FILE_PATH}"
    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json",
    }

    sha = None
    r_get = requests.get(api_url, headers=headers, timeout=20)
    if r_get.status_code == 200:
        remote_info = r_get.json()
        sha = remote_info.get("sha")
        try:
            remote_content = base64.b64decode(remote_info.get("content", "")).decode("utf-8")
            remote_data = json.loads(remote_content)
            if remote_data.get("stock") == merged_stock and remote_data.get("warehouses") == warehouses_map:
                print("[INFO] Remote stock.json unchanged; skipping push.")
                return
        except Exception:
            pass
    elif r_get.status_code not in (404,):
        raise RuntimeError(f"Failed to fetch remote stock.json ({r_get.status_code}): {r_get.text}")

    body = {
        "message": f"chore: sync live stock ({time.strftime('%Y-%m-%d %H:%M:%S')})",
        "content": base64.b64encode(payload_str.encode("utf-8")).decode("ascii"),
    }
    if sha:
        body["sha"] = sha

    r_put = requests.put(api_url, headers=headers, json=body, timeout=25)
    if r_put.status_code in (200, 201):
        print("[OK] Pushed updated stock.json to GitHub via API.")
    else:
        raise RuntimeError(f"GitHub API push failed ({r_put.status_code}): {r_put.text}")


def run_sync(use_local=False):
    if not use_local:
        download_tencent_xlsx(LOCAL_XLSX_PATH)

    if not os.path.exists(LOCAL_XLSX_PATH):
        raise FileNotFoundError(f"Source workbook not found: {LOCAL_XLSX_PATH}")

    wb = openpyxl.load_workbook(LOCAL_XLSX_PATH, data_only=True)
    direct_stock, direct_warehouses, direct_matched = parse_direct_sheet(wb, target_labels=DIRECT_WAREHOUSE_ROWS)
    partner_stock, partner_matched = parse_partner_sheet(wb)

    # Per-warehouse circuit breaker: abort if either sheet failed to parse cleanly
    if direct_matched < 150 or partner_matched < 180:
        raise RuntimeError(
            f"Safety abort: direct_matched={direct_matched}/176, "
            f"partner_matched={partner_matched}/200. Keeping previous stock.json."
        )

    merged_stock = {}
    merged_stock.update(direct_stock)
    merged_stock.update(partner_stock)

    warehouses_map = {}
    for wh_code in [f"WH-{lbl}" for lbl in DIRECT_WAREHOUSE_ROWS]:
        warehouses_map[wh_code] = direct_warehouses.get(wh_code, {k: 0 for k in DIRECT_KEYS})
    warehouses_map["WH-L"] = partner_stock

    warehouse_in_stock = {
        wh_code: sum(1 for v in m.values() if v >= MIN_IN_STOCK_QTY)
        for wh_code, m in warehouses_map.items()
    }

    in_stock_skus = sum(1 for v in merged_stock.values() if v >= MIN_IN_STOCK_QTY)
    payload = {
        "updated_at": int(time.time()),
        "updated_str": time.strftime("%Y-%m-%d %H:%M:%S"),
        "direct_source": "+".join(f"WH-{lbl}" for lbl in DIRECT_WAREHOUSE_ROWS) + "+WH-L",
        "total_skus": len(merged_stock),
        "min_in_stock_qty": MIN_IN_STOCK_QTY,
        "in_stock_skus": in_stock_skus,
        "catalog_total_with_ab": len(merged_stock) + 301,
        "warehouse_in_stock": warehouse_in_stock,
        "stock": merged_stock,
        "warehouses": warehouses_map,
    }

    payload_str = json.dumps(payload, ensure_ascii=True, separators=(",", ":"))
    tmp_json = LOCAL_STOCK_JSON + ".tmp"
    with open(tmp_json, "w", encoding="utf-8") as f:
        f.write(payload_str)
    shutil.move(tmp_json, LOCAL_STOCK_JSON)
    print(
        f"[OK] Wrote {LOCAL_STOCK_JSON}: total={len(merged_stock)} "
        f"(in_stock={in_stock_skus}, by_wh={warehouse_in_stock}); "
        f"combined with WH-WEST (301) = 677 styles."
    )

    push_stock_to_github(payload_str, merged_stock, warehouses_map)


if __name__ == "__main__":
    if "--extract-images" in sys.argv:
        extract_partner_images(LOCAL_XLSX_PATH, IMAGES_OUTPUT_DIR)
    elif "--local" in sys.argv:
        run_sync(use_local=True)
    else:
        run_sync(use_local=False)
