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

# 兼容腾讯文档导出 Excel 中的空 <fill/> 样式标签
_orig_fill_from_tree = Fill.from_tree
@classmethod
def _safe_fill_from_tree(cls, node):
    res = _orig_fill_from_tree(node)
    return res if res is not None else PatternFill()
Fill.from_tree = _safe_fill_from_tree

# ==================== 配置区（全部敏感凭据均从环境变量读取） ====================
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

# 腾讯文档接口与加密凭据（需在 GitHub Repository Secrets 中配置）
EXPORT_OFFICE_URL = "https://docs.qq.com/v1/export/export_office"
QUERY_PROGRESS_URL = "https://docs.qq.com/v1/export/query_progress"
TENCENT_COOKIE = _clean_cookie_env(os.environ.get("TENCENT_COOKIE"))
TENCENT_DOC_ID = _clean_line_env(os.environ.get("TENCENT_DOC_ID"))
TENCENT_REFERER_URL = _clean_line_env(os.environ.get("TENCENT_REFERER_URL"), "https://docs.qq.com/")

# 直营表合并计算这四个仓库的可售库存
DIRECT_WAREHOUSE_ROWS = ["CA", "YX", "CJ", "03CA"]

# 运行期临时文件（无需提交到仓库）
LOCAL_XLSX_PATH = os.environ.get("LOCAL_XLSX_PATH", "inventory_source.xlsx")
LOCAL_STOCK_JSON = "stock.json"
IMAGES_OUTPUT_DIR = "images"

# XB库存 精确映射表（XB编号 -> 网站款号）
XB_TO_SITE_SKU = {
    "XB1": "YYX-22",
    "XB2": "YYX-58",
    "XB3": "A3",
    "XB4": "L-049",
    "XB5": "YYX-65",
    "XB6": "YYX-23",
    "XB7": "YYX-47",
    "XB9": "YYX-51",
    "XB12": "YYX-61",
    "XB15": "YYX-45",
    "XB18": "YYX-39",
    "XB19": "YYX-67",
    "XB20": "YYX-27",
    "XB21": "YYX-161",
    "XB22": "YYX-29",
    "XB23": "YYX-40",
    "XB26": "YYX-24",
    "XB27": "YYX-138",
    "XB29": "YYX-50",
    "XB30": "YYX-07",
    "XB31": "YYX-52",
    "XB32": "YYX-144",
    "XB33": "YYX-18",
    "XB35": "A35",
    "XB36": "YYX-38",
    "XB39": "YYX-13",
    "XB40": "YYX-43",
    "XB42": "YYX-34",
    "XB43": "YYX-142",
    "XB44": "YYX-36",
    "XB46": "YYX-37",
    "XB47": "YYX-42",
    "XB49": "YYX-108",
    "XB50": "YYX-176",
    "XB51": "A51",
    "XB52": "YYX-135",
    "XB53": "YYX-44",
    "XB54": "YYX-169",
    "XB55": "L-117",
    "XB56": "YYX-54",
    "XB57": "A251",
    "XB58": "YYX-96",
    "XB59": "YYX-48",
    "XB60": "YYX-66",
    "XB62": "YYX-127",
    "XB65": "A65",
    "XB66": "YYX-68",
    "XB68": "YYX-33",
    "XB69": "YYX-137",
    "XB71": "YYX-78",
    "XB72": "YYX-69",
    "XB73": "YYX-73",
    "XB74": "YYX-115",
    "XB75": "YYX-128",
    "XB76": "YYX-129",
    "XB79": "YYX-25",
    "XB80": "L-139",
    "XB81": "YYX-136",
    "XB82": "YYX-79",
    "XB83": "YYX-53",
    "XB84": "YYX-41",
    "XB85": "YYX-31",
    "XB86": "YYX-111",
    "XB87": "L-085",
    "XB88": "YYX-107",
    "XB90": "YYX-28",
    "XB91": "A91",
    "XB93": "L-062",
    "XB95": "YYX-131",
    "XB96": "YYX-70",
    "XB98": "YYX-117",
    "XB100": "YYX-19",
    "XB101": "YYX-132",
    "XB104": "L-016",
    "XB105": "YYX-145",
    "XB106": "L-004",
    "XB107": "A107",
    "XB110": "YYX-99",
    "XB113": "A113",
    "XB114": "YYX-133",
    "XB115": "YYX-85",
    "XB118": "YYX-149",
    "XB120": "YYX-134",
    "XB121": "A121",
    "XB122": "L-104",
    "XB127": "YYX-165",
    "XB128": "YYX-04",
    "XB129": "YYX-77",
    "XB131": "A131",
    "XB132": "YYX-20",
    "XB133": "YYX-81",
    "XB137": "YYX-119",
    "XB139": "L-174",
    "XB140": "YYX-84",
    "XB141": "YYX-103",
    "XB143": "L-050",
    "XB144": "A144",
    "XB145": "A145",
    "XB147": "YYX-143",
    "XB149": "YYX-71",
    "XB150": "YYX-120",
    "XB151": "YYX-109",
    "XB152": "A152",
    "XB153": "A153",
    "XB154": "L-092",
    "XB156": "A156",
    "XB157": "YYX-98",
    "XB158": "YYX-166",
    "XB159": "L-166",
    "XB160": "A160",
    "XB161": "L-103",
    "XB163": "A164",
    "XB165": "A159",
    "XB166": "YYX-148",
    "XB167": "A167",
    "XB168": "YYX-74",
    "XB170": "A170",
    "XB176": "L-164",
    "XB178": "YYX-150",
    "XB179": "A179",
    "XB180": "YYX-147",
    "XB182": "L-099",
    "XB183": "A183",
    "XB184": "A184",
    "XB185": "A185",
    "XB186": "A186",
    "XB188": "YYX-122",
    "XB189": "A189",
    "XB192": "YYX-101",
    "XB197": "YYX-114",
    "XB198": "L-179",
    "XB199": "A199",
    "XB200": "L-157",
    "XB202": "YYX-100",
    "XB206": "A206",
    "XB209": "A209",
    "XB212": "A212",
    "XB213": "A213",
    "XB214": "L-184",
    "XB217": "A217",
    "XB219": "A219",
    "XB222": "A222",
    "XB225": "A225",
    "XB236": "A236",
    "XB238": "A238",
    "XB239": "L-149",
    "XBB206": "L-115",
    "XBB207": "YYX-152",
}

# 网站新增的 99 个 A / B 专属款号（默认库存初始化为 0，确保缺货款显示 2–3 周到货提示）
ALL_SITE_AB_SKUS = [
    "A3", "A20", "A25", "A28", "A35", "A51", "A65", "A77", "A91", "A94",
    "A107", "A112", "A113", "A116", "A121", "A124", "A128", "A130", "A131", "A134",
    "A136", "A142", "A144", "A145", "A152", "A153", "A156", "A159", "A160", "A162",
    "A164", "A167", "A170", "A171", "A172", "A173", "A174", "A177", "A179", "A181",
    "A183", "A184", "A185", "A186", "A187", "A189", "A190", "A191", "A193", "A195",
    "A196", "A198", "A199", "A201", "A204", "A205", "A206", "A209", "A210", "A212",
    "A213", "A217", "A218", "A219", "A221", "A222", "A223", "A224", "A225", "A226",
    "A228", "A232", "A233", "A234", "A236", "A238", "A242", "A243", "A246", "A247",
    "A248", "A249", "A251", "A253", "A255", "A256", "A257", "A260", "A261", "A264",
    "A266", "A267", "A268", "A270",
    "B203", "B204", "B205", "B208", "B211",
]
# ==============================================================================


def download_tencent_xlsx(save_path):
    """三步异步导出腾讯文档：提交任务 -> 轮询进度 -> 下载 xlsx"""
    if not TENCENT_COOKIE:
        raise RuntimeError("缺少环境变量 TENCENT_COOKIE，请在 GitHub 仓库 Settings -> Secrets and variables -> Actions 中配置")
    if not TENCENT_DOC_ID:
        raise RuntimeError("缺少环境变量 TENCENT_DOC_ID，请在 GitHub 仓库 Settings -> Secrets and variables -> Actions 中配置")

    encoded_doc_id = TENCENT_DOC_ID.replace("$", "%24")
    export_payload = (
        f"exportType=0&switches=%7B%22embedFonts%22%3Afalse%7D"
        f"&exportSource=client&docId={encoded_doc_id}&version=2"
    )

    session = requests.Session()
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "zh-CN,zh;q=0.9",
        "content-type": "application/x-www-form-urlencoded;charset=UTF-8",
        "origin": "https://docs.qq.com",
        "referer": TENCENT_REFERER_URL,
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36",
        "cookie": TENCENT_COOKIE,
    }

    r1 = session.post(EXPORT_OFFICE_URL, headers=headers, data=export_payload.encode("utf-8"), timeout=20)
    r1.raise_for_status()
    res1 = r1.json()
    op_id = res1.get("operationId") or (res1.get("data") or {}).get("operationId")
    if not op_id:
        raise RuntimeError(f"提交导出任务失败（可能是 TENCENT_COOKIE 已过期），接口返回: {res1}")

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
        raise RuntimeError(f"等待表格生成超时，最后一次进度返回: {last_res2}")

    dl_headers = {
        "user-agent": headers["user-agent"],
        "referer": "https://docs.qq.com/",
    }
    if "docs.qq.com" in file_url:
        dl_headers["cookie"] = TENCENT_COOKIE

    r3 = session.get(file_url, headers=dl_headers, timeout=60)
    r3.raise_for_status()
    if r3.content[:2] != b"PK":
        raise RuntimeError("下载到的文件不是有效的 Excel 格式，请更新 Secrets 中的 TENCENT_COOKIE")

    tmp_path = save_path + ".tmp"
    with open(tmp_path, "wb") as f:
        f.write(r3.content)
    shutil.move(tmp_path, save_path)
    print(f"[OK] 表格下载成功 ({len(r3.content) // 1024} KB)")


def to_int_qty(val):
    if isinstance(val, (int, float)):
        return max(0, int(round(val)))
    if isinstance(val, str):
        s = val.strip()
        if re.match(r"^-?\d+(\.\d+)?$", s):
            return max(0, int(round(float(s))))
    return None


def parse_direct_sheet(wb, target_labels=None):
    """解析直营香水库存表 (YYX-01 ~ YYX-176)，支持多仓库存自动相加"""
    if target_labels is None:
        target_labels = ["CA", "YX", "CJ"]
    elif isinstance(target_labels, str):
        target_labels = [target_labels]

    sheet_name = next(
        (s for s in wb.sheetnames if ("香水" in s or "美仓" in s) and "老罗" not in s),
        None
    )
    if not sheet_name:
        print(f"[WARN] 未找到直营香水库存 Sheet，现有标签: {wb.sheetnames}")
        return {}

    ws = wb[sheet_name]
    yyx_cols = {}
    label_rows_map = {lbl: [] for lbl in target_labels}

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            if re.match(r"^YYX-\d+$", val, re.I):
                yyx_cols[c] = val.upper()
            if val in label_rows_map:
                label_rows_map[val].append(r)

    if not yyx_cols:
        print("[WARN] 直营表未匹配到 YYX 列")
        return {}

    sample_cols = sorted(yyx_cols.keys())[:5]
    result = {code: 0 for code in yyx_cols.values()}
    matched_labels = []

    for lbl in target_labels:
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
            print(f"[WARN] 无法定位 '{lbl}' 对应的库存数字行")
            continue

        matched_labels.append(lbl)
        for col_idx, code in yyx_cols.items():
            qty = to_int_qty(ws.cell(stock_row_idx, col_idx).value)
            result[code] += (qty if qty is not None else 0)

    print(f"[OK] 直营表 ({sheet_name} -> {'+'.join(matched_labels)}) 解析完成: {len(result)} 款")
    return result


def parse_laoluo_sheet(wb):
    """解析老罗借货库存表 (香水001~香水200 -> L-001~L-200)"""
    if "老罗借货库存" not in wb.sheetnames:
        print("[WARN] 未找到 '老罗借货库存' Sheet")
        return {}

    ws = wb["老罗借货库存"]
    result = {}

    for r in range(1, ws.max_row):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            m = re.match(r"^香水(\d{3})$", val)
            if m:
                l_code = f"L-{m.group(1)}"
                qty = to_int_qty(ws.cell(r + 1, c).value)
                result[l_code] = qty if qty is not None else 0

    print(f"[OK] 老罗仓表解析完成: {len(result)} 款")
    return result


def parse_xb_sheet(wb):
    """解析 XB库存 表（A列 SKU -> 映射至网站款号，C列 Available Inventory/可用库存）"""
    default_zeros = {sku: 0 for sku in ALL_SITE_AB_SKUS}
    sheet_name = next((s for s in wb.sheetnames if s.strip() == "XB库存"), None)
    if not sheet_name:
        sheet_name = next((s for s in wb.sheetnames if "XB库存" in s), None)
    if not sheet_name:
        print("[WARN] 未找到 'XB库存' Sheet，跳过 XB 合并")
        return {}, default_zeros

    ws = wb[sheet_name]
    xb_stock = {}
    matched_rows = 0
    ab_set = set(ALL_SITE_AB_SKUS)

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        xb_code = str(row[0]).strip().upper()
        site_sku = XB_TO_SITE_SKU.get(xb_code) or (xb_code if xb_code in ab_set else None)
        if not site_sku:
            continue
        raw_qty = row[2] if len(row) > 2 else None
        qty = to_int_qty(raw_qty)
        xb_stock[site_sku] = xb_stock.get(site_sku, 0) + (qty if qty is not None else 0)
        matched_rows += 1

    in_stock_count = sum(1 for v in xb_stock.values() if v > 0)
    print(f"[OK] XB库存表 ({sheet_name}) 解析完成: 匹配 {matched_rows} 行 -> 归入 {len(xb_stock)} 个网站款号（其中有货 {in_stock_count} 款）")
    return xb_stock, default_zeros


def extract_laoluo_images(xlsx_path, out_dir):
    """一次性提取老罗借货库存表中的 200 张香水图并转为 L-001.webp ~ L-200.webp"""
    os.makedirs(out_dir, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if "老罗借货库存" not in wb.sheetnames:
        raise RuntimeError("表格中未找到 '老罗借货库存' Sheet")

    ws = wb["老罗借货库存"]
    model_positions = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip()
            m = re.match(r"^香水(\d{3})$", val)
            if m:
                model_positions[(r - 1, c - 1)] = f"L-{m.group(1)}"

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

    print(f"[DONE] 图片提取完成，共导出 {saved_count} 张图片至 {os.path.abspath(out_dir)}")


def push_stock_to_github(payload_str, merged_stock):
    """通过 GitHub API 更新仓库里的 stock.json"""
    if not GITHUB_TOKEN:
        print("[WARN] 未检测到 GITHUB_TOKEN 环境变量，已生成本地 stock.json，跳过 API 推送")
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
            if remote_data.get("stock") == merged_stock:
                print("[INFO] 线上库存无变化，跳过推送")
                return
        except Exception:
            pass
    elif r_get.status_code not in (404,):
        raise RuntimeError(f"读取 GitHub stock.json 失败 ({r_get.status_code}): {r_get.text}")

    body = {
        "message": f"chore: sync live stock ({time.strftime('%Y-%m-%d %H:%M:%S')})",
        "content": base64.b64encode(payload_str.encode("utf-8")).decode("ascii"),
    }
    if sha:
        body["sha"] = sha

    r_put = requests.put(api_url, headers=headers, json=body, timeout=25)
    if r_put.status_code in (200, 201):
        print("[OK] 已通过接口将最新 stock.json 更新到 GitHub！")
    else:
        raise RuntimeError(f"推送 GitHub 失败 ({r_put.status_code}): {r_put.text}")


def run_sync(use_local=False):
    if not use_local:
        download_tencent_xlsx(LOCAL_XLSX_PATH)

    if not os.path.exists(LOCAL_XLSX_PATH):
        raise FileNotFoundError(f"找不到表格文件: {LOCAL_XLSX_PATH}")

    wb = openpyxl.load_workbook(LOCAL_XLSX_PATH, data_only=True)
    direct_stock = parse_direct_sheet(wb, target_labels=DIRECT_WAREHOUSE_ROWS)
    laoluo_stock = parse_laoluo_sheet(wb)
    xb_stock, xb_default_zeros = parse_xb_sheet(wb)

    merged_stock = {}
    merged_stock.update(xb_default_zeros)
    merged_stock.update(direct_stock)
    merged_stock.update(laoluo_stock)
    for sku, qty in xb_stock.items():
        merged_stock[sku] = merged_stock.get(sku, 0) + qty

    if len(merged_stock) < 300:
        raise RuntimeError(f"安全熔断：仅解析出 {len(merged_stock)} 款（预期约 475 款），已保留线上旧版 stock.json！")

    payload = {
        "updated_at": int(time.time()),
        "updated_str": time.strftime("%Y-%m-%d %H:%M:%S"),
        "direct_source": f"{'+'.join(DIRECT_WAREHOUSE_ROWS)}+L+XB",
        "total_skus": len(merged_stock),
        "stock": merged_stock
    }

    payload_str = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    tmp_json = LOCAL_STOCK_JSON + ".tmp"
    with open(tmp_json, "w", encoding="utf-8") as f:
        f.write(payload_str)
    shutil.move(tmp_json, LOCAL_STOCK_JSON)
    print(f"[OK] 已生成 {LOCAL_STOCK_JSON}（共 {len(merged_stock)} 款）")

    push_stock_to_github(payload_str, merged_stock)


if __name__ == "__main__":
    if "--extract-images" in sys.argv:
        extract_laoluo_images(LOCAL_XLSX_PATH, IMAGES_OUTPUT_DIR)
    elif "--local" in sys.argv:
        run_sync(use_local=True)
    else:
        run_sync(use_local=False)
