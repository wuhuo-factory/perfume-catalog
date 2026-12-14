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

# ==================== 配置区 ====================
GITHUB_TOKEN = os.environ.get("PERSONAL_GITHUB_TOKEN", "")
GITHUB_OWNER = "wuhuo-factory"
GITHUB_REPO = "perfume-catalog"
GITHUB_FILE_PATH = "stock.json"

EXPORT_OFFICE_URL = "https://docs.qq.com/v1/export/export_office"
QUERY_PROGRESS_URL = "https://docs.qq.com/v1/export/query_progress"
REFERER_URL = "https://docs.qq.com/sheet/DZnB3U0VaQmRUbGds?tab=3hhj32&_t=1796975819389&nlc=1"
EXPORT_PAYLOAD = "exportType=0&switches=%7B%22embedFonts%22%3Afalse%7D&exportSource=client&docId=300000000%24fpwSEZBdTlgl&version=2"

_raw_cookie = os.environ.get("TENCENT_COOKIE", "")
TENCENT_COOKIE = "".join(
    line.strip().strip('"').strip("'") for line in _raw_cookie.splitlines()
).replace("\r", "").replace("\n", "").strip()

DIRECT_WAREHOUSE_ROWS = ["CA", "YX", "CJ", "03CA"]
LOCAL_XLSX_PATH = "收购阿里共享表格.xlsx"
LOCAL_STOCK_JSON = "stock.json"
IMAGES_OUTPUT_DIR = "images"
# ================================================


def download_tencent_xlsx(save_path):
    """三步异步导出腾讯文档：提交任务 -> 轮询进度 -> 下载 xlsx"""
    if not TENCENT_COOKIE:
        raise RuntimeError("环境变量 TENCENT_COOKIE 为空，请在 GitHub Secrets 中配置")

    session = requests.Session()
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "zh-CN,zh;q=0.9",
        "content-type": "application/x-www-form-urlencoded;charset=UTF-8",
        "origin": "https://docs.qq.com",
        "referer": REFERER_URL,
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36",
        "cookie": TENCENT_COOKIE,
    }

    r1 = session.post(EXPORT_OFFICE_URL, headers=headers, data=EXPORT_PAYLOAD.encode("utf-8"), timeout=20)
    r1.raise_for_status()
    res1 = r1.json()
    op_id = res1.get("operationId") or (res1.get("data") or {}).get("operationId")
    if not op_id:
        raise RuntimeError(f"提交导出任务失败（可能是 Cookie 过期），接口返回: {res1}")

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
        raise RuntimeError("下载到的文件不是有效的 Excel 格式，请检查 Cookie 是否过期")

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
        target_labels = ["CA", "YX", "CJ", "03CA"]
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


def push_stock_to_github(payload_str, merged_stock):
    """本地运行且配置了 PERSONAL_GITHUB_TOKEN 时通过 API 推送；Actions 模式下跳过（由 workflow git push）"""
    if os.environ.get("GITHUB_ACTIONS") == "true":
        return
    if not GITHUB_TOKEN:
        print("[INFO] 未设置 PERSONAL_GITHUB_TOKEN，仅在本地生成 stock.json")
        return

    api_url = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/contents/{GITHUB_FILE_PATH}"
    headers = {
        "Authorization": f"token {GITHUB_TOKEN.strip()}",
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
    elif r_get.status_code != 404:
        raise RuntimeError(f"读取 GitHub stock.json 失败 ({r_get.status_code}): {r_get.text}")

    body = {
        "message": f"chore: sync live stock ({time.strftime('%Y-%m-%d %H:%M:%S')})",
        "content": base64.b64encode(payload_str.encode("utf-8")).decode("ascii"),
    }
    if sha:
        body["sha"] = sha

    r_put = requests.put(api_url, headers=headers, json=body, timeout=25)
    if r_put.status_code in (200, 201):
        print("[OK] 已直接通过接口将最新 stock.json 更新到 GitHub！")
    else:
        raise RuntimeError(f"推送 GitHub 失败 ({r_put.status_code}): {r_put.text}")


def run_sync(use_local=False):
    if not use_local:
        download_tencent_xlsx(LOCAL_XLSX_PATH)

    if not os.path.exists(LOCAL_XLSX_PATH):
        raise FileNotFoundError(f"找不到本地表格文件: {LOCAL_XLSX_PATH}")

    wb = openpyxl.load_workbook(LOCAL_XLSX_PATH, data_only=True)
    direct_stock = parse_direct_sheet(wb, target_labels=DIRECT_WAREHOUSE_ROWS)
    laoluo_stock = parse_laoluo_sheet(wb)

    merged_stock = {}
    merged_stock.update(direct_stock)
    merged_stock.update(laoluo_stock)

    if len(merged_stock) < 300:
        raise RuntimeError(f"安全熔断：仅解析出 {len(merged_stock)} 款（预期约 376 款），已保留线上旧版 stock.json！")

    # 如果 stock.json 已存在且库存数字完全没变，保留原时间戳避免产生无意义的 Git 提交
    if os.path.exists(LOCAL_STOCK_JSON):
        try:
            with open(LOCAL_STOCK_JSON, "r", encoding="utf-8") as f:
                old_data = json.load(f)
            if old_data.get("stock") == merged_stock:
                print("[INFO] 376 款库存数据与线上完全一致，无需重复提交")
                return
        except Exception:
            pass

    payload = {
        "updated_at": int(time.time()),
        "updated_str": time.strftime("%Y-%m-%d %H:%M:%S"),
        "direct_source": "+".join(DIRECT_WAREHOUSE_ROWS),
        "total_skus": len(merged_stock),
        "stock": merged_stock
    }

    payload_str = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    tmp_json = LOCAL_STOCK_JSON + ".tmp"
    with open(tmp_json, "w", encoding="utf-8") as f:
        f.write(payload_str)
    shutil.move(tmp_json, LOCAL_STOCK_JSON)
    print(f"[OK] 本地已生成 {LOCAL_STOCK_JSON}（共 {len(merged_stock)} 款）")

    push_stock_to_github(payload_str, merged_stock)


if __name__ == "__main__":
    run_sync(use_local=("--local" in sys.argv))
