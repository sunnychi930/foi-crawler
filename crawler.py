import sys
import os
import io
import json
import re
import time
from datetime import datetime
import gspread
from google.oauth2.service_account import Credentials
from pypdf import PdfReader
from playwright.sync_api import sync_playwright

# ================= 設定區 =================
SHEET_URL = "https://docs.google.com/spreadsheets/d/1pfQieg0RVackMRtOOf_T12SESEN3PuhguVrb372C7xo/edit"
WORKSHEET_NAME = "評議資料庫"
QUEUE_WORKSHEET_NAME = "爬蟲任務"
CONFIG_WORKSHEET_NAME = "系統設定"
MAX_PAGES_PER_KEYWORD = 5

KEYWORD_CATEGORIES = {
    "醫療與手術": [
        "門診手術", "手術定義", "227", "3343", "處置", "麻醉",
        "必要性醫療", "達文西", "玻尿酸", "PRP", "標靶藥物", "自費醫材",
        "住院必要性", "日間住院", "精神疾病", "急診留觀"
    ],
    "意外險認定": [
        "主力近因", "意外傷害", "外來突發", "疾病誘發",
        "椎間盤突出", "骨折", "肌腱斷裂", "熱衰竭", "中暑", "溺水", "車禍",
        "失能等級", "失能扶助", "神經障害", "關節活動度"
    ],
    "核保與帶病": [
        "告知義務", "書面詢問", "健康告知", "要保書",
        "既往症", "已在疾病", "投保前", "病歷", "體況",
        "等待期", "二年", "除斥期間", "復效"
    ],
    "招攬與契約": [
        "不當招攬", "業務員", "誤導", "未親晤親簽", "代簽名",
        "投資型", "宣告利率", "解約金", "虧損", "風險承受度",
        "停效", "催告", "寬限期", "地址變更"
    ]
}
ALL_KEYWORDS = [kw for kws in KEYWORD_CATEGORIES.values() for kw in kws]
# ==========================================

def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    key_json_str = os.environ.get("GOOGLE_KEY_JSON", "")
    if key_json_str:
        info = json.loads(key_json_str)
        creds = Credentials.from_service_account_info(info, scopes=scopes)
    else:
        creds = Credentials.from_service_account_file("google_key.json", scopes=scopes)
    return gspread.authorize(creds)

def get_or_create_config_sheet(ss):
    try:
        return ss.worksheet(CONFIG_WORKSHEET_NAME)
    except Exception:
        cfg = ss.add_worksheet(title=CONFIG_WORKSHEET_NAME, rows=50, cols=3)
        cfg.append_row(["參數名稱", "數值", "自訂關鍵字清單"])
        cfg.append_row(["next_index", "0", ""])
        return cfg

def load_cloud_progress(ss):
    cfg = get_or_create_config_sheet(ss)
    rows = cfg.get_all_values()
    next_idx = 0
    custom_kws = []
    if len(rows) > 1:
        try:
            next_idx = int(rows[1][1] or 0)
        except Exception:
            next_idx = 0
        raw_custom = rows[1][2] if len(rows[1]) > 2 else ""
        if raw_custom:
            custom_kws = [k.strip() for k in raw_custom.split(",") if k.strip()]
    return cfg, next_idx, custom_kws

def save_cloud_progress(cfg, next_idx, custom_kws):
    total_len = len(ALL_KEYWORDS) + len(custom_kws)
    safe_idx = next_idx % total_len if total_len > 0 else 0
    cfg.update(values=[[str(safe_idx), ",".join(custom_kws)]], range_name="B2:C2")

def register_custom_keyword_cloud(ss, new_kw):
    cfg, next_idx, custom_kws = load_cloud_progress(ss)
    kw_clean = new_kw.strip()
    if kw_clean and kw_clean not in ALL_KEYWORDS and kw_clean not in custom_kws:
        custom_kws.append(kw_clean)
        save_cloud_progress(cfg, next_idx, custom_kws)
        print(f"📌 已將新關鍵字「{kw_clean}」永久加入雲端定期追蹤清單")

def parse_year_range(year_str):
    if not year_str:
        return "113", "115"
    nums = re.findall(r'\d{2,3}', year_str)
    if len(nums) >= 2:
        return nums[0], nums[1]
    elif len(nums) == 1:
        return nums[0], ""
    return "113", "115"

def get_category_name(keyword):
    for cat, kws in KEYWORD_CATEGORIES.items():
        if keyword in kws:
            return cat
    return "自訂查詢"

def parse_pdf_bytes(pdf_bytes):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    return "\n".join([p.extract_text() or "" for p in reader.pages]).strip()

def extract_pdf_fast(context, page, link):
    full_text = ""
    pdf_url = ""
    try:
        href = link.get_attribute("href") or ""
        if href and not href.startswith("javascript:") and not href.startswith("#"):
            pdf_url = href if href.startswith("http") else f"https://ods.foi.org.tw/{href.lstrip('/')}"
            response = context.request.get(pdf_url, timeout=15000)
            if response.status == 200 and b"%PDF" in response.body()[:20]:
                return pdf_url, parse_pdf_bytes(response.body())

        # 雙軌監聽：同時捕捉「直接下載」或「新分頁開啟 PDF」
        downloaded_files = []
        new_pages = []
        page.on("download", lambda d: downloaded_files.append(d))
        context.on("page", lambda p: new_pages.append(p))

        link.click(force=True)
        for _ in range(20):
            if downloaded_files or new_pages:
                break
            time.sleep(0.5)

        if downloaded_files:
            dl = downloaded_files[0]
            pdf_url = dl.url or "https://ods.foi.org.tw/"
            temp_path = dl.path()
            if temp_path and os.path.exists(temp_path):
                with open(temp_path, "rb") as f:
                    full_text = parse_pdf_bytes(f.read())
        elif new_pages:
            np = new_pages[0]
            np.wait_for_load_state("domcontentloaded", timeout=10000)
            pdf_url = np.url
            if pdf_url and pdf_url.startswith("http"):
                resp = context.request.get(pdf_url, timeout=15000)
                if resp.status == 200 and b"%PDF" in resp.body()[:20]:
                    full_text = parse_pdf_bytes(resp.body())
            np.close()
    except Exception as e:
        print(f"    ⚠️ 擷取 PDF 略過: {e}")
    return pdf_url or "https://ods.foi.org.tw/", full_text

def scrape_and_push_to_sheets(ss, keyword, start_year="113", end_year="115"):
    sheet = ss.worksheet(WORKSHEET_NAME)
    all_rows = sheet.get_all_values()

    case_map = {}
    for idx, r in enumerate(all_rows[1:], start=2):
        c_no = str(r[2]).strip() if len(r) > 2 else ""
        e_text = str(r[4]).strip() if len(r) > 4 else ""
        if c_no:
            case_map[c_no] = {"row_idx": idx, "has_text": bool(e_text)}

    category_name = get_category_name(keyword)
    target_url = "https://ods.foi.org.tw/"
    print(f"開始雲端抓取【{category_name}】關鍵字：「{keyword}」（民國 {start_year}~{end_year} 年）...")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()

        page.goto(target_url, timeout=60000)
        page.wait_for_selector("#cph_content_txt_Syear")
        page.fill("#cph_content_txt_Syear", str(start_year))

        eyear_input = page.locator("#cph_content_txt_Eyear")
        if eyear_input.count() > 0:
            eyear_input.fill(str(end_year))

        page.wait_for_selector("#cph_content_txt_Content")
        page.fill("#cph_content_txt_Content", keyword)

        search_btn = page.locator("input[value*='查詢'], input[value*='搜尋'], button:has-text('查詢'), #cph_content_btn_Search, #cph_content_btn_Query")
        if search_btn.count() > 0:
            search_btn.first.click()
        else:
            page.press("#cph_content_txt_Content", "Enter")

        try:
            page.wait_for_selector("table:has-text('評字'), :text('查無')", timeout=30000)
        except Exception:
            pass
        time.sleep(1.5)

        current_page = 1
        added_count = 0
        updated_count = 0

        while current_page <= MAX_PAGES_PER_KEYWORD:
            row_count = page.locator("table tr").count()
            page_batch = []

            for idx in range(row_count):
                row = page.locator("table tr").nth(idx)
                col_count = row.locator("td").count()
                if col_count >= 3:
                    row_texts = [row.locator("td").nth(c).inner_text().strip() for c in range(col_count)]
                    row_summary = " | ".join(row_texts)
                    link = row.locator("a").first
                    if link.count() > 0 and ("評字" in row_summary or "決定書" in row_summary):
                        case_title = link.inner_text().strip()

                        if case_title in case_map and case_map[case_title]["has_text"]:
                            continue

                        pdf_url, full_text = extract_pdf_fast(context, page, link)

                        if case_title in case_map and not case_map[case_title]["has_text"]:
                            target_row = case_map[case_title]["row_idx"]
                            if full_text:
                                sheet.update(values=[[pdf_url, full_text[:30000]]], range_name=f"D{target_row}:E{target_row}")
                                case_map[case_title]["has_text"] = True
                                updated_count += 1
                        else:
                            page_batch.append([
                                f"{category_name}、{keyword}",
                                row_summary,
                                case_title,
                                pdf_url,
                                full_text[:30000]
                            ])
                            case_map[case_title] = {"row_idx": -1, "has_text": bool(full_text)}
                            added_count += 1

                        time.sleep(0.3)

            if page_batch:
                sheet.append_rows(page_batch, value_input_option="USER_ENTERED")
                print(f"  第 {current_page} 頁寫入 {len(page_batch)} 筆新資料")

            next_btn = page.locator("#cph_content_hlNextD")
            if current_page < MAX_PAGES_PER_KEYWORD and next_btn.count() > 0 and next_btn.is_visible() and next_btn.is_enabled():
                current_page += 1
                next_btn.click()
                page.wait_for_load_state("networkidle")
                time.sleep(1.5)
            else:
                break

        browser.close()
        print(f"關鍵字「{keyword}」抓取完成，新增 {added_count} 筆、補齊缺漏 {updated_count} 筆。")

def process_line_queue_tasks(ss):
    try:
        q_sheet = ss.worksheet(QUEUE_WORKSHEET_NAME)
    except Exception:
        return False

    rows = q_sheet.get_all_values()
    has_processed = False

    for idx, r in enumerate(rows[1:], start=2):
        kw = str(r[1]).strip() if len(r) > 1 else ""
        year_range = str(r[2]).strip() if len(r) > 2 else "113-115"
        status = str(r[3]).strip() if len(r) > 3 else ""

        if kw and status == "待抓取":
            print(f"🔔 雲端偵測到 LINE 新任務：「{kw}」")
            q_sheet.update(values=[["抓取中"]], range_name=f"D{idx}")
            start_y, end_y = parse_year_range(year_range)
            scrape_and_push_to_sheets(ss, keyword=kw, start_year=start_y, end_year=end_y)
            register_custom_keyword_cloud(ss, kw)
            done_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            q_sheet.update(values=[["已完成", done_time]], range_name=f"D{idx}:E{idx}")
            has_processed = True

    return has_processed

if __name__ == "__main__":
    client = get_gspread_client()
    ss = client.open_by_url(SHEET_URL)
    mode = sys.argv[1] if len(sys.argv) > 1 else "daily"

    if mode == "--queue-only":
        process_line_queue_tasks(ss)
    else:
        process_line_queue_tasks(ss)
        cfg, start_idx, custom_kws = load_cloud_progress(ss)
        combined = list(ALL_KEYWORDS) + [k for k in custom_kws if k not in ALL_KEYWORDS]
        batch_size = 3
        for step in range(batch_size):
            idx = (start_idx + step) % len(combined)
            scrape_and_push_to_sheets(ss, keyword=combined[idx], start_year="113", end_year="115")
            time.sleep(1.5)
        save_cloud_progress(cfg, start_idx + batch_size, custom_kws)
