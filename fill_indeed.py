"""
================================================================================
fill_indeed.py
================================================================================
Muc dich:
    Tu dong crawl thong tin job tren Indeed va dien vao Google Sheet.
    Script doc link job tu Sheet, truy cap tung link, lay:
        - Company name
        - Job title
        - Salary
        - Location
    Sau do ghi ket qua vao dung o trong Sheet.

Yeu cau cai dat:
    pip install selenium webdriver-manager gspread google-auth beautifulsoup4

Chuan bi:
    1. File credentials.json (Google Service Account) dat cung thu muc nay
    2. Share Google Sheet cho email trong credentials.json (quyen Editor)
    3. Cai Google Chrome tren may

Cach chay:
    python fill_indeed.py                        (tu hoi dong bat dau / ket thuc tren terminal)
    python fill_indeed.py 22 101                 (fill dong 22 den 101)
    python fill_indeed.py --all                  (fill TAT CA dong Indeed con trong)
    python fill_indeed.py --dry-run              (chi kiem tra ket noi Sheet & so hang can fill)
    python fill_indeed.py --sheet <ID> --tab <TenTab> 22 101

Luu y:
    - Script se mo cua so Chrome de ban dang nhap Indeed (1 lan dau)
    - Khong dong cua so Chrome trong khi script dang chay
    - Neu bi dung giua chung: chay lai, script tu bo qua hang da co du lieu
    - Nhan Ctrl+C de dung script bat ky luc nao
================================================================================
"""

import argparse
import json
import os
import re
import sys
import time
import random
import gspread
from gspread.utils import rowcol_to_a1
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from google.oauth2.service_account import Credentials


# ================================================================================
# CAU HINH — Chi can chinh sua phan nay khi can thiet
# ================================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ID cua Google Spreadsheet (lay tu URL: .../spreadsheets/d/ID/edit)
# Sheet: "Job office"
SPREADSHEET_ID = '1FM6V7vgLbw98bSnXPZqM06umetSvmIwWNiXLTNp17bA'

# Duong dan den file xac thuc Google Service Account (cung thu muc voi script)
CREDENTIALS_PATH = os.path.join(BASE_DIR, 'credentials.json')

# Ten tab can fill (uu tien dung ten tab de tranh nham neu doi thu tu tab)
# Neu de rong '', se dung WORKSHEET_INDEX
WORKSHEET_NAME  = 'Data job'
WORKSHEET_INDEX = 1

# Pham vi hang can fill (tinh theo so hang tren Google Sheet, 1-indexed)
START_ROW = 22
END_ROW   = 101

# Vi tri cot trong Google Sheet (dem tu 1: A=1, B=2, C=3, ...)
COL_LINK      = 1   # Cot A: Link
COL_COMPANY   = 2   # Cot B: Company name
COL_TITLE     = 3   # Cot C: Title
COL_CHECK     = 4   # Cot D: Check (cong thuc)
COL_TRANSLATE = 5   # Cot E: Translate title (cong thuc GOOGLETRANSLATE)
COL_SALARY    = 6   # Cot F: Salary
COL_LOCATION  = 7   # Cot G: Location

# ================================================================================


# Chuyen doi col (1-indexed) sang index mang (0-indexed)
IDX_LINK      = COL_LINK      - 1
IDX_COMPANY   = COL_COMPANY   - 1
IDX_TITLE     = COL_TITLE     - 1
IDX_CHECK     = COL_CHECK     - 1
IDX_TRANSLATE = COL_TRANSLATE - 1
IDX_SALARY    = COL_SALARY    - 1
IDX_LOCATION  = COL_LOCATION  - 1


# ================================================================================
# HAM TIEN ICH
# ================================================================================

def is_empty(val):
    """Kiem tra o trong Sheet co rong hoac chua gia tri khong hop le khong."""
    v = str(val).strip()
    return not v or v in ['N/A', 'nan', '|']


def get_col(row, idx):
    """Lay gia tri cot an toan, tra ve chuoi rong neu cot khong ton tai."""
    return row[idx] if len(row) > idx else ''


def parse_json_ld(soup):
    """Doc du lieu JobPosting tu the JSON-LD (neu trang Indeed co nhung)."""
    result = {'company': '', 'title': '', 'salary': '', 'location': ''}
    for script in soup.find_all('script', type='application/ld+json'):
        try:
            raw = script.string or script.get_text()
            if not raw:
                continue
            data = json.loads(raw)
            items = data if isinstance(data, list) else [data]
            for item in items:
                if not isinstance(item, dict) or item.get('@type') != 'JobPosting':
                    continue
                if item.get('title'):
                    result['title'] = str(item['title']).strip()
                org = item.get('hiringOrganization')
                if isinstance(org, dict) and org.get('name'):
                    result['company'] = str(org['name']).strip()
                loc = item.get('jobLocation')
                if isinstance(loc, list) and loc:
                    loc = loc[0]
                if isinstance(loc, dict):
                    addr = loc.get('address', {})
                    if isinstance(addr, dict):
                        parts = [
                            addr.get('addressLocality', ''),
                            addr.get('addressRegion', ''),
                            addr.get('postalCode', ''),
                        ]
                        city_prov = ', '.join(p for p in parts[:2] if p)
                        postal = parts[2]
                        result['location'] = f'{city_prov} {postal}'.strip() if city_prov else postal
                return result
        except Exception:
            continue
    return result


# ================================================================================
# KHOI TAO TRINH DUYET CHROME
# ================================================================================

def get_driver():
    """
    Khoi tao Chrome voi cau hinh chong phat hien bot.
    - Khong dung headless (Chrome hien thi binh thuong) de tranh bi Indeed chan
    - Luu cache ChromeDriver ngay trong thu muc script (tranh loi day o C:)
    - Uu tien Selenium Manager tich hop san, fallback sang webdriver-manager
    - An cac dau hieu automation de Indeed nghi la nguoi dung that
    """
    cache_dir = os.path.join(BASE_DIR, '.driver_cache')
    os.makedirs(cache_dir, exist_ok=True)
    os.environ['SE_CACHE_PATH'] = cache_dir
    os.environ['TMP'] = cache_dir
    os.environ['TEMP'] = cache_dir

    options = Options()

    # Khong dung --headless: can Chrome hien thi de dang nhap va tranh bi chan
    options.add_argument('--disable-blink-features=AutomationControlled')
    options.add_experimental_option('excludeSwitches', ['enable-automation'])
    options.add_experimental_option('useAutomationExtension', False)
    options.add_argument('--start-maximized')

    try:
        # Selenium 4.6+ tu dong tai dung ChromeDriver bang Selenium Manager
        driver = webdriver.Chrome(options=options)
    except Exception:
        # Fallback dung webdriver-manager
        service = Service(ChromeDriverManager().install())
        driver  = webdriver.Chrome(service=service, options=options)

    # An thuoc tinh navigator.webdriver (Indeed dung cai nay de phat hien bot)
    driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
        'source': 'Object.defineProperty(navigator, "webdriver", {get: () => undefined})'
    })

    return driver


# ================================================================================
# DANG NHAP INDEED
# ================================================================================

def login_indeed(driver):
    """
    Mo trang dang nhap Indeed va cho nguoi dung dang nhap thu cong.
    Chi can dang nhap 1 lan dau, session se duoc giu trong suot qua trinh chay.
    Bat ky tai khoan Indeed nao cung duoc.
    """
    print('\n' + '=' * 55)
    print('  BUOC DANG NHAP INDEED')
    print('=' * 55)
    print('  1. Cua so Chrome vua mo -> trang dang nhap Indeed')
    print('  2. Dang nhap tai khoan Indeed cua ban')
    print('  3. Sau khi dang nhap xong -> quay lai cua so nay')
    print('     va nhan ENTER de bat dau crawl')
    print('=' * 55 + '\n')

    driver.get('https://secure.indeed.com/account/login')
    time.sleep(3)
    input('  >>> Nhan ENTER sau khi da dang nhap Indeed: ')
    print('\n  OK! Bat dau qua trinh fill data...\n')


# ================================================================================
# LAY DIA DIEM (LOCATION)
# ================================================================================

def get_location(soup):
    """
    Tim dia diem cong viec tren trang Indeed theo thu tu uu tien:
    1. Layout viewjob moi (data-testid="company-info-metadata")
    2. data-testid / class cu on dinh cua Indeed
    3. CSS class da xac nhan qua debug
    4. Fallback - tim div/span ngan chua ten tinh/thanh pho Canada
    """

    # Cach 1: Layout viewjob moi cua Indeed (React Native Web)
    meta = soup.select_one('[data-testid="company-info-metadata"]')
    if meta:
        # Cau truc: meta > wrapper > [row company+rating, div location]
        wrapper = meta.find('div', recursive=False) or meta
        children = [c for c in wrapper.find_all('div', recursive=False)]
        if len(children) >= 2:
            loc_text = children[-1].get_text(' ', strip=True)
            if loc_text and len(loc_text) < 80:
                return loc_text

    # Cach 2: Selector data-testid / class on dinh
    for sel in [
        '[data-testid="inlineHeader-companyLocation"]',
        '[data-testid="job-location"]',
        '[data-testid="jobsearch-JobInfoHeader-companyLocation"]',
        '[data-testid="inline-location"]',
        '[class*="companyLocation"]',
        '[class*="jobsearch-JobInfoHeader-companyLocation"]',
    ]:
        el = soup.select_one(sel)
        if el:
            text = el.get_text(strip=True).replace('Location', '').strip()
            if text and len(text) < 80:
                return text

    # Cach 3: CSS class cu the (xac nhan qua debug thuc te)
    for cls in ['css-1uxljbl', 'css-89aoy7', 'css-15voqep', 'css-1wiq240']:
        el = soup.select_one(f'[class*="{cls}"]')
        if el:
            text = el.get_text(strip=True).replace('Location', '').strip()
            if text and len(text) < 60:
                return text

    # Cach 4: Fallback - scan toan bo trang, tim doan text ngan
    # chua ten tinh/thanh pho Canada va loai bo cac ket qua khong lien quan
    canada_keywords = [
        'BC', 'Ontario', 'Alberta', 'Quebec', 'Manitoba',
        'Saskatchewan', 'Nova Scotia', 'Vancouver', 'Burnaby',
        'Toronto', 'Calgary', 'Edmonton', 'Ottawa', 'Montreal',
        'Surrey', 'Richmond', 'Delta', 'Remote', 'Hybrid'
    ]
    for tag in soup.find_all(['div', 'span']):
        text = tag.get_text(strip=True)
        if (any(kw in text for kw in canada_keywords)
                and len(text) < 40                      # chi lay text ngan
                and 'jobs in'  not in text.lower()      # loai link lien quan
                and 'salaries' not in text.lower()      # loai trang salary
                and 'reviews'  not in text.lower()      # loai trang review
                and 'Home'     not in text              # loai nav bar
                and 'Search'   not in text):            # loai o tim kiem
            return text

    return 'N/A'


# ================================================================================
# CRAWL THONG TIN 1 TRANG JOB INDEED
# ================================================================================

def extract_indeed(driver, url):
    """
    Truy cap 1 URL Indeed va tra ve dict chua thong tin job.

    Tra ve:
        dict            : {'company', 'title', 'salary', 'location'} neu thanh cong
        'BLOCKED'       : neu bi Indeed chan (captcha, verification...)
        'LOGIN_REQUIRED': neu bi redirect ve trang dang nhap
        None            : neu co loi khac
    """
    try:
        driver.get(url)

        # Cho ngau nhien 5-9 giay de gia lap nguoi dung that
        # Tranh bi Indeed phat hien vi truy cap qua nhanh
        wait_time = random.uniform(5, 9)
        print(f'      -> Cho {wait_time:.1f}s...')
        time.sleep(wait_time)

        # Kiem tra bi redirect ve trang dang nhap
        if 'secure.indeed.com/account/login' in driver.current_url:
            return 'LOGIN_REQUIRED'

        soup = BeautifulSoup(driver.page_source, 'html.parser')

        # Kiem tra bi chan dua tren title va noi dung hien thi (tranh bat nham tu khoa trong <script>)
        page_title_lower = (driver.title or '').lower()
        visible_text_lower = soup.get_text(' ', strip=True).lower()
        blocked_title_keywords = [
            'just a moment',
            'additional verification',
            'attention required',
            'hcaptcha',
            'security check',
        ]
        blocked_body_keywords = [
            'additional verification required',
            'verify you are human',
            'sign in to view this job',
            'please verify you are a human',
        ]
        if (any(kw in page_title_lower for kw in blocked_title_keywords)
                or any(kw in visible_text_lower for kw in blocked_body_keywords)):
            return 'BLOCKED'

        # Doc JSON-LD lam nguon du phong an toan
        ld = parse_json_ld(soup)

        # --- LAY JOB TITLE ---
        title = ''
        for sel in [
            '[data-testid="vj-job-title"]',                     # layout viewjob moi
            '[data-testid="company-info-title-row"]',           # layout viewjob moi
            'h1[data-testid="jobsearch-JobInfoHeader-title"]',
            'h2[data-testid="simpler-jobTitle"]',
            'h1.jobsearch-JobInfoHeader-title',
            'h1',
        ]:
            title_el = soup.select_one(sel)
            if title_el:
                title = title_el.get_text(' ', strip=True)
                # Bo hau to "- job post" neu Indeed tu them vao
                title = re.sub(r'\s*-\s*job post$', '', title, flags=re.IGNORECASE).strip()
                if title:
                    break
        if not title and ld['title']:
            title = ld['title']
        if title in ['Additional Verification Required', '']:
            if 'verification' in visible_text_lower or 'captcha' in page_title_lower:
                return 'BLOCKED'
            title = 'N/A'

        # --- LAY COMPANY NAME ---
        company = ''
        # Uu tien layout viewjob moi (data-testid="company-info-metadata")
        meta = soup.select_one('[data-testid="company-info-metadata"]')
        if meta:
            a_tag = meta.find('a')
            if a_tag:
                company = a_tag.get_text(' ', strip=True)
            else:
                # Truong hop cong ty khong co link trang rieng: lay dong dau truoc dau "·"
                wrapper = meta.find('div', recursive=False) or meta
                first_row = wrapper.find('div', recursive=False)
                if first_row:
                    raw_comp = first_row.get_text(' ', strip=True)
                    company = raw_comp.split('·')[0].strip()

        if not company:
            for sel in [
                'div[data-company-name="true"]',
                '[data-testid="inlineHeader-companyName"]',
                '[data-testid="jobsearch-JobInfoHeader-company"]',
                '[class*="InlineCompanyRating"]',
                '[class*="EmployerName"]',
                '[class*="companyName"]',
            ]:
                company_el = soup.select_one(sel)
                if company_el:
                    a_tag = company_el.find('a')
                    company = (a_tag.get_text(strip=True) if a_tag else company_el.get_text(strip=True))
                    if company:
                        break
        if not company and ld['company']:
            company = ld['company']
        if not company:
            company = 'N/A'

        # --- LAY SALARY ---
        salary = ''
        # Uu tien layout viewjob moi (structured-job-summary va desktop-job-header)
        for container_sel in ['[data-testid="structured-job-summary"]', '[data-testid="desktop-job-header"]']:
            container = soup.select_one(container_sel)
            if container:
                for div in container.find_all(['div', 'span']):
                    # Chi lay node la (khong chua div/span con co text) de tranh dinh chu khac
                    if div.find(['div', 'span']):
                        continue
                    txt = div.get_text(' ', strip=True)
                    if not txt or len(txt) > 80:
                        continue
                    if 'pay information not provided' in txt.lower():
                        salary = 'N/A'
                        break
                    if '$' in txt and re.search(r'\d', txt):
                        salary = txt
                        break
            if salary:
                break

        if not salary:
            salary_el = soup.find('div', id='salaryInfoAndJobType')
            if salary_el:
                # Tach rieng muc luong neu co nhieu span (vd: "$20-$25 an hour" + "Full-time")
                spans = [s.get_text(strip=True) for s in salary_el.find_all('span') if s.get_text(strip=True)]
                money_spans = [s for s in spans if '$' in s or re.search(r'\d', s)]
                salary = money_spans[0] if money_spans else salary_el.get_text(' ', strip=True)
        if not salary:
            for sel in [
                '[data-testid="jobsearch-OtherJobDetailsContainer"]',
                '[class*="salary"]',
                '[class*="Salary"]',
                '[data-testid="attribute_snippet_testid"]',
            ]:
                el = soup.select_one(sel)
                if el:
                    txt = el.get_text(' ', strip=True)
                    if '$' in txt or re.search(r'\d', txt):
                        salary = txt
                        break
        if not salary:
            salary = 'N/A'

        # --- LAY LOCATION ---
        location = get_location(soup)
        if location == 'N/A' and ld['location']:
            location = ld['location']

        # Neu khong lay duoc ca Title lan Company -> luu HTML de debug va KHONG ghi N/A len Sheet
        if title == 'N/A' and company == 'N/A':
            debug_path = os.path.join(BASE_DIR, 'debug_last_page.html')
            try:
                with open(debug_path, 'w', encoding='utf-8') as f:
                    f.write(driver.page_source)
                print(f'      -> Khong tim thay Title & Company! URL: {driver.current_url}')
                print(f'      -> Page title: {driver.title!r}')
                print(f'      -> Da luu HTML de kiem tra tai: {debug_path}')
            except Exception:
                pass
            return None

        return {
            'company':  company,
            'title':    title,
            'salary':   salary,
            'location': location,
        }

    except Exception as e:
        print(f'      -> Loi: {e}')
        return None


# ================================================================================
# CHUONG TRINH CHINH
# ================================================================================

def parse_args():
    parser = argparse.ArgumentParser(
        description='Tu dong crawl thong tin job Indeed va fill vao Google Sheet.'
    )
    parser.add_argument('rows', nargs='*', type=int, help='[start_row] [end_row], vd: 22 101')
    parser.add_argument('--start', type=int, default=None, help='Dong bat dau (1-indexed)')
    parser.add_argument('--end', type=int, default=None, help='Dong ket thuc (1-indexed)')
    parser.add_argument('--all', action='store_true', help='Fill tat ca cac dong Indeed con trong trong tab')
    parser.add_argument('--sheet', type=str, default=None, help='Google Spreadsheet ID (hoac dan nguyen URL)')
    parser.add_argument('--tab', type=str, default=None, help='Ten tab can fill (mac dinh: Data job)')
    parser.add_argument('--dry-run', action='store_true', help='Chi kiem tra, khong mo Chrome, khong ghi Sheet')
    return parser.parse_args()


def extract_sheet_id(raw):
    """Lay Spreadsheet ID tu chuoi ID hoac URL Google Sheets."""
    m = re.search(r'/spreadsheets/d/([a-zA-Z0-9-_]+)', raw)
    return m.group(1) if m else raw.strip()


def resolve_row_range(args, total_rows):
    """Xac dinh (start_row, end_row) tu tham so dong lenh hoac hoi nguoi dung."""
    if args.all:
        return 1, total_rows

    start_row = args.start
    end_row = args.end
    if len(args.rows) >= 1 and start_row is None:
        start_row = args.rows[0]
    if len(args.rows) >= 2 and end_row is None:
        end_row = args.rows[1]

    # Neu truyen --dry-run ma khong nhap dong -> dung mac dinh luon de test nhanh
    if start_row is None and end_row is None and args.dry_run:
        return START_ROW, END_ROW

    # Neu chua truyen dong -> hoi truc tiep tren terminal (Enter de dung mac dinh)
    if start_row is None and end_row is None:
        print(f'\n  Chon pham vi dong (Enter = mac dinh {START_ROW}-{END_ROW}, go "all" = tat ca dong trong):')
        raw_start = input(f'  > Tu dong [{START_ROW}]: ').strip()
        if raw_start.lower() == 'all':
            return 1, total_rows
        start_row = int(raw_start) if raw_start else START_ROW

        raw_end = input(f'  > Den dong [{END_ROW}]: ').strip()
        end_row = int(raw_end) if raw_end else END_ROW
    else:
        if start_row is None:
            start_row = 1
        if end_row is None:
            end_row = total_rows

    start_row = max(1, start_row)
    end_row = min(end_row, total_rows)
    return start_row, end_row


def main():
    args = parse_args()
    dry_run = args.dry_run
    spreadsheet_id = extract_sheet_id(args.sheet) if args.sheet else SPREADSHEET_ID
    worksheet_name = args.tab if args.tab is not None else WORKSHEET_NAME

    # ------------------------------------------------------------------
    # BUOC 1: Ket noi Google Sheets
    # ------------------------------------------------------------------
    print('Dang ket noi Google Sheets...')
    try:
        creds = Credentials.from_service_account_file(
            CREDENTIALS_PATH,
            scopes=[
                'https://spreadsheets.google.com/feeds',
                'https://www.googleapis.com/auth/drive'
            ]
        )
        client = gspread.authorize(creds)
        ss = client.open_by_key(spreadsheet_id)
        if worksheet_name:
            sheet = ss.worksheet(worksheet_name)
        else:
            sheet = ss.get_worksheet(WORKSHEET_INDEX)
        data = sheet.get_all_values()
        print(f'  OK Spreadsheet: "{ss.title}" | Tab: "{sheet.title}" -- {len(data)} hang')

    except FileNotFoundError:
        print(f'  LOI: Khong tim thay file "{CREDENTIALS_PATH}"')
        print('  Hay dat file credentials.json cung thu muc voi script nay.')
        return
    except Exception as e:
        print(f'  LOI ket noi Sheet: {e}')
        return

    try:
        start_row, end_row = resolve_row_range(args, len(data))
    except ValueError:
        print('  LOI: So dong phai la so nguyen (hoac go "all").')
        return

    if start_row > end_row:
        print(f'  LOI: Dong bat dau ({start_row}) lon hon dong ket thuc ({end_row}).')
        return

    # ------------------------------------------------------------------
    # BUOC 2: Xac dinh hang nao can fill
    # Chi xu ly hang Indeed, chi ghi vao o dang trong
    # ------------------------------------------------------------------
    def make_formula_updates(gsheet_row, missing_fields):
        f_updates = []
        if 'Check' in missing_fields:
            formula_d = f'=LOWER(REGEXREPLACE(CLEAN(TRIM(B{gsheet_row})) & "|" & CLEAN(TRIM(C{gsheet_row})), "[[:space:]]+", " "))'
            f_updates.append({'range': rowcol_to_a1(gsheet_row, COL_CHECK), 'values': [[formula_d]]})
        if 'Translate' in missing_fields:
            formula_e = f'=GOOGLETRANSLATE(C{gsheet_row}, "en", "vi")'
            f_updates.append({'range': rowcol_to_a1(gsheet_row, COL_TRANSLATE), 'values': [[formula_e]]})
        return f_updates

    rows_to_crawl = []
    formula_only_rows = []
    for i in range(start_row - 1, min(end_row, len(data))):
        row  = data[i]
        link = get_col(row, IDX_LINK)

        # Bo qua neu khong phai link Indeed
        if 'indeed' not in str(link).lower():
            continue

        # Kiem tra xem cot nao con trong
        missing = []
        if is_empty(get_col(row, IDX_COMPANY)):   missing.append('Company')
        if is_empty(get_col(row, IDX_TITLE)):     missing.append('Title')
        if is_empty(get_col(row, IDX_CHECK)):     missing.append('Check')
        if is_empty(get_col(row, IDX_TRANSLATE)): missing.append('Translate')
        if is_empty(get_col(row, IDX_SALARY)):    missing.append('Salary')
        if is_empty(get_col(row, IDX_LOCATION)):  missing.append('Location')

        if not missing:
            continue

        needs_crawl = any(f in missing for f in ('Company', 'Title', 'Salary', 'Location'))
        if needs_crawl:
            rows_to_crawl.append((i, missing))
        else:
            formula_only_rows.append((i, missing))

    total = len(rows_to_crawl)
    print(f'  Can crawl: {total} hang | Chi bo sung cong thuc D/E: {len(formula_only_rows)} hang (hang {start_row} den {end_row})\n')

    if total == 0 and not formula_only_rows:
        print('  Tat ca hang da co day du du lieu!')
        return

    if dry_run:
        if formula_only_rows:
            print(f'  [DRY-RUN] {len(formula_only_rows)} hang chi can dien cong thuc D/E (khong can mo Chrome).')
        if rows_to_crawl:
            print('  [DRY-RUN] 5 hang dau tien se duoc crawl:')
            for i, missing in rows_to_crawl[:5]:
                print(f'    - Hang {i+1}: thieu {missing} | {get_col(data[i], IDX_LINK)[:75]}')
        print('  [DRY-RUN] Ket thuc kiem tra (khong mo Chrome, khong ghi Sheet).')
        return

    # Dien luon cong thuc D/E cho cac hang da co du B/C/F/G (khong can mo Chrome)
    if formula_only_rows:
        f_updates = []
        for i, missing in formula_only_rows:
            f_updates.extend(make_formula_updates(i + 1, missing))
        if f_updates:
            sheet.batch_update(f_updates, value_input_option='USER_ENTERED')
            print(f'  OK Da dien cong thuc D/E cho {len(formula_only_rows)} hang da co du lieu.\n')

    if total == 0:
        print('  Hoan thanh!')
        return

    # ------------------------------------------------------------------
    # BUOC 3: Mo Chrome va dang nhap Indeed
    # ------------------------------------------------------------------
    driver = get_driver()
    done           = 0   # so hang fill thanh cong
    blocked_streak = 0   # so lan bi chan lien tiep

    try:
        login_indeed(driver)

        # ------------------------------------------------------------------
        # BUOC 4: Crawl tung hang va ghi vao Sheet
        # ------------------------------------------------------------------
        for idx, (i, missing) in enumerate(rows_to_crawl):
            row        = data[i]
            url        = get_col(row, IDX_LINK)
            gsheet_row = i + 1  # Sheet dung 1-indexed

            print(f'[{idx+1}/{total}] Hang {gsheet_row} -- thieu {missing}')
            print(f'         {url[:75]}...')

            res = extract_indeed(driver, url)

            # --- XU LY TRUONG HOP BI REDIRECT VE TRANG LOGIN ---
            if res == 'LOGIN_REQUIRED':
                print('   Indeed yeu cau dang nhap lai!')
                input('   >>> Dang nhap lai roi nhan ENTER de tiep tuc: ')
                res = extract_indeed(driver, url)  # thu lai sau khi dang nhap

            # --- XU LY TRUONG HOP BI CHAN ---
            if res == 'BLOCKED':
                blocked_streak += 1
                print(f'   Bi chan ({blocked_streak}/3) -- hay kiem tra Chrome hoac doi 60 giay...')
                time.sleep(60)
                if blocked_streak >= 3:
                    print('   Bi chan 3 lan lien tiep. Dung script.')
                    print('   Hay chay lai sau 5-10 phut.')
                    break
                continue  # thu hang tiep theo

            # --- THANH CONG: GHI VAO SHEET (1 batch_update cho moi hang) ---
            elif res:
                blocked_streak = 0  # reset dem bi chan
                try:
                    updates = []
                    if 'Company'  in missing:
                        updates.append({'range': rowcol_to_a1(gsheet_row, COL_COMPANY),  'values': [[res['company']]]})
                    if 'Title'    in missing:
                        updates.append({'range': rowcol_to_a1(gsheet_row, COL_TITLE),    'values': [[res['title']]]})
                    updates.extend(make_formula_updates(gsheet_row, missing))
                    if 'Salary'   in missing:
                        updates.append({'range': rowcol_to_a1(gsheet_row, COL_SALARY),   'values': [[res['salary']]]})
                    if 'Location' in missing:
                        updates.append({'range': rowcol_to_a1(gsheet_row, COL_LOCATION), 'values': [[res['location']]]})

                    if updates:
                        sheet.batch_update(updates, value_input_option='USER_ENTERED')

                    done += 1
                    print(f'   OK  {res["company"]} | {res["title"]}')
                    print(f'       Salary: {res["salary"]} | Location: {res["location"]}')

                except Exception as e:
                    print(f'   Ghi Sheet loi: {e}')

            # --- THAT BAI KHONG XAC DINH ---
            else:
                print('   Khong lay duoc du lieu, bo qua hang nay.')

            # Nghi ngau nhien giua cac request de tranh bi Indeed phat hien
            time.sleep(random.uniform(3, 6))

    except KeyboardInterrupt:
        print('\n  Da dung script theo yeu cau (Ctrl+C).')
    finally:
        driver.quit()
        print(f'\n{"=" * 55}')
        print(f'  HOAN THANH: {done}/{total} hang da fill thanh cong.')
        if done < total:
            remaining = total - done
            print(f'  Con {remaining} hang chua xong.')
            print('  Chay lai script de tiep tuc (se bo qua hang da co du lieu).')
        print(f'{"=" * 55}\n')


# Diem vao chuong trinh
if __name__ == '__main__':
    main()
