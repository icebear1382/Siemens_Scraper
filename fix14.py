# -*- coding: utf-8 -*-
"""
Siemens scraper (GUI) - supports old mall.industry.siemens.com and new sieportal.siemens.com pages.
Features:
 - parallel workers
 - download datasheets (main + successor) into chosen folder as ROW_main.pdf and ROW_successor.pdf
 - fallback: print product page to PDF (A4 portrait) if datasheet not available
 - write Word output with formatting, successor handling, country, description, etc.
 - portable chrome/chromedriver support (bin/ folder next to exe)
"""
import sys, os, threading, time, uuid, shutil, base64, re
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any, Tuple, Optional

# When frozen (pyinstaller), work next to exe
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys._MEIPASS)
    CWD_DIR = Path(os.path.dirname(sys.executable))
    os.chdir(CWD_DIR)
else:
    BASE_DIR = Path(__file__).parent
    CWD_DIR = BASE_DIR

BIN_DIR = CWD_DIR / "bin"

def first_exists(paths):
    for p in paths:
        if p.exists():
            return p
    return None

chrome_candidates = [
    BIN_DIR / "chrome-win" / "chrome.exe",
    BIN_DIR / "chrome-win64" / "chrome.exe",
    BIN_DIR / "chrome" / "chrome.exe",
]
driver_candidates = [
    BIN_DIR / "chromedriver.exe",
    BIN_DIR / "chromedriver-win64" / "chromedriver.exe",
    BIN_DIR / "chromedriver" / "chromedriver.exe",
]
CHROME_BIN = first_exists(chrome_candidates)
CHROMEDRIVER_BIN = first_exists(driver_candidates)

# core libs
import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

from concurrent.futures import ThreadPoolExecutor, as_completed

# selenium
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait            # type: ignore
from selenium.webdriver.support import expected_conditions as EC    # type: ignore
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException

from urllib.parse import urlparse, parse_qs, quote

# Settings
PAGE_LOAD_TIMEOUT = 20
SCRIPT_TIMEOUT = 12
WAIT_TIMEOUT = 8
POLL = 0.25
DEFAULT_WORKERS = 2

# Download timeouts
DOWNLOAD_START_TIMEOUT = 45
DOWNLOAD_TOTAL_TIMEOUT = 240

# XPaths (old + new)
OLD_SUCCESSOR_XPATHS = [
    '//*[@id="content"]/table/tbody/tr/td[1]/div[2]/div[2]/div[3]/div/a[1]',
    '/html/body/div[1]/table/tbody/tr/td[3]/table/tbody/tr/td[1]/div[2]/div[2]/div[3]/div/a[1]',
]
OLD_DESCRIPTION_XPATHS = [
    "/html/body/div[1]/table/tbody/tr/td[3]/table/tbody/tr/td[1]/div[2]/div[2]/div[1]/span[1]"
]
OLD_DATASHEET_XPATHS = [
    "/html/body/div[1]/table/tbody/tr/td[3]/table/tbody/tr/td[1]/div[2]/div[2]/table/tbody/tr[4]/td[2]/a",
    "/html/body/div[1]/table/tbody/tr/td[3]/table/tbody/tr/td[1]/div[2]/div[2]/table/tbody/tr[5]/td[2]/a"
]

# NEW sieportal xpaths (from user)
SIEPORTAL_SUCCESSOR_XPATH = "/html/body/app-root/app-shell/div/div/main/sie-ps-page/div/sie-ui-side-panel-wrapper/div/div[2]/div/sie-ps-detail-page/sie-ps-intro-section/div[1]/div[2]/sie-ui-message-box[1]/div/div/div[1]/sie-ui-richtext/sie-ui-link/a"
SIEPORTAL_DESCRIPTION_XPATH = "/html/body/app-root/app-shell/div/div/main/sie-ps-page/div/sie-ui-side-panel-wrapper/div/div[2]/div/sie-ps-detail-page/div[1]/sie-ps-product-overview/div/div/div[1]/div[2]/sie-ps-product-metadata/div/sie-ui-overflow/div/div/div/p"
SIEPORTAL_DATASHEET_XPATH = "/html/body/app-root/app-shell/div/div/main/sie-ps-page/div/sie-ui-side-panel-wrapper/div/div[2]/div/sie-ps-detail-page/div[1]/sie-ps-product-overview/div/div/div[1]/div[2]/sie-ps-product-metadata/div/div[5]/div/sie-ui-link/a"

# Helpers
def extract_successor_code_from_text(text: str) -> Optional[str]:
    if not text:
        return None
    # common Siemens mlfb code pattern: alpha-numeric with dashes, e.g. 6ES7153-1AA03-0XB0
    m = re.search(r"[0-9A-Za-z]{2,}-[0-9A-Za-z\-]{3,}", text)
    if m:
        return m.group(0).strip().upper()
    # fallback: digits+letters with dashes
    m2 = re.search(r"[A-Z0-9\-]{6,}", text, flags=re.I)
    return m2.group(0).strip().upper() if m2 else None

def extract_successor_code(href: str) -> Optional[str]:
    """previous logic: parse URL query or last path seg"""
    if not href:
        return None
    try:
        u = urlparse(href)
        qs = parse_qs(u.query)
        if "mlfb" in qs and qs["mlfb"]:
            return qs["mlfb"][0].strip().upper()
        last = u.path.rstrip("/").split("/")[-1]
        if last and last.lower() != "product":
            return last.strip().upper()
        return None
    except Exception:
        return None

def build_teddatasheet_url(code_like: str, lang: str = "en") -> str:
    code_clean = str(code_like).strip().upper()
    return f"https://mall.industry.siemens.com/teddatasheet/?format=PDF&mlfbs={quote(code_clean)}&language={lang}&caller=SiePortal"

# Driver builder
def build_driver(download_dir: Path):
    if CHROME_BIN is None:
        raise FileNotFoundError("Chrome binary not found in bin/. Place chrome.exe there.")
    if CHROMEDRIVER_BIN is None:
        raise FileNotFoundError("Chromedriver not found in bin/. Place chromedriver.exe there.")

    download_dir.mkdir(parents=True, exist_ok=True)

    options = webdriver.ChromeOptions()
    options.binary_location = str(CHROME_BIN)
    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1280,900")
    options.add_argument("--log-level=3")
    options.page_load_strategy = "eager"

    prefs = {
        "download.default_directory": str(download_dir.resolve()),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
        "plugins.always_open_pdf_externally": True,
    }
    options.add_experimental_option("prefs", prefs)

    service = Service(executable_path=str(CHROMEDRIVER_BIN))
    driver = webdriver.Chrome(service=service, options=options)
    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)
    driver.set_script_timeout(SCRIPT_TIMEOUT)
    wait = WebDriverWait(driver, WAIT_TIMEOUT, poll_frequency=POLL)

    # enable downloads on headless via CDP
    try:
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": str(download_dir.resolve())})
    except Exception:
        pass

    return driver, wait

# text helpers
def safe_get_text(driver, wait: WebDriverWait, by, selector) -> Optional[str]:
    try:
        el = wait.until(EC.presence_of_element_located((by, selector)))
        return el.text.strip()
    except Exception:
        return None

def try_many_texts(driver, wait: WebDriverWait, locators):
    for by, sel in locators:
        try:
            val = safe_get_text(driver, wait, by, sel)
            if val:
                return val
        except Exception:
            pass
    return None

# successor href finder supporting old mall and new sieportal
def get_successor_info(driver, wait: WebDriverWait) -> Tuple[Optional[str], Optional[str]]:
    """
    Returns (successor_href_or_identifier, successor_code) where:
     - for mall pages successor_href is URL (we return URL and extracted code)
     - for sieportal pages successor_href is the element href (or page url), and code from text
    """
    # 1) check sieportal pattern
    try:
        current_url = driver.current_url
        if "sieportal.siemens.com" in current_url:
            # try the provided successor xpath (element a)
            try:
                a = WebDriverWait(driver, 3, poll_frequency=0.25).until(
                    EC.presence_of_element_located((By.XPATH, SIEPORTAL_SUCCESSOR_XPATH))
                )
                href = a.get_attribute("href")
                text = a.text or ""
                code = extract_successor_code_from_text(text) or extract_successor_code(href)
                if code:
                    return (href or None, code)
            except Exception:
                # maybe the message is plain text inside richtext; try find message box text
                try:
                    el = driver.find_element(By.XPATH, "//sie-ui-message-box//sie-ui-richtext")
                    txt = el.text if el else ""
                    code = extract_successor_code_from_text(txt)
                    if code:
                        return (None, code)
                except Exception:
                    pass
    except Exception:
        pass

    # 2) old mall flow: try known XPaths for link element
    for xp in OLD_SUCCESSOR_XPATHS:
        try:
            link = driver.find_element(By.XPATH, xp)
            href = link.get_attribute("href")
            if href:
                code = extract_successor_code(href)
                return (href, code)
        except Exception:
            continue

    # fallback: any link with mlfb query
    try:
        links = driver.find_elements(By.XPATH, "//a[contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'mlfb=')]")
        if links:
            href = links[0].get_attribute("href")
            return (href, extract_successor_code(href))
    except Exception:
        pass

    return (None, None)

# description finder supporting both sites
def get_description_from_current_page(driver, wait: WebDriverWait) -> str:
    # sieportal description
    try:
        if "sieportal.siemens.com" in driver.current_url:
            try:
                txt = WebDriverWait(driver, 2, poll_frequency=0.25).until(
                    EC.presence_of_element_located((By.XPATH, SIEPORTAL_DESCRIPTION_XPATH))
                ).text
                if txt:
                    return re.sub(r"\s+", " ", txt).strip()
            except Exception:
                pass
    except Exception:
        pass

    # old description xpaths
    for xp in OLD_DESCRIPTION_XPATHS:
        try:
            el = driver.find_element(By.XPATH, xp)
            if el and el.text:
                return re.sub(r"\s+", " ", el.text).strip()
        except Exception:
            pass

    # try general fallbacks
    try:
        el = driver.find_element(By.XPATH, "//meta[@name='description']")
        if el:
            return el.get_attribute("content") or "Description not found"
    except Exception:
        pass

    return "Description not found"

# datasheet link finder supporting both sites
def find_datasheet_link_element(driver, wait: WebDriverWait):
    # sieportal datasheet xpath (element a)
    try:
        if "sieportal.siemens.com" in driver.current_url:
            try:
                el = WebDriverWait(driver, 4, poll_frequency=0.25).until(
                    EC.presence_of_element_located((By.XPATH, SIEPORTAL_DATASHEET_XPATH))
                )
                return el
            except Exception:
                pass
    except Exception:
        pass

    # old mall xpaths
    for xp in OLD_DATASHEET_XPATHS:
        try:
            el = driver.find_element(By.XPATH, xp)
            if el:
                return el
        except Exception:
            pass

    # fallback: any link that looks like datasheet / pdf
    try:
        links = driver.find_elements(By.XPATH, "//a[contains(translate(.,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'datasheet') or contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'.pdf') or contains(.,'DataSheet in PDF') or contains(.,'Download')]")
        if links:
            return links[0]
    except Exception:
        pass

    return None

# filesystem helpers
def _list_pdf_files(folder: Path):
    return [p for p in folder.glob("*.pdf") if p.is_file()]

def _list_crdownload_files(folder: Path):
    return [p for p in folder.glob("*.crdownload") if p.is_file()]

def _wait_for_download_complete(folder: Path, before_files: set,
                                start_timeout: int = DOWNLOAD_START_TIMEOUT,
                                total_timeout: int = DOWNLOAD_TOTAL_TIMEOUT) -> Optional[Path]:
    start_t = time.time()
    while time.time() - start_t < start_timeout:
        if _list_crdownload_files(folder):
            break
        pdfs_now = set(_list_pdf_files(folder))
        new_pdfs = list(pdfs_now - before_files)
        if new_pdfs:
            new_pdfs.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            return new_pdfs[0]
        time.sleep(0.3)
    else:
        return None

    start2 = time.time()
    while time.time() - start2 < total_timeout:
        if _list_crdownload_files(folder):
            time.sleep(0.5)
            continue
        pdfs_now = set(_list_pdf_files(folder))
        new_pdfs = list(pdfs_now - before_files)
        if new_pdfs:
            new_pdfs.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            return new_pdfs[0]
        time.sleep(0.3)
    return None

def _finalize_download(downloaded: Path, target_path: Path, log):
    try:
        target_path.parent.mkdir(parents=True, exist_ok=True)
        try:
            downloaded.replace(target_path)
        except OSError:
            # cross-drive -> copy + remove
            shutil.copy2(downloaded, target_path)
            try: downloaded.unlink()
            except: pass
        log(f"  [DS] Saved → {target_path}")
        return True
    except Exception as e:
        log(f"  [DS] Move/Copy failed: {e}")
        return False

def _download_via_teddatasheet(driver, wait: WebDriverWait, download_dir: Path, target_path: Path, code_like: str, log) -> bool:
    try:
        url = build_teddatasheet_url(code_like)
        log(f"  [DS] Fallback to teddatasheet → {url}")
        before = set(_list_pdf_files(download_dir))
        driver.get(url)
        try:
            wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        except Exception:
            pass
        downloaded = _wait_for_download_complete(download_dir, before, start_timeout=DOWNLOAD_START_TIMEOUT, total_timeout=DOWNLOAD_TOTAL_TIMEOUT)
        if not downloaded:
            log("  [DS] Download did not complete in time (teddatasheet).")
            return False
        return _finalize_download(downloaded, target_path, log)
    except Exception as e:
        log(f"  [DS] teddatasheet failed: {e}")
        return False

# print page to PDF via CDP (A4 portrait default)
def print_current_page_to_pdf(driver, target_path: Path, log, landscape: bool = False) -> bool:
    try:
        params = {
            "landscape": bool(landscape),
            "printBackground": True,
            "paperWidth": 8.27,
            "paperHeight": 11.69,
            "marginTop": 0.39,
            "marginBottom": 0.39,
            "marginLeft": 0.39,
            "marginRight": 0.39,
            "scale": 1.0
        }
        res = driver.execute_cdp_cmd("Page.printToPDF", params)
        data = base64.b64decode(res.get("data", ""))
        target_path.parent.mkdir(parents=True, exist_ok=True)
        with open(target_path, "wb") as f:
            f.write(data)
        log(f"  [PRINT] Saved snapshot → {target_path}")
        return True
    except Exception as e:
        log(f"  [PRINT] Failed: {e}")
        return False

def download_datasheet_from_current_page(driver, wait: WebDriverWait, download_dir: Path, target_path: Path, current_code: str, log_cb=None) -> bool:
    def log(msg):
        if log_cb: log_cb(msg)
    link_el = find_datasheet_link_element(driver, wait)
    if not link_el:
        log("  [DS] Datasheet link not found on this page.")
        return _download_via_teddatasheet(driver, wait, download_dir, target_path, current_code, log)
    before = set(_list_pdf_files(download_dir))
    # click same tab to preserve referrer
    try:
        log("  [DS] Clicking link in the same tab (keep referrer)...")
        driver.execute_script("arguments[0].click();", link_el)
        time.sleep(0.6)
    except Exception as e:
        log(f"  [DS] Click failed: {e}")
    downloaded = _wait_for_download_complete(download_dir, before, start_timeout=DOWNLOAD_START_TIMEOUT//2, total_timeout=DOWNLOAD_TOTAL_TIMEOUT)
    if downloaded:
        return _finalize_download(downloaded, target_path, log)
    # try href -> location.href
    try:
        href = link_el.get_attribute("href")
    except Exception:
        href = None
    if href:
        try:
            log(f"  [DS] Using location.href → {href}")
            driver.execute_script("window.location.href = arguments[0];", href)
        except Exception as e:
            log(f"  [DS] location.href failed: {e}")
        downloaded = _wait_for_download_complete(download_dir, before, start_timeout=DOWNLOAD_START_TIMEOUT//2, total_timeout=DOWNLOAD_TOTAL_TIMEOUT)
        if downloaded:
            return _finalize_download(downloaded, target_path, log)
    else:
        log("  [DS] Link has no href; skipping location.href step.")
    return _download_via_teddatasheet(driver, wait, download_dir, target_path, current_code, log)

# Worker logic
def process_chunk(rows: List[Tuple[int, str, str]], ds_dir: Optional[Path], progress_cb=None, download_ds: bool = True, log_cb=None) -> List[Dict[str, Any]]:
    # download temp folder inside ds_dir if available to keep same drive
    if ds_dir:
        dl_root = Path(ds_dir) / "_tmp"
    else:
        dl_root = CWD_DIR / "_downloads"
    dl_dir = dl_root / f"wk_{uuid.uuid4().hex}"
    dl_dir.mkdir(parents=True, exist_ok=True)

    def log(msg: str):
        if log_cb:
            log_cb(msg)

    try:
        log(f"[Worker] Building driver. Download dir: {dl_dir}")
        driver, wait = build_driver(dl_dir)
    except Exception as e:
        log(f"[Worker] Driver build failed: {e}")
        return []

    results = []
    try:
        for row_index, code, qty in rows:
            try:
                code_str = str(code).strip()
                code_upper = code_str.upper()
                log(f"[Row {row_index+1}] Start → {code_upper}")

                item = {
                    "idx": row_index,
                    "code": code_upper,
                    "qty": str(qty).strip(),
                    "desc_main": None,
                    "country_main": None,
                    "successor_text": None,
                    "successor_code": None,
                    "successor_desc": None,
                    "ds_main_saved": False,
                    "ds_successor_saved": False,
                }

                # main product page (we will navigate to both possible domains)
                url_mall = f"https://mall.industry.siemens.com/mall/en/WW/Catalog/Product/{code_str}"
                url_sie = f"https://sieportal.siemens.com/en-ww/products-services/detail/{code_str}"

                # Try mall first (old), but if site redirects or is different, code handles both
                try:
                    driver.get(url_mall)
                except TimeoutException:
                    log(f"[Row {row_index+1}] mall page load timeout, trying sieportal...")
                    try:
                        driver.get(url_sie)
                    except Exception:
                        pass

                # gather description & country; function handles both domains
                item["desc_main"] = get_description_from_current_page(driver, wait)
                # country extraction (old method)
                try:
                    country_raw = try_many_texts(driver, wait, [
                        (By.XPATH, "//*[contains(., 'Country of Origin') or contains(., 'Country of origin')]/following-sibling::*[1]"),
                        (By.XPATH, "//tr[td[contains(., 'Country of Origin')]]/td[2]"),
                    ])
                    if country_raw:
                        item["country_main"] = f"Country of Origin: {country_raw.strip()}"
                    else:
                        item["country_main"] = "Country of Origin: N/A"
                except Exception:
                    item["country_main"] = "Country of Origin: N/A"

                log(f"[Row {row_index+1}] Main OK. Country: {item['country_main']}")

                # --- find successor (supports both sieportal and mall)
                succ_href, succ_code = get_successor_info(driver, wait)
                if succ_code:
                    item["successor_code"] = succ_code
                    item["successor_text"] = f"Product is no longer available. Successor: {succ_code}"
                    # try to get successor description: navigate to successor page
                    # prefer sieportal successor page format if succ_href points there
                    try:
                        if succ_href:
                            driver.get(succ_href)
                            item["successor_desc"] = get_description_from_current_page(driver, wait)
                        else:
                            # try mall successor product page URL by code
                            try:
                                driver.get(f"https://mall.industry.siemens.com/mall/en/WW/Catalog/Product/{succ_code}")
                                item["successor_desc"] = get_description_from_current_page(driver, wait)
                            except Exception:
                                item["successor_desc"] = None
                    except Exception:
                        item["successor_desc"] = None
                    log(f"[Row {row_index+1}] Successor detected → {succ_code}")
                    # return to original main page for downloads
                    try:
                        driver.get(url_mall)
                    except Exception:
                        pass
                else:
                    log(f"[Row {row_index+1}] No successor found.")

                # --- download/print main datasheet
                if download_ds and ds_dir:
                    main_pdf = Path(ds_dir) / f"{row_index + 1}_main.pdf"
                    log(f"[Row {row_index+1}] Try main datasheet...")
                    ok_main = download_datasheet_from_current_page(driver, wait, dl_dir, main_pdf, current_code=code_str, log_cb=log)
                    if not ok_main:
                        # Fallback: for new site ensure we print the product's sieportal page if available,
                        # otherwise print mall product page.
                        try:
                            # prefer sieportal URL
                            driver.get(url_sie)
                            # give angular a moment
                            time.sleep(0.8)
                        except Exception:
                            try:
                                driver.get(url_mall)
                                time.sleep(0.5)
                            except Exception:
                                pass
                        log(f"[Row {row_index+1}] Datasheet not available → printing product page as PDF...")
                        print_ok = print_current_page_to_pdf(driver, main_pdf, log, landscape=False)
                        item["ds_main_saved"] = bool(print_ok)
                    else:
                        item["ds_main_saved"] = True

                # --- download/print successor datasheet (if exists)
                if item.get("successor_code") and download_ds and ds_dir:
                    succ_pdf = Path(ds_dir) / f"{row_index + 1}_successor.pdf"
                    log(f"[Row {row_index+1}] Try successor datasheet...")
                    # navigate to appropriate successor page: if succ_href points to sieportal use it, else use mall url
                    try:
                        if succ_href and "sieportal.siemens.com" in (succ_href or ""):
                            driver.get(succ_href)
                        else:
                            driver.get(f"https://mall.industry.siemens.com/mall/en/WW/Catalog/Product/{item['successor_code']}")
                    except Exception:
                        pass
                    ok_succ = download_datasheet_from_current_page(driver, wait, dl_dir, succ_pdf, current_code=item["successor_code"], log_cb=log)
                    if not ok_succ:
                        # fallback: print the successor product page (prefer sieportal if possible)
                        try:
                            if succ_href:
                                driver.get(succ_href)
                            else:
                                driver.get(f"https://mall.industry.siemens.com/mall/en/WW/Catalog/Product/{item['successor_code']}")
                        except Exception:
                            pass
                        log(f"[Row {row_index+1}] Successor datasheet not available → printing successor page as PDF...")
                        print_ok2 = print_current_page_to_pdf(driver, succ_pdf, log, landscape=False)
                        item["ds_successor_saved"] = bool(print_ok2)
                    else:
                        item["ds_successor_saved"] = True
                    # back to main
                    try:
                        driver.get(url_mall)
                    except Exception:
                        pass

                if not item["desc_main"]:
                    item["desc_main"] = "Description not found"
                if not item["country_main"]:
                    item["country_main"] = "Country of Origin: N/A"

                results.append(item)
            except Exception as e_row:
                log(f"[Row {row_index+1}] ERROR: {e_row}")
            finally:
                if progress_cb: progress_cb()

    finally:
        # cleanup temp downloads
        try:
            if dl_dir.exists():
                for p in dl_dir.glob("*"):
                    try: p.unlink()
                    except: pass
                dl_dir.rmdir()
        except:
            pass
        try: driver.quit()
        except: pass

    return results

# Write Word output (format as requested earlier)
def write_docx(sorted_items: List[Dict[str, Any]], output_path: Path) -> Path:
    doc = Document()
    sep_line = "-" * 120

    for i, item in enumerate(sorted_items, start=1):
        code_upper = item["code"]
        qty = item["qty"]
        desc_main = item["desc_main"]
        country_main = item["country_main"]
        successor_text = item["successor_text"]
        successor_code = item["successor_code"]
        successor_desc = item["successor_desc"]

        # 1) اصلی — capitalized already
        p_code = doc.add_paragraph()
        run_code = p_code.add_run(f"{i}- {code_upper}")
        run_code.bold = True
        run_code.font.name = "Calibri"
        run_code.font.size = Pt(14)
        p_code.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # 2) توضیح کد اصلی
        p_desc = doc.add_paragraph()
        run_desc = p_desc.add_run(desc_main or "Description not found")
        run_desc.font.name = "Calibri"
        run_desc.font.size = Pt(14)
        p_desc.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # 3) متن Successor
        if successor_text:
            p_succ = doc.add_paragraph()
            run_succ = p_succ.add_run(successor_text)
            run_succ.bold = True
            run_succ.font.color.rgb = RGBColor(255, 0, 0)
            run_succ.font.name = "Calibri"
            run_succ.font.size = Pt(14)

            # 4) کد successor (don't set white color)
            p_succ_code = doc.add_paragraph()
            run_succ_code = p_succ_code.add_run(successor_code)
            run_succ_code.bold = True
            run_succ_code.font.name = "Calibri"
            run_succ_code.font.size = Pt(14)

            # 5) توضیح جایگزین
            p_succ_desc = doc.add_paragraph()
            run_succ_desc = p_succ_desc.add_run(successor_desc or "Description not found")
            run_succ_desc.font.name = "Calibri"
            run_succ_desc.font.size = Pt(14)

        # 6) QTY
        p_qty = doc.add_paragraph()
        run_qty = p_qty.add_run(f"QTY: {qty} Pcs")
        run_qty.font.name = "Calibri"
        run_qty.font.size = Pt(14)

        # 7) Brand
        p_brand = doc.add_paragraph()
        run_brand = p_brand.add_run("Brand: SIEMENS")
        run_brand.font.name = "Calibri"
        run_brand.font.size = Pt(14)

        # 8) Country
        p_country = doc.add_paragraph()
        run_country = p_country.add_run(country_main or "Country of Origin: N/A")
        run_country.font.name = "Calibri"
        run_country.font.size = Pt(14)

        # 9) separator
        p_sep = doc.add_paragraph()
        run_sep = p_sep.add_run(sep_line)
        run_sep.font.name = "Calibri"
        run_sep.font.size = Pt(14)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    return output_path

# UI (Tkinter)
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Siemens Scraper")
        self.geometry("860x650")
        self.resizable(False, False)

        self.input_path = tk.StringVar()
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.output_path = tk.StringVar(value=str(CWD_DIR / f"output_{ts}.docx"))
        self.ds_dir = tk.StringVar(value=str(CWD_DIR / "datasheets"))
        self.workers = tk.IntVar(value=DEFAULT_WORKERS)
        self.progress_val = tk.IntVar(value=0)
        self.download_ds = tk.BooleanVar(value=True)

        self._total_tasks = 0
        self._done_tasks = 0
        self._lock = threading.Lock()

        self._build_ui()
        self._setup_style()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        # Input
        frm_in = ttk.Frame(self)
        frm_in.pack(fill="x", **pad)
        ttk.Label(frm_in, text="Input Excel:").pack(side="left")
        ttk.Entry(frm_in, textvariable=self.input_path, width=72).pack(side="left", padx=6)
        ttk.Button(frm_in, text="Browse...", command=self.browse_input).pack(side="left")

        # Output
        frm_out = ttk.Frame(self)
        frm_out.pack(fill="x", **pad)
        ttk.Label(frm_out, text="Save As:").pack(side="left")
        ttk.Entry(frm_out, textvariable=self.output_path, width=72).pack(side="left", padx=6)
        ttk.Button(frm_out, text="Browse...", command=self.browse_output).pack(side="left")

        # Datasheet folder
        frm_ds = ttk.Frame(self)
        frm_ds.pack(fill="x", **pad)
        ttk.Label(frm_ds, text="Datasheet folder:").pack(side="left")
        ttk.Entry(frm_ds, textvariable=self.ds_dir, width=65).pack(side="left", padx=6)
        ttk.Button(frm_ds, text="Browse...", command=self.browse_ds_dir).pack(side="left")

        # Options
        frm_wk = ttk.Frame(self)
        frm_wk.pack(fill="x", **pad)
        ttk.Label(frm_wk, text="Workers:").pack(side="left")
        ttk.Spinbox(frm_wk, from_=1, to=8, textvariable=self.workers, width=6).pack(side="left", padx=6)
        ttk.Checkbutton(frm_wk, text="Download datasheets", variable=self.download_ds).pack(side="left", padx=10)

        # Progress
        frm_prog = ttk.Frame(self)
        frm_prog.pack(fill="x", **pad)
        self.pb = ttk.Progressbar(frm_prog, orient="horizontal", mode="determinate", length=760, maximum=100, variable=self.progress_val)
        self.pb.pack(side="left")
        self.lbl_pct = ttk.Label(frm_prog, text="0%")
        self.lbl_pct.pack(side="left", padx=6)

        # Log
        ttk.Label(self, text="Log:").pack(anchor="w", padx=12, pady=(6, 0))
        self.txt_log = ScrolledText(self, height=20, width=110, state="disabled")
        self.txt_log.pack(fill="both", expand=False, padx=10, pady=6)

        # Buttons
        frm_btn = ttk.Frame(self)
        frm_btn.pack(fill="x", **pad)
        self.btn_start = ttk.Button(frm_btn, text="Start", command=self.on_start)
        self.btn_start.pack(side="left")
        self.btn_quit = ttk.Button(frm_btn, text="Quit", command=self.destroy)
        self.btn_quit.pack(side="right")

        ttk.Separator(self, orient="horizontal").pack(fill="x", pady=4)
        ttk.Label(self, text="Made By Aref (SPS IT Specialist :))").pack(side="bottom", pady=6)

    def _setup_style(self):
        style = ttk.Style(self)
        try: style.theme_use("clam")
        except: pass

    def log(self, msg: str):
        self.txt_log.config(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.config(state="disabled")
        self.update_idletasks()

    def browse_input(self):
        path = filedialog.askopenfilename(title="Select input Excel", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if path: self.input_path.set(path)

    def browse_output(self):
        path = filedialog.asksaveasfilename(title="Save output as", defaultextension=".docx", filetypes=[("Word Document", "*.docx")], initialfile=Path(self.output_path.get()).name)
        if path: self.output_path.set(path)

    def browse_ds_dir(self):
        path = filedialog.askdirectory(title="Select datasheet folder")
        if path: self.ds_dir.set(path)

    def on_start(self):
        in_path = Path(self.input_path.get())
        out_path = Path(self.output_path.get())
        ds_dir = Path(self.ds_dir.get())
        wk = max(1, int(self.workers.get()))
        do_ds = bool(self.download_ds.get())

        self.txt_log.config(state="normal"); self.txt_log.delete("1.0", "end"); self.txt_log.config(state="disabled")

        if not in_path.exists():
            messagebox.showerror("Error", "Input Excel not found.")
            return
        if CHROME_BIN is None or CHROMEDRIVER_BIN is None:
            messagebox.showerror("Error", "Portable Chrome/Driver not found in bin/.")
            return

        try:
            df = pd.read_excel(in_path)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel:\n{e}")
            return

        cols_map = {c.lower(): c for c in df.columns}
        prod_col = cols_map.get("product code", None) or cols_map.get("productcode", None) or "Product Code"
        qty_col = cols_map.get("qty", None) or "QTY"

        try:
            df[prod_col] = df[prod_col].astype(str).str.strip()
            df[qty_col] = df[qty_col].astype(str).str.strip()
        except Exception as e:
            messagebox.showerror("Error", f"Columns not found or invalid:\n{e}")
            return

        rows: List[Tuple[int, str, str]] = [(i, df.at[i, prod_col], df.at[i, qty_col]) for i in range(len(df))]
        if not rows:
            messagebox.showwarning("Warning", "Excel is empty.")
            return

        self._total_tasks = len(rows)
        self._done_tasks = 0
        self._update_progress(0)

        self.btn_start.config(state="disabled")
        self.btn_quit.config(state="disabled")

        self.log(f"Starting... rows={len(rows)}, workers={wk}, download_ds={do_ds}")
        threading.Thread(target=self._run_pipeline, args=(rows, wk, out_path, ds_dir, do_ds), daemon=True).start()

    def _inc_progress(self):
        with self._lock:
            self._done_tasks += 1
            pct = int((self._done_tasks / max(1, self._total_tasks)) * 100)
        self._update_progress(pct)

    def _update_progress(self, pct: int):
        self.progress_val.set(pct)
        self.lbl_pct.config(text=f"{pct}%")
        self.update_idletasks()

    def _run_pipeline(self, rows: List[Tuple[int,str,str]], workers: int, out_path: Path, ds_dir: Path, download_ds: bool):
        chunks = self._chunkify(rows, workers)
        chunks = [c for c in chunks if c]

        results_all: List[Dict[str, Any]] = []
        try:
            with ThreadPoolExecutor(max_workers=len(chunks)) as ex:
                futs = []
                for chunk in chunks:
                    futs.append(ex.submit(process_chunk, chunk, ds_dir, self._inc_progress, download_ds, self.log))
                for fut in as_completed(futs):
                    part = fut.result()
                    results_all.extend(part)

            results_all.sort(key=lambda x: x["idx"])
            write_docx(results_all, out_path)
            self.after(0, lambda: self.log(f"Saved DOCX → {out_path}"))
            self.after(0, lambda: messagebox.showinfo("Done", f"Saved:\n{out_path}\nDatasheets folder: {ds_dir if download_ds else '(skipped)'}"))
        except Exception as e:
            self.after(0, lambda: self.log(f"[FATAL] {e}"))
            self.after(0, lambda: messagebox.showerror("Error", str(e)))
        finally:
            self.after(0, lambda: self.btn_start.config(state="normal"))
            self.after(0, lambda: self.btn_quit.config(state="normal"))
            self.after(0, lambda: self._update_progress(100))

    @staticmethod
    def _chunkify(lst: List[Any], n: int) -> List[List[Any]]:
        k, m = divmod(len(lst), n)
        chunks = []
        start = 0
        for i in range(n):
            end = start + k + (1 if i < m else 0)
            chunks.append(lst[start:end])
            start = end
        return chunks

if __name__ == "__main__":
    app = App()
    app.mainloop()
