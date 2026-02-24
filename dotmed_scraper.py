"""
DotMed Webstore Deep Scraper v4
=================================
Fixes:
  - Description: uses DOM traversal (siblings of 'Item Description') to capture ALL text parts until 'Return Policy'
  - Clicks 'Read More' buttons if present
  - Cleaner removes structured echoes (Condition:, Brand:, etc.)
  - CAPTCHA retry on every detail page
  - Explicit export columns

Usage:
    pip install selenium webdriver-manager pandas openpyxl
    python dotmed_scraper.py
"""

import time
import re
import os
import json
import csv
from datetime import datetime
from urllib.parse import urlencode

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, StaleElementReferenceException
)

try:
    from webdriver_manager.chrome import ChromeDriverManager
    _WDM = True
except ImportError:
    _WDM = False

try:
    import pandas as pd
    _PD = True
except ImportError:
    _PD = False


# ═══════════════════════════════════════════════════════════════════════════
#  SMART MAPPING
# ═══════════════════════════════════════════════════════════════════════════

class SmartMapper:
    """Maps raw DotMed data to strict user-defined categories."""

    # ── 1. LISTING TYPE ───────────────────────────────────────────
    ALLOWED_LISTING_TYPES = {
        "Single item on stock",
        "Multiple items on stock",
        "Tender",
        "Offer on request"
    }

    @staticmethod
    def map_listing_type(qty_str, price_str, mode_str):
        # 1. Offer on request
        if "offer" in str(price_str).lower():
            return "Offer on request"
        
        # 2. Extract Quantity
        qty = 1
        try:
            q_clean = re.sub(r'[^\d]', '', str(qty_str))
            if q_clean:
                qty = int(q_clean)
        except:
            pass

        # 3. Tender? (If explicitly mentioned or "Wanted"?)
        # User said "Tender" is a type. DotMed has "Wanted" mode.
        # But "Tender" usually implies "Auction" or "Proposal".
        # We'll stick to stock logic unless we find a keyword.
        
        if qty > 1:
            return "Multiple items on stock"
        
        return "Single item on stock"

    # ── 2. CONDITION ──────────────────────────────────────────────
    ALLOWED_CONDITIONS = {
        "New", "Used", "Refurbished", "OEM"
    }

    @staticmethod
    def map_condition(raw_cond):
        raw = str(raw_cond).lower()
        if "new" in raw:
            return "New"
        if "refurbish" in raw or "recondition" in raw:
            return "Refurbished"
        if "oem" in raw:
            return "OEM"
        # Default fallback
        return "Used"

    # ── 3. PRICE ──────────────────────────────────────────────────
    # (Just numeric cleaning)

    # ── 4. CATEGORY (Instrument Type) ─────────────────────────────
    ALLOWED_CATEGORIES = [
        "Access instrument", "Adaptor", "Bags", "Beds, Stretchers and Furniture",
        "Carts", "Consumables and Supplies", "Cosmetic", "Defibrillator",
        "Electrode, curette, probe and blade", "Endoscope", "Exam Room",
        "Fibers", "Handpiece", "HF-System", "Holding System",
        "Hygiene, transport and storage", "Imaging", "Instrument", "Laboratory",
        "Laser-System", "Manipulator and probe", "Monitors/ICU/CCU",
        "Motor-System", "Obturator", "Personal Protective Equipment", "Pumps",
        "Sterile Processing", "Sheath", "Suction and irrigation tubings",
        "Supplementary instrument set", "Suture and ligature",
        "Syringe and evacuator", "Working element", "Others"
    ]

    @staticmethod
    def map_category(raw_cat, raw_title):
        text = (str(raw_cat) + " " + str(raw_title)).lower()
        
        # Helper for whole word matching
        def has_word(w, t):
            return re.search(rf'\b{re.escape(w)}\b', t)

        # 1. SPECIFIC items first
        if "tubing" in text or "suction" in text or "irrigation" in text:
            return "Suction and irrigation tubings"
        if "syringe" in text or "evacuator" in text:
            return "Syringe and evacuator"
        if "suture" in text or "ligature" in text or "needle" in text:
            return "Suture and ligature"
        if "sheath" in text:
            return "Sheath"
        if "working element" in text:
            return "Working element"
        if "obturator" in text:
            return "Obturator"
        if "manipulator" in text:
            return "Manipulator and probe"
        if "adaptor" in text or "adapter" in text:
            return "Adaptor"
        if "bag" in text:
            return "Bags"
        
        # 2. INSTRUMENTS
        if "forcep" in text or "scissor" in text or "clamp" in text or "instrument" in text:
            return "Instrument"
        if "handpiece" in text or "shaver" in text: 
            return "Handpiece"
        if "blade" in text or "curette" in text or "electrode" in text or "probe" in text:
            return "Electrode, curette, probe and blade"
        if "fiber" in text or "light guide" in text:
            return "Fibers"

        # 3. EQUIPMENT / SYSTEMS
        if "pump" in text:
            return "Pumps"
        if "monitor" in text or "screen" in text or "display" in text or has_word("icu", text) or has_word("ccu", text):
            return "Monitors/ICU/CCU"
        if "defib" in text:
            return "Defibrillator"
        if "laser" in text:
            return "Laser-System"
        if "hfsystem" in text or "hf system" in text or "electrosurg" in text or "generator" in text:
            return "HF-System"
        if "motor" in text or "drill" in text or "saw" in text or "power tool" in text:
            return "Motor-System"
        if "endoscop" in text or "scope" in text or "camera" in text and "head" in text:
             # "Endo" matches Endoclot -> bad. Use "endoscop" or "scope"
            return "Endoscope"
        
        # 4. FURNITURE / ROOM
        if "bed" in text or "stretcher" in text or "table" in text or "furniture" in text:
            return "Beds, Stretchers and Furniture"
        if "cart" in text or "trolley" in text or "stand" in text:
            return "Carts"
        if "light" in text or "lamp" in text or "exam" in text or "headlight" in text:
            return "Exam Room"
        if "cabinet" in text or "storage" in text or "transport" in text or "container" in text or "case" in text:
            return "Hygiene, transport and storage"

        # 5. IMAGING / LAB
        if "x-ray" in text or "mri" in text or "ct" in text or "ultrasound" in text or "c-arm" in text or "processor" in text or "camera" in text:
            return "Imaging"
        if "lab" in text or "analyzer" in text or "centrifuge" in text:
            return "Laboratory"
        if "steriliz" in text or "autoclave" in text or "washer" in text:
            return "Sterile Processing"

        # 6. MISC
        if "mask" in text or "glove" in text or "gown" in text or "ppe" in text:
            return "Personal Protective Equipment"
        if "cosmetic" in text:
            return "Cosmetic"
        if "holding" in text or "retractor" in text or "positioner" in text:
            return "Holding System"
        if "supplementary" in text:
            return "Supplementary instrument set"
        if "access" in text and "instrument" in text:
            return "Access instrument"
        if "cable" in text or "lead" in text or "consumable" in text or "accessory" in text:
            return "Consumables and Supplies"

        return "Others"

    # ── 5. BRAND ──────────────────────────────────────────────────
    ALLOWED_BRANDS = [
        "Abbott", "Baxter", "Boston Scientific", "B Braun", "Drägerwerk",
        "Fresenius Medical Care", "Fuji", "GE HealthCare", "IBA",
        "Intuitive Surgical", "Johnson & Johnson", "Karl Storz", "Medtronic",
        "Nellcor", "Olympus", "Pentax", "Phillips", "Richard Wolf", "Roche",
        "Smith & Nephew", "Stryker", "Terumo", "Others"
    ]

    @staticmethod
    def map_brand(raw_brand):
        raw = str(raw_brand).lower().replace(".", "").replace(",", "")
        
        # Direct Mapping
        if "abbott" in raw: return "Abbott"
        if "baxter" in raw: return "Baxter"
        if "boston" in raw: return "Boston Scientific"
        if "braun" in raw: return "B Braun"
        if "drager" in raw or "draeger" in raw: return "Drägerwerk"
        if "fresenius" in raw: return "Fresenius Medical Care"
        if "fuji" in raw: return "Fuji"
        if "ge " in raw or "general electric" in raw or raw == "ge": return "GE HealthCare"
        if "iba" in raw: return "IBA"
        if "intuitive" in raw: return "Intuitive Surgical"
        if "johnson" in raw or "ethicon" in raw: return "Johnson & Johnson"
        if "storz" in raw: return "Karl Storz"
        if "medtronic" in raw or "covidien" in raw: return "Medtronic"
        if "nellcor" in raw: return "Nellcor"
        if "olympus" in raw: return "Olympus"
        if "pentax" in raw: return "Pentax"
        if "philip" in raw or "phillips" in raw: return "Phillips"
        if "wolf" in raw: return "Richard Wolf"
        if "roche" in raw: return "Roche"
        if "smith" in raw and "nephew" in raw: return "Smith & Nephew"
        if "stryker" in raw: return "Stryker"
        if "terumo" in raw: return "Terumo"
        
        return "Others"

    # ── 6. SPECIALTY ──────────────────────────────────────────────
    ALLOWED_SPECIALTIES = [
        "Airway management", "Anesthesiology", "Arthroscopy and Sports Medicine",
        "Bronchoscopy", "Cardiology", "Dental", "Dermatology",
        "Ear, nose and throat medicine", "Emergency Medicine",
        "General and Visceral Surgery", "Gynecology", "Neurology",
        "Ophthalmology", "Orthopaedic Surgery", "Pediatrics",
        "Physical medicine and rehabilitation", "Radiology", "Thoracic Surgery",
        "Urology", "Others"
    ]

    @staticmethod
    def map_specialty(raw_cat, raw_crumbs):
        text = (str(raw_cat) + " " + str(raw_crumbs)).lower()
        
        # Helper for whole word matching
        def has_word(w, t):
            return re.search(rf'\b{re.escape(w)}\b', t)

        if "airway" in text: return "Airway management"
        if "anesthes" in text or "anaesthes" in text: return "Anesthesiology"
        if "arthro" in text or "sports" in text: return "Arthroscopy and Sports Medicine"
        if "broncho" in text: return "Bronchoscopy"
        if "cardio" in text or "heart" in text: return "Cardiology"
        if "dental" in text or "dentist" in text: return "Dental"
        if "derma" in text: return "Dermatology"
        
        # Strict checks for matching "ear", "ent"
        if has_word("ear", text) or has_word("nose", text) or has_word("throat", text) or has_word("ent", text): 
            return "Ear, nose and throat medicine"
            
        if "emergenc" in text or "ambu" in text: return "Emergency Medicine"
        if "visceral" in text or "hern" in text: return "General and Visceral Surgery"
        
        if "gyneco" in text or "ob/gyn" in text: return "Gynecology"
        if "neuro" in text: return "Neurology"
        if "ophthal" in text or "eye" in text: return "Ophthalmology"
        if "ortho" in text or "bone" in text: return "Orthopaedic Surgery"
        if "pedia" in text or "child" in text: return "Pediatrics"
        if "physic" in text or "rehab" in text: return "Physical medicine and rehabilitation"
        
        if "radio" in text or "x-ray" in text or "mri" in text or "ct" in text or "nuclear" in text: 
            return "Radiology"
            
        if "thoracic" in text: return "Thoracic Surgery"
        if "urolog" in text: return "Urology"

        if "surg" in text and "general" in text: return "General and Visceral Surgery"

        return "Others"


# ═══════════════════════════════════════════════════════════════════════════
#  CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════
WEBSTORES = [
    "https://www.dotmed.com/webstore/310391",
    "https://www.dotmed.com/webstore/341698"
]
MAX_CATEGORIES = 7        # 7 = Test Mode (User Request)
PER_PAGE = 50             # DotMed items per page
DELAY          = 2        # seconds between page loads
DETAIL_DELAY = 1.0        # Delay between detail pages loads
CAPTCHA_WAIT = 300        # Seconds to wait for manual CAPTCHA
OUTPUT_DIR     = os.path.dirname(os.path.abspath(__file__))


# ═══════════════════════════════════════════════════════════════════════════
#  BROWSER
# ═══════════════════════════════════════════════════════════════════════════

def make_driver():
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)

    if _WDM:
        svc = Service(ChromeDriverManager().install())
        d = webdriver.Chrome(service=svc, options=opts)
    else:
        d = webdriver.Chrome(options=opts)

    d.set_page_load_timeout(45)
    d.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"
    })
    return d


# ═══════════════════════════════════════════════════════════════════════════
#  CAPTCHA
# ═══════════════════════════════════════════════════════════════════════════

def _has_captcha(driver):
    try:
        page_title = driver.title.lower()
        if "just a moment" in page_title or "cloudflare" in page_title:
            return True
        # Check for explicit Cloudflare challenge wrapper
        if driver.find_elements(By.ID, "cf-please-wait") or driver.find_elements(By.CLASS_NAME, "cf-browser-verification"):
            return True
        return False
    except Exception:
        return False


def wait_captcha(driver):
    if not _has_captcha(driver):
        return True
    print("\n  🔒  CAPTCHA detected — please solve it in Chrome.")
    print(f"      Timeout: {CAPTCHA_WAIT // 60} min")
    try:
        WebDriverWait(driver, CAPTCHA_WAIT).until_not(
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(),'safeguard')]")
            )
        )
        print("  ✅  CAPTCHA passed.\n")
        time.sleep(2)
        return True
    except TimeoutException:
        print("  ❌  Timed out. Re-run the script.")
        return False


def go(driver, url, retries=3):
    """Navigate with retry + CAPTCHA handling."""
    for attempt in range(1, retries + 1):
        try:
            driver.get(url)
            time.sleep(DELAY)
            if wait_captcha(driver):
                return True
        except Exception as e:
            if attempt < retries:
                print(f"    ⚠ Nav error (try {attempt}/{retries}): {e}")
                time.sleep(5)
            else:
                print(f"    ⚠ Failed after {retries} attempts: {e}")
                return False
    return False


# ═══════════════════════════════════════════════════════════════════════════
#  URL BUILDER
# ═══════════════════════════════════════════════════════════════════════════

def build_url(webstore_url, description=0, manufacturer=0, mode="all", offset=0):
    store_id = webstore_url.rstrip("/").split("/")[-1]
    params = {
        "user": store_id, "type": "equipment",
        "description": description, "manufacturer": manufacturer,
        "mode": mode, "sort": "", "order": "",
        "listings_per_page": PER_PAGE, "offset": offset,
    }
    return f"https://www.dotmed.com/webstore/index.html?{urlencode(params)}"


# ═══════════════════════════════════════════════════════════════════════════
#  PHASE 1: READ FILTERS
# ═══════════════════════════════════════════════════════════════════════════

def read_select_options(driver, name):
    options = []
    try:
        sel = driver.find_element(By.CSS_SELECTOR, f"select[name='{name}']")
        for opt in sel.find_elements(By.TAG_NAME, "option"):
            val = opt.get_attribute("value") or ""
            raw = opt.text.strip()
            # Extract count e.g. "Category (5)"
            m = re.search(r'\((\d+)\)\s*$', raw)
            text = re.sub(r'\s*\(\d+\)\s*$', '', raw).strip()
            options.append({
                "value": val, "text": text,
                "count": int(m.group(1)) if m else None,
            })
    except NoSuchElementException:
        print(f"  ⚠ <select name='{name}'> not found")
    return options


def extract_filters(driver):
    print("\n📋 Reading filters from live DOM...")
    filters = {}

    cats = read_select_options(driver, "description")
    filters["categories"] = [c for c in cats if c["value"] != "0"]
    print(f"   Categories    : {len(filters['categories'])}")

    mfrs = read_select_options(driver, "manufacturer")
    filters["manufacturers"] = [m for m in mfrs if m["value"] != "0"]
    print(f"   Manufacturers : {len(filters['manufacturers'])}")

    modes = read_select_options(driver, "mode")
    filters["modes"] = modes
    print(f"   Modes         : {[m['text'] for m in modes]}")

    return filters


# ═══════════════════════════════════════════════════════════════════════════
#  PHASE 2: COLLECT ALL LISTING URLs BY CATEGORY
# ═══════════════════════════════════════════════════════════════════════════

def get_listing_urls_on_page(driver):
    """Extract unique /listing/ URLs from current page."""
    urls = []
    seen = set()
    skip_texts = {"view more", "See all our listings", "Equipment Listings",
                  "New Listings", "Post Listing"}

    for a in driver.find_elements(By.CSS_SELECTOR, "a[href*='/listing/']"):
        try:
            href = a.get_attribute("href") or ""
            text = a.text.strip()
            if not href or href in seen or len(text) < 5:
                continue
            if text in skip_texts or text.startswith("Jens Pramor"):
                continue
            seen.add(href)
            urls.append(href)
        except StaleElementReferenceException:
            continue
    return urls


def collect_urls_for_category(driver, webstore_url, cat_id):
    """Paginate through a single category, collecting all listing URLs."""
    all_urls = []
    offset = 0
    page = 1

    while True:
        url = build_url(webstore_url, description=cat_id, offset=offset)
        if not go(driver, url):
            break

        page_urls = get_listing_urls_on_page(driver)
        if not page_urls:
            break

        all_urls.extend(page_urls)
        print(f"      p{page}: {len(page_urls)} items", end="")

        has_next = False
        try:
            for nl in driver.find_elements(By.XPATH, "//a[contains(text(),'Next')]"):
                if "offset=" in (nl.get_attribute("href") or ""):
                    has_next = True
                    break
        except Exception:
            pass

        if not has_next:
            print(" (last)")
            break

        print()
        offset += PER_PAGE
        page += 1
        if page > 200:
            break

    return all_urls


# ═══════════════════════════════════════════════════════════════════════════
#  PHASE 3: DEEP SCRAPE EACH LISTING DETAIL PAGE
# ═══════════════════════════════════════════════════════════════════════════

def _field(text, label):
    """Extract value from 'Label : Value' pattern in body text."""
    m = re.search(rf'{re.escape(label)}\s*:\s*(.+?)(?:\n|$)', text, re.I)
    return m.group(1).strip() if m else ""


def _clean_desc(raw):
    """Clean description: minimal cleaning, preserve all real content."""
    if not raw:
        return ""
    
    # Standardize whitespace (remove NBSP)
    raw = raw.replace(u'\xa0', ' ')

    # Remove seller disclaimer
    raw = re.sub(r'Seller assumes all responsibility.*?\.\.\s*', '', raw, flags=re.S)
    
    # Split into lines and keep all non-empty ones
    lines = raw.strip().split("\n")
    clean = [line.strip() for line in lines if line.strip()]

    return " | ".join(clean)


def scrape_detail(driver, url, category="", category_id="", vendor_url=""):
    """Visit a listing detail page and extract ALL fields via robust DOM traversal."""
    listing = {
        "vendor_url": vendor_url,
        "title": "", "listing_mode": "", "price": "", "currency": "",
        "condition": "", "qty_available": "", "in_stock": "",
        "date_listed": "", "listing_number": "",
        "brand": "", "equipment_type": "", "model": "", "mpn": "",
        "medical_specialty": "", "listing_type": "",
        "description": "", "location": "",
        "image_url": "", "all_image_urls": "",
        "category": category, "category_id": category_id,
        "url": url,
    }

    try:
        driver.get(url)
        time.sleep(DETAIL_DELAY)

        # CAPTCHA check
        if _has_captcha(driver):
            if not wait_captcha(driver):
                listing["_error"] = "CAPTCHA timeout"
                return listing

        # Basic text check
        try:
            body = driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            listing["_error"] = "Could not read page body"
            return listing

        if len(body) < 100:
            listing["_error"] = "Page body too short (possible block)"
            return listing

        # ── Click 'Read More' if present ──────────────────────────
        try:
            driver.execute_script("""
                var btns = document.querySelectorAll('button, a');
                for (var i=0; i<btns.length; i++) {
                    if (btns[i].innerText.toLowerCase().includes('read more')) {
                        btns[i].click();
                    }
                }
            """)
            time.sleep(0.5)
        except Exception:
            pass

        # ── Title ─────────────────────────────────────────────────
        try:
            h1 = driver.find_element(By.TAG_NAME, "h1").text.strip()
            for prefix in ("For Sale ", "Wanted ", "For Rent "):
                if h1.startswith(prefix):
                    listing["listing_mode"] = prefix.strip()
                    h1 = h1[len(prefix):]
                    break
            listing["title"] = h1
        except Exception:
            pass

        # ── Price ─────────────────────────────────────────────────
        pm = re.search(
            r'Asking\s*Price\s*:?\s*([€$])\s*([\d,]+(?:\.\d{2})?)\s*(EUR|USD)?',
            body
        )
        if pm:
            listing["currency"] = pm.group(3) or ("EUR" if pm.group(1) == "€" else "USD")
            listing["price"] = pm.group(2).replace(",", "")
        else:
            listing["price"] = "on offer"
            listing["currency"] = ""

        # ── Info fields ───────────────────────────────────────────
        listing["condition"]      = _field(body, "Condition")
        listing["qty_available"]  = _field(body, "Qty. Available") or _field(body, "Qty Available")
        listing["in_stock"]       = _field(body, "In Stock")
        listing["date_listed"]    = _field(body, "Date")

        # ── Item Description structured fields ────────────────────
        listing["brand"]          = _field(body, "Brand")
        listing["equipment_type"] = _field(body, "Type")
        listing["model"]          = _field(body, "Model")
        listing["mpn"]            = _field(body, "MPN")

        # ── Medical Specialty & Breadcrumbs ───────────────────────
        try:
            crumbs = driver.execute_script("""
                var crumbs = [];
                var nodes = document.querySelectorAll('ul.breadcrumbs li, .breadcrumbs a');
                for (var i = 0; i < nodes.length; i++) {
                    var t = nodes[i].innerText.trim();
                    if (t && !crumbs.includes(t) && t !== '>' && t !== '»') crumbs.push(t);
                }
                return crumbs;
            """)
            # Expected: Home, StoreName, Specialty, Category, ...
            if crumbs and len(crumbs) > 2:
                # Heuristic: 3rd item is often Specialty (index 2)
                listing["medical_specialty"] = crumbs[2] if len(crumbs) > 2 else ""
            listing["_breadcrumbs"] = " | ".join(crumbs) if crumbs else ""
        except Exception:
            pass

        # ── FULL Description from item_description_list + additional_info ──
        try:
            desc_raw = driver.execute_script("""
                var parts = [];
                
                // 1) Structured fields from div.item_description_list
                var descList = document.querySelector('div.item_description_list');
                if (descList) {
                    var items = descList.querySelectorAll('li');
                    for (var i = 0; i < items.length; i++) {
                        var t = items[i].innerText.trim();
                        if (t) parts.push(t);
                    }
                }
                
                // 2) Free text from div.additional_info (before Return Policy)
                var info = document.querySelector('div.additional_info');
                if (info) {
                    var nodes = info.childNodes;
                    for (var i = 0; i < nodes.length; i++) {
                        var node = nodes[i];
                        // Stop at Return Policy / Seller Information headers
                        if (node.nodeType === 1 && (node.tagName === 'H4' || node.tagName === 'H3')) {
                            var ht = (node.innerText || "").trim();
                            if (ht.includes('Seller Information')) {
                                break;
                            }
                        }
                        // Collect text
                        if (node.nodeType === 3) {
                            var txt = node.textContent.trim();
                            if (txt) parts.push(txt);
                        } else if (node.nodeType === 1) {
                            if (node.tagName !== 'BR') {
                                var txt = (node.innerText || "").trim();
                                if (txt) parts.push(txt);
                            }
                        }
                    }
                }
                
                return parts.join("\\n");
            """)
            
            if desc_raw:
                listing["description"] = _clean_desc(desc_raw)
        except Exception as e:
            print(f"desc error: {e}")
            pass

        # ── Location ──────────────────────────────────────────────
        listing["location"] = _field(body, "Location")

        # ── Images (only real product images, s=640) ──────────────
        img_urls = []
        try:
            for img in driver.find_elements(By.TAG_NAME, "img"):
                src = img.get_attribute("src") or ""
                if ("images.dotmed.com" in src and "size.pl" in src
                        and "s=640" in src  # only full-size
                        and "logo" not in src.lower()
                        and "icon" not in src.lower()
                        and src not in img_urls):
                    img_urls.append(src)
        except Exception:
            pass

        listing["image_url"] = img_urls[0] if img_urls else ""
        listing["all_image_urls"] = "; ".join(img_urls)

        # ── Fallback URL parsing ──────────────────────────────────
        parts = url.rstrip("/").split("/")
        li = None
        for i, p in enumerate(parts):
            if p == "listing":
                li = i
                break
        if li is not None:
            tail = parts[li + 1:]
            if not listing["equipment_type"] and len(tail) >= 1:
                listing["equipment_type"] = tail[0].replace("-", " ").title()
            if not listing["brand"] and len(tail) >= 2:
                listing["brand"] = tail[1].replace("-", " ").upper()
            if not listing["model"] and len(tail) >= 3:
                listing["model"] = tail[2].replace("-", " ")

    except Exception as e:
        listing["_error"] = str(e)

    return listing


# ═══════════════════════════════════════════════════════════════════════════
#  EXPORT
# ═══════════════════════════════════════════════════════════════════════════

# User Requested Columns + Rich Data
EXPORT_FIELDS = [
    # ── RAW / CONTEXT DATA (First) ──
    "vendor_url",
    "title", 
    "image_url",
    "price", 
    "currency",
    "qty_available", 
    "date_listed", 
    "location", 
    
    # Specs
    "model", 
    "mpn",
    "description",
    "all_image_urls",
    
    # ── SMART MAPPED FILTERS (At the End) ──
    "Listing type", 
    "Condition", 
    "Category", 
    "Brand", 
    "Medical Specialties"
]


def export(listings, filters):
    # Prepare clean rows with Smart Mapping
    clean = []
    
    for item in listings:
        row = {}
        
        # 1. Map Data
        row["Listing type"] = SmartMapper.map_listing_type(
            item.get("qty_available"), item.get("price"), item.get("listing_mode")
        )
        row["Condition"] = SmartMapper.map_condition(item.get("condition"))
        row["Price"] = item.get("price", "")
        
        # Category: use equipment_type and title
        row["Category"] = SmartMapper.map_category(
            item.get("equipment_type", ""), item.get("title", "")
        )
        
        # Brand: use brand field
        row["Brand"] = SmartMapper.map_brand(item.get("brand", ""))
        
        # Specialty: use breadcrumbs or original category text
        # (item['category'] is actually the DotMed category name)
        row["Medical Specialties"] = SmartMapper.map_specialty(
            item.get("category", ""), item.get("_breadcrumbs", "")
        )
        
        # 2. Copy other fields
        row["vendor_url"] = item.get("vendor_url", "")
        row["currency"] = item.get("currency", "")
        row["title"] = item.get("title", "")
        row["description"] = item.get("description", "")
        row["model"] = item.get("model", "")
        row["mpn"] = item.get("mpn", "")
        row["qty_available"] = item.get("qty_available", "")
        row["date_listed"] = item.get("date_listed", "")
        row["location"] = item.get("location", "")
        row["image_url"] = item.get("image_url", "")
        row["all_image_urls"] = item.get("all_image_urls", "")
        
        clean.append(row)

    # ── CSV (Primary Output) ──────────────────────────────────────
    path = os.path.join(OUTPUT_DIR, "dotmed_listings.csv")
    try:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=EXPORT_FIELDS, extrasaction="ignore")
            w.writeheader()
            w.writerows(clean)
        print(f"  ✅ {path}")
    except PermissionError:
        print(f"  ❌ PERMISSION ERROR: Could not save {path}. File is open.")
    except Exception as e:
        print(f"  ❌ Error saving CSV: {e}")

    # ── DISABLE OTHER EXPORTS per user request ────────────────────
    # JSON, XLSX, and Filter JSON explicitly removed/disabled



# ═══════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════

def main():
    t0 = datetime.now()
    all_listings = []
    filters = {}

    print("=" * 65)
    print("🏥  DotMed Deep Scraper v4")
    print(f"    Webstores: {len(WEBSTORES)} configured")
    print(f"    Started  : {t0.strftime('%Y-%m-%d %H:%M:%S')}")
    if MAX_CATEGORIES:
        print(f"    Limit    : first {MAX_CATEGORIES} categories (TEST MODE)")
    print("=" * 65)

    driver = make_driver()
    all_listings = []

    try:
        for webstore_url in WEBSTORES:
            print(f"\n{'=' * 65}")
            print(f"🏥  Processing Webstore: {webstore_url}")
            print(f"{'=' * 65}")

            # ── STEP 1 ────────────────────────────────────────────────
            print("\n📡 STEP 1: Opening webstore...")
            if not go(driver, webstore_url):
                print(f"Skipping {webstore_url} due to load failure.")
                continue

            # ── STEP 2 ────────────────────────────────────────────────
            filters = extract_filters(driver)
            categories = filters["categories"]
            total_expected = sum(c["count"] or 0 for c in categories)
            print(f"\n   Total categories : {len(categories)}")
            print(f"   Expected listings: ~{total_expected}")

            # ── STEP 3 ────────────────────────────────────────────────
            to_scrape = categories[:MAX_CATEGORIES] if MAX_CATEGORIES else categories
            print(f"\n{'=' * 65}")
            print(f"📂 STEP 3: Collecting URLs ({len(to_scrape)} categories)")
            print(f"{'=' * 65}")

            url_category_map = {}
            for i, cat in enumerate(to_scrape, 1):
                cname = cat["text"]
                cid = cat["value"]
                ccount = cat["count"]
                print(f"\n  [{i}/{len(to_scrape)}] {cname} (exp: {ccount})")

                try:
                    urls = collect_urls_for_category(driver, webstore_url, cid)
                    # Use webstore_url for category URLs collection if needed, though they are usually relative
                    if not urls and _has_captcha(driver):
                         wait_captcha(driver)
                         urls = collect_urls_for_category(driver, webstore_url, cid)
                         
                    for u in urls:
                        if u not in url_category_map:
                            url_category_map[u] = (cname, cid)
                    print(f"      ► Got {len(urls)} URLs "
                          f"(unique total: {len(url_category_map)})")
                except Exception as e:
                    print(f"      ⚠ Error: {e}")
                time.sleep(0.5)

            total_urls = len(url_category_map)
            print(f"\n   ► Total unique listing URLs: {total_urls}")

            # ── STEP 4 ────────────────────────────────────────────────
            print(f"\n{'=' * 65}")
            print(f"🔬 STEP 4: Deep scraping {total_urls} detail pages")
            print(f"{'=' * 65}")

            errors = 0
            for idx, (url, (cname, cid)) in enumerate(url_category_map.items(), 1):
                print(f"\n  [{idx}/{total_urls}] ", end="")

                listing = scrape_detail(driver, url, cname, cid, vendor_url=webstore_url)

                # Retry logic
                if listing.get("_error"):
                    errors += 1
                    print(f"⚠ ERROR: {listing['_error']}")
                    print(f"    Retrying in 3s...")
                    time.sleep(3)
                    listing = scrape_detail(driver, url, cname, cid, vendor_url=webstore_url)
                    if listing.get("_error"):
                        print(f"    Still failed: {listing['_error']}")
                    else:
                        errors -= 1
                        print(f"    ✅ Retry succeeded!")

                if not listing.get("_error"):
                    t = listing['title'][:40] if listing['title'] else '?'
                    p = f"{listing['currency']}{listing['price']}" if listing['price'] else 'N/A'
                    # Show partial description to confirm extraction
                    d_prev = (listing.get('description') or "")[:30].replace("\n", " ")
                    print(f"{t} | {p} | Desc: {d_prev}...")

                all_listings.append(listing)

            # ── STEP 5 ────────────────────────────────────────────────
            print(f"\n{'=' * 65}")
            print(f"📊 STEP 5: Validation for {webstore_url}")
            print(f"{'=' * 65}")
            
            scraped_counts = {}
            for item in all_listings:
                if item.get("vendor_url") == webstore_url:
                    c = item.get("category", "?")
                    scraped_counts[c] = scraped_counts.get(c, 0) + 1

            match = 0
            print(f"\n   {'Category':<35} {'Expected':>8} {'Scraped':>8}  OK?")
            print(f"   {'─' * 35} {'─' * 8} {'─' * 8}  {'─' * 4}")
            for cat in to_scrape:
                exp = cat["count"] or 0
                got = scraped_counts.get(cat["text"], 0)
                if got == exp: match += 1
                print(f"   {cat['text']:<35} {exp:>8} {got:>8}  {'✅' if got == exp else '⚠️'}")
            print(f"\n   Match: {match}/{len(to_scrape)}")

        # ── STEP 6 ────────────────────────────────────────────────
        print(f"\n{'=' * 65}")
        print("💾 STEP 6: Exporting...")
        print(f"{'=' * 65}")
        export(all_listings, filters) # Note: assumes filters applies to all, modify if needed

        duration = datetime.now() - t0
        print(f"\n{'=' * 65}")
        print(f"📊 DONE | Duration: {duration}")
        print(f"{'=' * 65}")

    except Exception as e:
        print(f"\n❌ Fatal: {e}")
        import traceback
        traceback.print_exc()
        if all_listings:
            try:
                export(all_listings, filters)
            except: pass
    finally:
        print("\n🔚 Closing browser...")
        driver.quit()


if __name__ == "__main__":
    main()
