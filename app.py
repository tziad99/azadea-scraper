import re, time, io, colorsys, subprocess, os
import requests
from bs4 import BeautifulSoup
from PIL import Image
from collections import Counter
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import streamlit as st

# Install Playwright's Chromium browser if not already present.
# Runs once on cold start; subsequent runs are instant (already cached).
@st.cache_resource(show_spinner="Installing browser (first run only)...")
def install_playwright_browser():
    result = subprocess.run(
        ["playwright", "install", "chromium", "--with-deps"],
        capture_output=True, text=True
    )
    return result.returncode

install_playwright_browser()
from playwright.sync_api import sync_playwright

# ── PAGE CONFIG ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Azadea Colour Scraper",
    page_icon="🎨",
    layout="centered",
)

st.markdown("""
<style>
  .block-container { max-width: 780px; padding-top: 2rem; }
  .stTextInput > div > div > input { font-size: 13px; }
  div[data-testid="stMetricValue"] { font-size: 2rem; font-weight: 700; }
  .result-table { font-size: 13px; }
  .chip {
    display: inline-block;
    padding: 2px 10px;
    border-radius: 99px;
    font-size: 12px;
    font-weight: 600;
    background: #e8f0fb;
    color: #1e40af;
  }
</style>
""", unsafe_allow_html=True)

# ── HEADERS ───────────────────────────────────────────────────────────────────
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
    "Referer": "https://www.azadea.com/en/",
}
IMG_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36",
    "Referer": "https://www.azadea.com/en/",
    "Accept": "image/webp,image/apng,image/*,*/*;q=0.8",
}
SKU_RE = re.compile(r"/(\d+_\d+_\d+)(?:_|-|\.html|\?|$)")

NEXT_SELECTORS = [
    "li.page-next a", "a.page-next",
    "[aria-label='Next']", "[aria-label='Next Page']",
    ".pagination .next a", ".pagination-next a",
    "a[rel='next']", ".next-page a",
]

# ── COLOUR PALETTE ────────────────────────────────────────────────────────────
COLOUR_KEYWORDS = {
    "black": "Black", "noir": "Black",
    "white": "White", "blanc": "White",
    "dark grey": "Dark Grey", "dark gray": "Dark Grey", "charcoal": "Dark Grey",
    "grey": "Grey", "gray": "Grey", "silver": "Grey",
    "red": "Red", "crimson": "Red", "scarlet": "Red",
    "burgundy": "Red", "wine": "Red", "maroon": "Red",
    "orange": "Orange", "coral": "Orange", "salmon": "Orange",
    "yellow": "Yellow", "gold": "Yellow", "mustard": "Yellow",
    "alpine green": "Green", "forest green": "Green", "olive": "Green",
    "khaki": "Green", "lime": "Green", "sage": "Green", "green": "Green",
    "turquoise": "Teal", "aqua": "Teal", "cyan": "Teal", "teal": "Teal",
    "sky blue": "Blue", "royal blue": "Blue", "cobalt": "Blue",
    "electric blue": "Blue", "azure": "Blue", "blue": "Blue",
    "navy blue": "Navy", "navy": "Navy", "midnight": "Navy", "indigo": "Navy",
    "purple": "Purple", "violet": "Purple", "lavender": "Purple", "lilac": "Purple",
    "fuchsia": "Pink", "magenta": "Pink", "blush": "Pink", "rose": "Pink", "pink": "Pink",
    "chocolate": "Brown", "caramel": "Brown", "tan": "Brown", "copper": "Brown", "brown": "Brown",
    "cream": "Beige", "ivory": "Beige", "nude": "Beige", "sand": "Beige",
    "natural": "Beige", "beige": "Beige",
    "multicolour": "Multicolour", "multicolor": "Multicolour", "multi": "Multicolour",
}
SORTED_KW = sorted(COLOUR_KEYWORDS.keys(), key=len, reverse=True)
COMPATIBLE = {
    ("Navy", "Blue"), ("Blue", "Navy"),
    ("Dark Grey", "Grey"), ("Grey", "Dark Grey"),
    ("Dark Grey", "Black"), ("Black", "Dark Grey"),
    ("Teal", "Blue"), ("Teal", "Green"),
    ("Orange", "Brown"), ("Brown", "Orange"),
    ("Beige", "Brown"), ("Brown", "Beige"),
    ("Pink", "Red"), ("Red", "Pink"),
}


# ── PIXEL COLOUR ──────────────────────────────────────────────────────────────
def classify_pixel(r, g, b):
    h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
    h_deg = h * 360
    if r > 230 and g > 230 and b > 230: return None
    if s < 0.25 and v > 0.55:           return None
    if s < 0.12:
        if v < 0.20: return "Black"
        if v < 0.45: return "Dark Grey"
        return "Grey"
    if v < 0.18: return "Black"
    if 15 <= h_deg <= 50:
        if v < 0.55:               return "Brown"
        if s < 0.55 and v < 0.88:  return "Beige"
    if 200 <= h_deg <= 260 and v < 0.42: return "Navy"
    if h_deg < 15 or h_deg >= 345: return "Red"
    if h_deg < 50:  return "Orange"
    if h_deg < 70:  return "Yellow"
    if h_deg < 155: return "Green"
    if h_deg < 200: return "Teal"
    if h_deg < 260: return "Blue"
    if h_deg < 290: return "Purple"
    if h_deg < 345: return "Pink" if (s > 0.4 and v > 0.55) else "Red"
    return "Unknown"


def dominant_colour_from_image(img_url):
    try:
        r = requests.get(img_url, headers=IMG_HEADERS, timeout=12)
        if r.status_code != 200 or "image" not in r.headers.get("Content-Type", ""):
            return "Unknown"
        img = Image.open(io.BytesIO(r.content)).convert("RGB")
        w, h = img.size
        crop = img.crop((int(w * .20), int(h * .20), int(w * .80), int(h * .80))).resize((80, 80))
        pixels = np.array(crop).reshape(-1, 3)
        colours = [classify_pixel(int(r), int(g), int(b)) for r, g, b in pixels]
        colours = [c for c in colours if c]
        if not colours:
            pixels2 = np.array(img.resize((80, 80))).reshape(-1, 3)
            colours = [classify_pixel(int(r), int(g), int(b)) for r, g, b in pixels2]
            colours = [c for c in colours if c]
        return Counter(colours).most_common(1)[0][0] if colours else "Unknown"
    except Exception:
        return "Unknown"


# ── TITLE COLOUR ──────────────────────────────────────────────────────────────
def extract_colour_from_title(title):
    tl = title.lower()
    for kw in SORTED_KW:
        if re.search(r"\b" + re.escape(kw) + r"\b", tl):
            return COLOUR_KEYWORDS[kw]
    return "Unknown"


def match_flag(pixel, title):
    if title == "Unknown":           return "❓"
    if pixel == title:               return "✅"
    if (pixel, title) in COMPATIBLE: return "✅"
    return "❌"


# ── PDP SCRAPING ──────────────────────────────────────────────────────────────
def get_first_image_url(soup):
    for img in soup.find_all("img", alt=True):
        src = img.get("src", "") or img.get("data-src", "")
        if "image number 0" in img["alt"].lower() and "media.azadea.com" in src:
            return src.split("?")[0]
    for img in soup.find_all("img", src=True):
        src = img["src"]
        if "media.azadea.com" in src and "__101__" in src:
            return src.split("?")[0]
    for img in soup.find_all("img", src=True):
        if "media.azadea.com" in img["src"]:
            return img["src"].split("?")[0]
    return None


def scrape_pdp(url):
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "lxml")
        h1 = soup.find("h1")
        name = h1.get_text(strip=True) if h1 else ""
        if not name:
            t = soup.find("title")
            name = t.get_text(strip=True).split("|")[0].strip() if t else ""
        return name, get_first_image_url(soup)
    except Exception:
        return "Error", None


# ── PLAYWRIGHT: GET ALL PRODUCT LINKS ─────────────────────────────────────────
def get_all_product_links(url, status_text):
    seen_skus, product_links = set(), []
    page_num = 1

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36",
            viewport={"width": 1280, "height": 900},
        )
        page = context.new_page()
        status_text.text("🌐 Opening listing page...")
        page.goto(url, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(3000)

        while True:
            status_text.text(f"📄 Page {page_num}: scrolling to load all products...")
            last_height = page.evaluate("document.body.scrollHeight")
            for _ in range(30):
                page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                page.wait_for_timeout(1800)
                new_height = page.evaluate("document.body.scrollHeight")
                if new_height == last_height:
                    break
                last_height = new_height

            soup = BeautifulSoup(page.content(), "lxml")
            new_count = 0
            for a in soup.find_all("a", href=True):
                href = a["href"]
                if not href.startswith("http"):
                    href = "https://www.azadea.com" + href
                m = SKU_RE.search(href)
                if m and ".html" in href:
                    sku = m.group(1)
                    if sku not in seen_skus:
                        seen_skus.add(sku)
                        product_links.append((sku, href))
                        new_count += 1

            status_text.text(f"📄 Page {page_num}: found +{new_count} products (total: {len(product_links)})")

            # Try to click Next page
            clicked = False
            page.evaluate("window.scrollTo(0, 0)")
            page.wait_for_timeout(800)
            for sel in NEXT_SELECTORS:
                try:
                    els = page.query_selector_all(sel)
                    for el in els:
                        if not el.is_visible(): continue
                        cls = el.get_attribute("class") or ""
                        aria_dis = el.get_attribute("aria-disabled") or ""
                        if "disabled" in cls.lower() or aria_dis == "true": continue
                        el.scroll_into_view_if_needed()
                        page.wait_for_timeout(400)
                        el.click()
                        clicked = True
                        break
                    if clicked: break
                except Exception:
                    continue

            if not clicked:
                break
            page.wait_for_timeout(3000)
            page_num += 1

        browser.close()

    return product_links


# ── EXCEL EXPORT ──────────────────────────────────────────────────────────────
def build_xlsx(results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Colours"
    hdr_font   = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    hdr_fill   = PatternFill("solid", start_color="1F4E79")
    hdr_align  = Alignment(horizontal="center", vertical="center")
    cell_align = Alignment(horizontal="left", vertical="center")
    ctr_align  = Alignment(horizontal="center", vertical="center")
    thin       = Side(style="thin", color="D0D0D0")
    border     = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt_fill   = PatternFill("solid", start_color="EBF3FB")
    miss_fill  = PatternFill("solid", start_color="FDECEA")
    headers    = ["#", "SKU", "Product Name", "Pixel Colour", "Title Colour", "Match", "Image URL", "Product URL"]
    col_widths = [5,    22,    45,             16,             16,             8,       55,          60]
    ws.row_dimensions[1].height = 28
    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, hdr_align, border
        ws.column_dimensions[get_column_letter(ci)].width = w
    for ri, item in enumerate(results, 2):
        is_miss  = item["match"] == "❌"
        row_fill = miss_fill if is_miss else (alt_fill if ri % 2 == 0 else None)
        row = [ri-1, item["sku"], item["name"], item["pixel_colour"],
               item["title_colour"], item["match"], item["img_url"], item["url"]]
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.font   = Font(name="Arial", size=10)
            c.border = border
            c.alignment = ctr_align if ci == 6 else cell_align
            if row_fill: c.fill = row_fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ── UI ────────────────────────────────────────────────────────────────────────
st.title("🎨 Azadea Colour Scraper")
st.caption("Scrapes every product on a listing page — pixel colour detection + title match verification")

st.divider()

url_input = st.text_input(
    "Listing Page URL",
    placeholder="https://www.azadea.com/en/sports/all-sports/skates-and-scooters/skateboarding?prefn1=refinementColor&prefv1=Miscellaneous",
)

run = st.button("▶ Run Scraper", type="primary", disabled=not url_input)

if run and url_input:
    if not url_input.startswith("https://www.azadea.com"):
        st.error("Please enter a valid azadea.com URL.")
    else:
        status   = st.empty()
        progress = st.progress(0)

        # Phase 1: collect all links
        with st.spinner(""):
            try:
                product_links = get_all_product_links(url_input, status)
            except Exception as e:
                st.error(f"Failed to load listing page: {e}")
                st.stop()

        total = len(product_links)
        if total == 0:
            st.error("No products found. Check the URL — the page may require a different format.")
            st.stop()

        status.text(f"✅ Found {total} products. Analysing each one...")
        progress.progress(5)

        results = []
        for i, (sku, link) in enumerate(product_links):
            status.text(f"🔍 [{i+1}/{total}] Scraping {sku}...")
            progress.progress(5 + int(92 * (i / total)))

            name, img_url   = scrape_pdp(link)
            pixel_colour    = dominant_colour_from_image(img_url) if img_url else "No image"
            title_colour    = extract_colour_from_title(name)
            flag            = match_flag(pixel_colour, title_colour)

            results.append({
                "sku": sku, "name": name,
                "pixel_colour": pixel_colour, "title_colour": title_colour,
                "match": flag, "img_url": img_url or "", "url": link,
            })
            time.sleep(0.2)

        progress.progress(100)
        status.empty()

        # ── SUMMARY METRICS ───────────────────────────────────────────────────
        matches    = sum(1 for r in results if r["match"] == "✅")
        mismatches = sum(1 for r in results if r["match"] == "❌")
        unknowns   = sum(1 for r in results if r["match"] == "❓")

        st.divider()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total", total)
        c2.metric("✅ Match", matches)
        c3.metric("❌ Mismatch", mismatches)
        c4.metric("❓ No title colour", unknowns)

        # ── RESULTS TABLE ─────────────────────────────────────────────────────
        st.subheader("Results")

        filter_opt = st.radio(
            "Show",
            ["All", "❌ Mismatches only", "✅ Matches only"],
            horizontal=True,
        )

        filtered = results
        if filter_opt == "❌ Mismatches only":
            filtered = [r for r in results if r["match"] == "❌"]
        elif filter_opt == "✅ Matches only":
            filtered = [r for r in results if r["match"] == "✅"]

        for r in filtered:
            bg = "#fff5f5" if r["match"] == "❌" else "#f8fbff"
            st.markdown(f"""
            <div style="background:{bg};border-radius:8px;padding:10px 14px;margin-bottom:6px;border:1px solid #e5eaf0;font-size:13px;">
              <b>{r['sku']}</b> &nbsp;·&nbsp; {r['match']} &nbsp;
              <span class="chip">{r['pixel_colour']}</span> pixel &nbsp;|&nbsp;
              <span class="chip">{r['title_colour']}</span> title<br>
              <span style="color:#6b7a8d">{r['name']}</span>
            </div>
            """, unsafe_allow_html=True)

        # ── DOWNLOAD ──────────────────────────────────────────────────────────
        st.divider()
        xlsx_buf = build_xlsx(results)
        st.download_button(
            label="⬇️ Download Excel Report",
            data=xlsx_buf,
            file_name="azadea_colours.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
