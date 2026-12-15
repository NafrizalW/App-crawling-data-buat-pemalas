"""Modul scrapper: semua fungsi untuk MENGAMBIL data mentah dari web / file.

Logika diambil apa adanya dari app_scraping.py. Modul ini tidak memakai
streamlit, jadi bisa dipanggil dari app.py maupun skrip lain.
"""

from io import StringIO
import json
import re
from urllib.parse import urlparse

from bs4 import BeautifulSoup
from lxml import html
import pandas as pd
import requests

try:
  from playwright.sync_api import sync_playwright

  PLAYWRIGHT_AVAILABLE = True
except ImportError:
  PLAYWRIGHT_AVAILABLE = False

DEFAULT_HEADERS = {
    "User-Agent": (
        "PTIKPolbanScraper/1.0 (https://polban.ac.id;"
        " student-project@polban.ac.id)"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
    ),
    "Accept-Language": "id,en-US;q=0.9,en;q=0.8",
}

RESTRICTED_DOMAINS = (
    "linkedin.com",
    "instagram.com",
    "tiktok.com",
    "threads.net",
    "x.com",
    "twitter.com",
    "facebook.com",
)

# Preset Tab 3 (URL halaman + definisi kolom: (nama, selektor, atribut CSS)).
PRESETS = {
    "Preset 1: Books to Scrape (books.toscrape.com)": {
        "base_url": "https://books.toscrape.com/catalogue/page-{}.html",
        "XPath": [
            ("Judul", "//article[@class='product_pod']/h3/a/@title", ""),
            ("Harga_Mentah", "//p[@class='price_color']/text()", ""),
            ("Rating_Mentah", "//article[@class='product_pod']/p/@class", ""),
            ("Tautan_Relatif", "//article[@class='product_pod']/h3/a/@href", ""),
        ],
        "CSS": [
            ("Judul", "article.product_pod h3 a", "title"),
            ("Harga_Mentah", "article.product_pod p.price_color", ""),
            ("Rating_Mentah", "article.product_pod p.star-rating", "class"),
            ("Tautan_Relatif", "article.product_pod h3 a", "href"),
        ],
    },
    "Preset 2: Quotes to Scrape (quotes.toscrape.com)": {
        "base_url": "https://quotes.toscrape.com/page/{}/",
        "XPath": [
            ("Kutipan", "//span[@class='text']/text()", ""),
            ("Penulis", "//small[@class='author']/text()", ""),
            ("Tags", "//div[@class='tags']/meta/@content", ""),
        ],
        "CSS": [
            ("Kutipan", "div.quote span.text", ""),
            ("Penulis", "div.quote small.author", ""),
            ("Tags", "div.quote div.tags meta.keywords", "content"),
        ],
    },
}

def is_restricted_social_url(url: str) -> bool:
  host = urlparse(url.strip()).netloc.lower()
  return any(domain in host for domain in RESTRICTED_DOMAINS)


def fetch_html_content(
    url: str,
    use_browser: bool = False,
    wait_sec: float = 2.0,
    custom_ua: str = "",
) -> str:
  headers = DEFAULT_HEADERS.copy()
  if custom_ua.strip():
    headers["User-Agent"] = custom_ua.strip()

  if use_browser:
    if not PLAYWRIGHT_AVAILABLE:
      raise RuntimeError(
          "Playwright belum terinstal. Jalankan: `pip install playwright` lalu"
          " `python -m playwright install chromium`."
      )
    with sync_playwright() as p:
      browser = p.chromium.launch(headless=True)
      try:
        context = browser.new_context(user_agent=headers["User-Agent"])
        page = context.new_page()
        page.goto(url, wait_until="domcontentloaded", timeout=30000)
        if wait_sec > 0:
          page.wait_for_timeout(int(wait_sec * 1000))
        return page.content()
      finally:
        browser.close()

  res = requests.get(url, headers=headers, timeout=15)
  res.raise_for_status()
  return res.text


def extract_by_selector(
    html_text: str, expr: str, syntax: str = "XPath", attr_name: str = ""
) -> list[str]:
  expr = expr.strip()
  if not expr:
    return []

  if syntax == "XPath":
    tree = html.fromstring(html_text)
    vals = tree.xpath(expr)
    return [str(v).strip() for v in vals if str(v).strip()]

  soup = BeautifulSoup(html_text, "html.parser")
  nodes = soup.select(expr)
  results = []
  for node in nodes:
    if attr_name.strip():
      val = node.get(attr_name.strip(), "")
      if isinstance(val, list):
        val = " ".join(str(x) for x in val)
      s = str(val).strip()
    else:
      s = re.sub(r"\s+", " ", node.get_text(" ", strip=True)).strip()
    if s:
      results.append(s)
  return results


def build_robots_url(url: str) -> str | None:
  """Tab 1: ubah URL apa pun jadi URL robots.txt. None jika URL tidak valid."""
  raw_url = url.strip()
  if not raw_url.startswith(("http://", "https://")):
    raw_url = "https://" + raw_url

  parsed = urlparse(raw_url)
  if not parsed.netloc:
    return None
  return f"{parsed.scheme}://{parsed.netloc}/robots.txt"


def fetch_robots_txt(robots_url: str) -> requests.Response:
  """Tab 1: ambil robots.txt. Cek status_code di pemanggil (200/404/403)."""
  return requests.get(robots_url, headers=DEFAULT_HEADERS, timeout=10)


def fetch_html_tables(url: str, use_browser: bool = False) -> list[pd.DataFrame]:
  """Tab 2: ambil semua <table> dari halaman (seperti =IMPORTHTML)."""
  html_src = fetch_html_content(url.strip(), use_browser=use_browser)
  return pd.read_html(StringIO(html_src))


def fetch_json_payload(json_url: str, record_path: str = "", custom_ua: str = ""):
  """Tab 3 (JSON): ambil JSON publik lalu turun ke key `a.b.c` bila diisi."""
  headers = DEFAULT_HEADERS.copy()
  if custom_ua.strip():
    headers["User-Agent"] = custom_ua.strip()
  resp = requests.get(json_url.strip(), headers=headers, timeout=15)
  resp.raise_for_status()
  payload = resp.json()
  if record_path.strip():
    for k in record_path.strip().split("."):
      payload = payload[k]
  return payload


def get_preset_col_defs(preset: str, syntax: str) -> tuple[str, list]:
  """Tab 3: kembalikan (base_url, col_defs) untuk preset Books/Quotes."""
  cfg = PRESETS[preset]
  return cfg["base_url"], cfg[syntax]


def build_page_url(base_url: str, page: int) -> str:
  """Tab 3: isi `{}` di URL dengan nomor halaman (jika ada)."""
  return base_url.strip().format(page) if "{}" in base_url else base_url.strip()


def scrape_page_rows(
    html_content: str, col_defs: list, syntax: str, target_url: str
) -> tuple[list[dict], list[int]]:
  """Tab 3: ekstrak 1 halaman jadi list baris.

  Mengembalikan (rows, lengths). `lengths` = jumlah elemen tiap kolom; jika
  isinya tidak sama, pemanggil sebaiknya menampilkan peringatan selektor.
  """
  extracted = {}
  lengths = []
  for col_name, expr, attr_name in col_defs:
    vals = extract_by_selector(
        html_content, expr, syntax=syntax, attr_name=attr_name
    )
    extracted[col_name] = vals
    lengths.append(len(vals))

  rows = []
  min_len = min(lengths) if lengths else 0
  for i in range(min_len):
    row = {c[0]: extracted[c[0]][i] for c in col_defs}
    row["Sumber_URL"] = target_url
    rows.append(row)
  return rows, lengths


def scrape_job_titles_and_links(
    job_url: str,
    title_selector: str,
    link_selector: str,
    syntax: str = "XPath",
    use_browser: bool = False,
) -> tuple[list[str], list[str]]:
  """Tab 5 (A): ambil daftar judul lowongan dan tautannya dari satu halaman."""
  html_src = fetch_html_content(
      job_url.strip(), use_browser=use_browser, wait_sec=2.0
  )
  titles = extract_by_selector(html_src, title_selector, syntax=syntax)
  links = extract_by_selector(
      html_src,
      link_selector,
      syntax=syntax,
      attr_name=("href" if syntax == "CSS" else ""),
  )
  return titles, links


def read_uploaded_file(uploaded_file) -> pd.DataFrame:
  """Tab 5 (C): baca file .csv / .xlsx / .json jadi DataFrame mentah."""
  name_lower = uploaded_file.name.lower()
  if name_lower.endswith(".csv"):
    df_up = pd.read_csv(uploaded_file)
  elif name_lower.endswith(".xlsx"):
    df_up = pd.read_excel(uploaded_file)
  else:
    data_json = json.load(uploaded_file)
    df_up = pd.DataFrame(data_json)
  return df_up
