from datetime import datetime
from io import BytesIO, StringIO
import json
import re
import time
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup
from lxml import html
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests
import streamlit as st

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

KNOWN_CITIES = [
    "Jakarta",
    "Bandung",
    "Tangerang",
    "Yogyakarta",
    "Bogor",
    "Bali",
    "Surabaya",
    "Bekasi",
    "Semarang",
    "Solo",
    "Medan",
    "Makassar",
    "Depok",
    "Malang",
    "Remote",
]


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


def detect_work_mode(text: str) -> str:
  t = text.lower()
  if "hybrid" in t:
    return "Hybrid"
  if "wfh" in t or "work from home" in t or "remote" in t:
    return "WFH"
  if "wfo" in t or "work from office" in t or "onsite" in t or "on-site" in t:
    return "WFO"
  return "Tidak Disebutkan"


def detect_city(text: str) -> str:
  for city in KNOWN_CITIES:
    if re.search(rf"\b{re.escape(city)}\b", text, flags=re.IGNORECASE):
      return city
  return "Tidak Disebutkan"


def detect_salary(text: str) -> str:
  patterns = [
      (
          r"(?:rp\.?\s*\d[\d\.,]*(?:\s*(?:jt|juta|rb|ribu|k|m))?(?:\s*[-–]\s*rp?\.?\s*\d[\d\.,]*(?:\s*(?:jt|juta|rb|ribu|k|m))?)?)"
      ),
      r"(?:\$\s*\d[\d\.,]*k?(?:\s*[-–]\s*\$?\s*\d[\d\.,]*k?)?)",
  ]
  for pat in patterns:
    m = re.search(pat, text, flags=re.IGNORECASE)
    if m:
      return re.sub(r"\s+", " ", m.group(0)).strip()
  return "Tidak Transparan"


def parse_raw_job_posts(raw_text: str, platform_label: str) -> pd.DataFrame:
  blocks = [
      b.strip()
      for b in re.split(r"\n\s*\n+|\n-{3,}\n", raw_text.strip())
      if b.strip()
  ]
  rows = []
  now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

  for idx, block in enumerate(blocks, start=1):
    lines = [
        re.sub(r"\s+", " ", ln).strip()
        for ln in block.splitlines()
        if ln.strip()
    ]
    first_line = lines[0] if lines else f"Lowongan {idx}"

    posisi = first_line
    perusahaan = "Tidak Disebutkan"
    if " - " in first_line:
      parts = first_line.split(" - ", 1)
      posisi, perusahaan = parts[0].strip(), parts[1].strip()
    elif " @ " in first_line:
      parts = first_line.split(" @ ", 1)
      posisi, perusahaan = parts[0].strip(), parts[1].strip()

    rows.append({
        "Posisi": posisi[:120],
        "Perusahaan": perusahaan[:100],
        "Wilayah": detect_city(block),
        "Sistem_Kerja": detect_work_mode(block),
        "Info_Gaji": detect_salary(block),
        "Sumber_Platform": platform_label,
        "Ringkasan_Post": " | ".join(lines[:3])[:240],
        "Tanggal_Ambil": now_str,
    })

  return pd.DataFrame(rows)


def flatten_dataframe(df: pd.DataFrame) -> pd.DataFrame:
  out = df.reset_index(drop=True).copy()

  if isinstance(out.columns, pd.MultiIndex):
    new_cols = []
    for idx, col_tuple in enumerate(out.columns):
      parts = []
      for item in col_tuple:
        s = str(item).strip()
        if s and not s.startswith("Unnamed:") and s not in parts:
          parts.append(s)
      col_name = " - ".join(parts) if parts else f"Kolom_{idx + 1}"
      new_cols.append(col_name)
    out.columns = new_cols
  else:
    out.columns = [
        str(c).strip() if str(c).strip() else f"Kolom_{i + 1}"
        for i, c in enumerate(out.columns)
    ]

  seen = {}
  unique_cols = []
  for c in out.columns:
    if c not in seen:
      seen[c] = 0
      unique_cols.append(c)
    else:
      seen[c] += 1
      unique_cols.append(f"{c}_{seen[c] + 1}")
  out.columns = unique_cols

  for col in out.columns:
    if out[col].dtype == object:
      out[col] = (
          out[col]
          .astype(str)
          .str.replace(r"\s+", " ", regex=True)
          .str.strip()
          .replace({"nan": "", "None": ""})
      )

  return out


def prepare_excel_safe_df(df: pd.DataFrame) -> pd.DataFrame:
  """Mengubah string angka murni menjadi angka agar tidak muncul sebagai notasi ilmiah aneh di Excel."""
  safe = df.reset_index(drop=True).copy()
  for col in safe.columns:
    if safe[col].dtype == object:
      cleaned_vals = safe[col].astype(str).str.replace(",", "", regex=False).str.strip()
      non_empty = cleaned_vals[cleaned_vals != ""]
      if len(non_empty) > 0 and non_empty.str.fullmatch(r"-?\d+(\.\d+)?").all():
        num_series = pd.to_numeric(cleaned_vals, errors="coerce")
        if (num_series.dropna() % 1 == 0).all():
          safe[col] = num_series.astype("Int64")
        else:
          safe[col] = num_series.astype(float)
  return safe


def build_excel_bytes(
    df_data: pd.DataFrame, df_kamus: pd.DataFrame, meta: dict
) -> bytes:
  output = BytesIO()

  df_etika = pd.DataFrame([{
      "Sumber_URL": meta.get("url", "-"),
      "Metode_Pengambilan": meta.get("metode", "-"),
      "Tanggal_Ambil": meta.get("tanggal", "-"),
      "Data_Publik": "Ya (Tanpa login/paywall)",
      "Data_Pribadi": "Tidak diambil",
      "Jeda_Permintaan": "Diterapkan (aman untuk server)",
  }])

  df_data_excel = prepare_excel_safe_df(df_data)

  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df_data_excel.to_excel(writer, sheet_name="Data_Bersih", index=False)
    df_kamus.to_excel(writer, sheet_name="Kamus_Data", index=False)
    df_etika.to_excel(writer, sheet_name="P1_Etika", index=False)

    wb = writer.book
    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    zebra_fill = PatternFill(
        start_color="F2F6FA", end_color="F2F6FA", fill_type="solid"
    )
    header_font = Font(bold=True, color="FFFFFF", size=11)
    cell_font = Font(size=10)
    thin_side = Side(border_style="thin", color="D0D7DE")
    cell_border = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )

    for sheet_name in wb.sheetnames:
      ws = wb[sheet_name]
      ws.freeze_panes = "A2"
      ws.auto_filter.ref = ws.dimensions

      for row_idx, row in enumerate(ws.iter_rows(), start=1):
        for cell in row:
          cell.border = cell_border
          if row_idx == 1:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
          else:
            cell.font = cell_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if row_idx % 2 == 0:
              cell.fill = zebra_fill
            if isinstance(cell.value, int) and not isinstance(cell.value, bool):
              cell.number_format = "#,##0"

      for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
          val = str(cell.value or "")
          max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)

  return output.getvalue()


def init_custom_columns(num_cols: int = 4):
  if "custom_cols" not in st.session_state:
    st.session_state["custom_cols"] = [
        {"name": f"Kolom_{i + 1}", "expr": "", "attr": ""}
        for i in range(10)
    ]
  while len(st.session_state["custom_cols"]) < max(num_cols, 10):
    idx = len(st.session_state["custom_cols"]) + 1
    st.session_state["custom_cols"].append(
        {"name": f"Kolom_{idx}", "expr": "", "attr": ""}
    )


st.set_page_config(page_title="Web Scraper PTIK - Pertemuan 13", layout="wide")

st.title("🕷️ Aplikasi Web Scraping & Data Cleaning")
st.caption(
    "Berdasarkan Modul Pertemuan 13: Pengumpulan Data dari Web (D3 Teknik"
    " Informatika, Polban)"
)

with st.sidebar:
  st.header("📋 Alur Web Scraping")
  st.markdown("""
    1. **Tentukan kebutuhan data**
    2. **Cek etika dan izin (`robots.txt`)** ⚠️
    3. **Temukan sumber**
    4. **Identifikasi elemen (Inspect)**
    5. **Ambil data dengan tool**
    6. **Bersihkan dan simpan**
    7. **Dokumentasikan sumber** ⚠️
    """)
  st.caption(
      "Mode Browser Playwright:"
      f" {'✅ Aktif' if PLAYWRIGHT_AVAILABLE else '⚠️ Belum terinstal (pakai HTTP/CSS/XPath)'}"
  )
  st.info(
      "Target Tugas Mandiri: Minimal **100 baris** dan **4 kolom** bermakna,"
      " bersih, serta terdokumentasi."
  )

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1️⃣ P1: Cek Etika & robots.txt",
    "2️⃣ P3: Scraping Tabel (IMPORTHTML)",
    "3️⃣ P4: Scraping Elemen / CSS / XPath",
    "4️⃣ P5-P6: Bersihkan, Kamus Data & Export",
    "5️⃣ Lowongan Pekerjaan (Multi-Sumber)",
])

if "scraped_df" not in st.session_state:
  st.session_state["scraped_df"] = None
if "source_meta" not in st.session_state:
  st.session_state["source_meta"] = {}

with tab1:
  st.subheader("Cek Etika & Izin Situs (`robots.txt`)")
  st.write(
      "Langkah ini wajib dilakukan sebelum mengambil data untuk memastikan"
      " kepatuhan terhadap aturan situs."
  )

  url_etika = st.text_input(
      "Masukkan URL Situs Target:", value="https://en.wikipedia.org/"
  )

  if st.button("Cek robots.txt"):
    raw_url = url_etika.strip()
    if not raw_url.startswith(("http://", "https://")):
      raw_url = "https://" + raw_url

    parsed = urlparse(raw_url)
    if not parsed.netloc:
      st.error(
          "Format URL tidak valid. Contoh yang benar:"
          " `https://en.wikipedia.org/`"
      )
    else:
      robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
      st.write(f"Mengakses: `{robots_url}`")
      try:
        res = requests.get(robots_url, headers=DEFAULT_HEADERS, timeout=10)
        if res.status_code == 200:
          st.success("✅ File `robots.txt` ditemukan!")
          st.code(res.text, language="text")
        elif res.status_code == 404:
          st.warning(
              "⚠️ File `robots.txt` tidak ditemukan (404). Tetap periksa Terms"
              " of Service (ToS) dan hindari data pribadi."
          )
        elif res.status_code == 403:
          st.error(
              "🚫 Situs mengembalikan Status Code 403 (Forbidden). Akses skrip"
              " diblokir oleh server/anti-bot; buka langsung di browser atau"
              " pilih sumber publik lain."
          )
        else:
          st.error(
              f"Gagal mengakses robots.txt (Status Code: {res.status_code})"
          )
      except Exception as e:
        st.error(f"Terjadi kesalahan koneksi: {e}")

  st.markdown("---")
  st.markdown("**Checklist Etika:**")
  c1, c2, c3 = st.columns(3)
  c1.checkbox("Data bersifat publik (tanpa login/paywall)", value=True)
  c2.checkbox("Tidak mengambil data pribadi (nama, kontak, akun)", value=True)
  c3.checkbox(
      "Memberi jeda antar permintaan (tidak membebani server)", value=True
  )

with tab2:
  st.subheader("Ambil Tabel dari Halaman Web (Seperti `=IMPORTHTML`)")
  url_tabel = st.text_input(
      "URL Halaman yang Memuat Tabel (Contoh: Wikipedia):",
      value="https://id.wikipedia.org/wiki/Daftar_provinsi_di_Indonesia",
  )
  use_browser_t2 = st.checkbox(
      "Render lewat Browser Playwright (jika tabel dimuat JavaScript)",
      value=False,
      key="t2_browser",
  )

  if st.button("Cari Semua Tabel di URL"):
    try:
      html_src = fetch_html_content(
          url_tabel.strip(), use_browser=use_browser_t2
      )
      tables = pd.read_html(StringIO(html_src))
      st.session_state["found_tables"] = tables
      st.success(f"Ditemukan **{len(tables)}** tabel pada halaman tersebut!")
    except Exception as e:
      st.error(
          "Gagal mengambil tabel. Pastikan halaman memiliki tag `<table>` HTML"
          f" atau aktifkan Playwright jika memakai JS. Error: {e}"
      )

  if "found_tables" in st.session_state and st.session_state["found_tables"]:
    tables = st.session_state["found_tables"]
    idx = st.number_input(
        "Pilih Indeks Tabel (mulai dari 1):",
        min_value=1,
        max_value=len(tables),
        value=1,
    )
    selected_df = flatten_dataframe(tables[idx - 1])
    st.dataframe(selected_df.head(20), use_container_width=True)
    st.caption(
        f"Total baris: {len(selected_df)} | Total kolom:"
        f" {len(selected_df.columns)}"
    )

    if st.button("Gunakan Tabel Ini untuk Dibersihkan ➡️"):
      st.session_state["scraped_df"] = selected_df
      st.session_state["source_meta"] = {
          "url": url_tabel,
          "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
          "metode": f"HTML Table (Indeks {idx})",
      }
      st.success("Data berhasil dikirim ke Tab 4 (Bersihkan & Export)!")

with tab3:
  st.subheader("Ambil Elemen Spesifik (XPath, CSS Selector, atau JSON Endpoint)")

  preset = st.selectbox(
      "Pilih Preset atau Mode Custom:",
      [
          "Custom Selector (XPath / CSS)",
          "Preset 1: Books to Scrape (books.toscrape.com)",
          "Preset 2: Quotes to Scrape (quotes.toscrape.com)",
          "JSON / Feed Endpoint Publik",
      ],
  )

  use_browser_t3 = st.checkbox(
      "Gunakan Browser Playwright (render JS)", value=False, key="t3_browser"
  )
  wait_js = st.slider(
      "Jeda tunggu render JS (detik, khusus Playwright):", 0.0, 8.0, 2.0, 0.5
  )
  custom_ua = st.text_input(
      "Custom User-Agent (opsional, kosongkan untuk default):", value=""
  )

  if preset == "JSON / Feed Endpoint Publik":
    json_url = st.text_input(
        "Masukkan URL JSON Publik:",
        value="https://jsonplaceholder.typicode.com/posts",
    )
    record_path = st.text_input(
        "Key / Path array di dalam JSON (kosongkan jika root sudah berupa list):",
        value="",
    )
    if st.button("Ambil Data JSON 🚀"):
      try:
        headers = DEFAULT_HEADERS.copy()
        if custom_ua.strip():
          headers["User-Agent"] = custom_ua.strip()
        resp = requests.get(json_url.strip(), headers=headers, timeout=15)
        resp.raise_for_status()
        payload = resp.json()
        if record_path.strip():
          for k in record_path.strip().split("."):
            payload = payload[k]
        df_json = flatten_dataframe(pd.DataFrame(payload))
        df_json["Sumber_URL"] = json_url.strip()
        st.session_state["scraped_df"] = df_json
        st.session_state["source_meta"] = {
            "url": json_url.strip(),
            "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "metode": "JSON Endpoint",
        }
        st.success(
            f"Berhasil mengambil {len(df_json)} baris dan {len(df_json.columns)}"
            " kolom JSON!"
        )
        st.dataframe(df_json.head(20), use_container_width=True)
      except Exception as e:
        st.error(f"Gagal mengambil/mem-parsing JSON: {e}")
  else:
    syntax_mode = st.radio(
        "Sintaks Selektor:", ["XPath", "CSS"], horizontal=True
    )

    if preset == "Preset 1: Books to Scrape (books.toscrape.com)":
      base_url = "https://books.toscrape.com/catalogue/page-{}.html"
      max_pages = st.slider(
          "Jumlah Halaman (1 halaman = 20 buku; pilih 5 halaman untuk 100"
          " baris):",
          1,
          10,
          5,
      )
      if syntax_mode == "XPath":
        col_defs = [
            ("Judul", "//article[@class='product_pod']/h3/a/@title", ""),
            ("Harga_Mentah", "//p[@class='price_color']/text()", ""),
            ("Rating_Mentah", "//article[@class='product_pod']/p/@class", ""),
            ("Tautan_Relatif", "//article[@class='product_pod']/h3/a/@href", ""),
        ]
      else:
        col_defs = [
            ("Judul", "article.product_pod h3 a", "title"),
            ("Harga_Mentah", "article.product_pod p.price_color", ""),
            ("Rating_Mentah", "article.product_pod p.star-rating", "class"),
            ("Tautan_Relatif", "article.product_pod h3 a", "href"),
        ]
    elif preset == "Preset 2: Quotes to Scrape (quotes.toscrape.com)":
      base_url = "https://quotes.toscrape.com/page/{}/"
      max_pages = st.slider(
          "Jumlah Halaman (1 halaman = 10 kutipan; pilih 10 halaman untuk 100"
          " baris):",
          1,
          10,
          10,
      )
      if syntax_mode == "XPath":
        col_defs = [
            ("Kutipan", "//span[@class='text']/text()", ""),
            ("Penulis", "//small[@class='author']/text()", ""),
            ("Tags", "//div[@class='tags']/meta/@content", ""),
        ]
      else:
        col_defs = [
            ("Kutipan", "div.quote span.text", ""),
            ("Penulis", "div.quote small.author", ""),
            ("Tags", "div.quote div.tags meta.keywords", "content"),
        ]
    else:
      base_url = st.text_input(
          "URL Target (gunakan `{}` jika ada nomor halaman):",
          value="",
          placeholder="https://contoh-situs.com/halaman/{}/",
      )
      c_top1, c_top2, c_top3 = st.columns([2, 2, 2])
      max_pages = c_top1.number_input(
          "Jumlah Halaman:", min_value=1, max_value=30, value=1
      )
      num_custom_cols = c_top2.number_input(
          "Jumlah Kolom Custom:", min_value=1, max_value=10, value=4
      )
      init_custom_columns(int(num_custom_cols))

      if c_top3.button("Kosongkan Semua Kolom"):
        st.session_state["custom_cols"] = [
            {"name": f"Kolom_{i + 1}", "expr": "", "attr": ""}
            for i in range(10)
        ]
        st.rerun()

      st.caption(
          "Nama kolom, selektor, dan atribut CSS bisa Anda ubah bebas sesuai"
          " kebutuhan."
      )
      active_col_defs = []
      for i in range(int(num_custom_cols)):
        cfg = st.session_state["custom_cols"][i]
        ca, cb, cc = st.columns([2, 3, 2])
        col_n = ca.text_input(
            f"Nama Kolom {i + 1}", value=cfg["name"], key=f"cname_{i}"
        )
        col_e = cb.text_input(
            f"Selektor Kolom {i + 1}",
            value=cfg["expr"],
            placeholder=(
                "//div[@class='item']/h2/text()"
                if syntax_mode == "XPath"
                else "div.item h2"
            ),
            key=f"cexpr_{i}",
        )
        col_a = cc.text_input(
            f"Atribut CSS {i + 1} (opsional)",
            value=cfg["attr"],
            placeholder="href / title / src",
            key=f"cattr_{i}",
        )
        st.session_state["custom_cols"][i] = {
            "name": col_n,
            "expr": col_e,
            "attr": col_a,
        }
        if col_n.strip() and col_e.strip():
          active_col_defs.append((col_n.strip(), col_e.strip(), col_a.strip()))

      col_defs = active_col_defs

    delay = st.number_input(
        "Jeda antar permintaan (detik) - Etika Jaga Beban Server:",
        min_value=0.0,
        max_value=10.0,
        value=1.0,
    )

    if st.button("Mulai Crawling Data 🚀"):
      if not base_url.strip():
        st.error("URL Target belum diisi.")
      elif not col_defs:
        st.error("Isi minimal satu Nama Kolom dan Selektor terlebih dahulu.")
      else:
        all_rows = []
        progress_bar = st.progress(0)
        status_text = st.empty()

        for page in range(1, max_pages + 1):
          target_url = (
              base_url.strip().format(page)
              if "{}" in base_url
              else base_url.strip()
          )
          status_text.text(
              f"Mengambil halaman {page}/{max_pages}: {target_url}"
          )

          try:
            html_content = fetch_html_content(
                target_url,
                use_browser=use_browser_t3,
                wait_sec=wait_js,
                custom_ua=custom_ua,
            )

            extracted = {}
            lengths = []
            for col_name, expr, attr_name in col_defs:
              vals = extract_by_selector(
                  html_content, expr, syntax=syntax_mode, attr_name=attr_name
              )
              extracted[col_name] = vals
              lengths.append(len(vals))

            if len(set(lengths)) > 1:
              st.warning(
                  f"⚠️ Halaman {page}: Jumlah elemen antar kolom tidak sama"
                  f" ({dict(zip([c[0] for c in col_defs], lengths))}). Selektor"
                  " mungkin perlu dicek."
              )

            min_len = min(lengths) if lengths else 0
            for i in range(min_len):
              row = {c[0]: extracted[c[0]][i] for c in col_defs}
              row["Sumber_URL"] = target_url
              all_rows.append(row)

          except Exception as e:
            st.error(f"Error pada halaman {page}: {e}")

          progress_bar.progress(page / max_pages)
          if page < max_pages and delay > 0:
            time.sleep(delay)

        if all_rows:
          df_result = flatten_dataframe(pd.DataFrame(all_rows))
          st.session_state["scraped_df"] = df_result
          st.session_state["source_meta"] = {
              "url": base_url.strip(),
              "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
              "metode": f"{syntax_mode} Scraping ({max_pages} halaman)",
          }
          st.success(
              f"🎉 Berhasil mengumpulkan **{len(df_result)} baris** dan"
              f" **{len(df_result.columns)} kolom**!"
          )
          st.dataframe(df_result.head(20), use_container_width=True)
        else:
          st.warning(
              "Tidak ada data yang berhasil diekstrak. Periksa selektor atau"
              " coba aktifkan Playwright bila konten memakai JavaScript."
          )

with tab4:
  st.subheader("Pembersihan Data, Dokumentasi & Export ke Excel / Looker Studio")

  df = st.session_state.get("scraped_df")
  meta = st.session_state.get("source_meta", {})

  if df is None:
    st.info(
        "Belum ada data yang di-scrape. Silakan ambil data terlebih dahulu di"
        " Tab 2, Tab 3, atau Tab 5."
    )
  else:
    df = flatten_dataframe(df)
    st.write(
        f"**Sumber:** `{meta.get('url', '-')}` | **Waktu Pengambilan:**"
        f" `{meta.get('tanggal', '-')}`"
    )

    if "Harga_Mentah" in df.columns and "Rating_Mentah" in df.columns:
      if st.checkbox(
          "Terapkan Pembersihan Otomatis Books to Scrape", value=True
      ):
        df_clean = df.copy()
        df_clean["Harga_GBP"] = (
            df_clean["Harga_Mentah"]
            .str.replace("£", "", regex=False)
            .str.strip()
            .astype(float)
        )
        rating_map = {
            "One": 1,
            "Two": 2,
            "Three": 3,
            "Four": 4,
            "Five": 5,
        }
        df_clean["Rating_Angka"] = (
            df_clean["Rating_Mentah"]
            .str.extract(r"star-rating (\w+)")[0]
            .map(rating_map)
        )
        df_clean["URL_Lengkap"] = df_clean["Tautan_Relatif"].apply(
            lambda x: urljoin("https://books.toscrape.com/catalogue/", x)
        )
        df = df_clean

    with st.expander(
        "🧹 Opsi Rapikan Tabel & Hapus Baris Pengganggu", expanded=True
    ):
      cols_to_keep = st.multiselect(
          "Pilih kolom yang ingin dipertahankan:",
          options=list(df.columns),
          default=list(df.columns),
      )
      if cols_to_keep:
        df = df[cols_to_keep]

      filter_keyword = st.text_input(
          "Buang baris yang mengandung kata kunci tertentu (pisahkan dengan"
          " koma, misal: Artikel terkait, Total):",
          value="Artikel terkait",
      )
      if st.button("Terapkan Pembersihan Teks & Kata Kunci"):
        before_len = len(df)
        keywords = [
            k.strip().lower() for k in filter_keyword.split(",") if k.strip()
        ]
        if keywords:
          mask_drop = pd.Series(False, index=df.index)
          for col in df.columns:
            col_lower = df[col].astype(str).str.lower()
            for kw in keywords:
              mask_drop = mask_drop | col_lower.str.contains(kw, regex=False)
          df = df[~mask_drop]

        df = df[df.apply(lambda r: any(str(v).strip() != "" for v in r), axis=1)]
        df = flatten_dataframe(df)
        st.session_state["scraped_df"] = df
        st.success(f"Baris berubah dari {before_len} menjadi {len(df)} baris.")

    col_a, col_b = st.columns(2)
    if col_a.button("Hapus Baris Duplikat"):
      before = len(df)
      df = flatten_dataframe(df.drop_duplicates())
      st.session_state["scraped_df"] = df
      st.toast(f"Dihapus {before - len(df)} baris duplikat.")

    if col_b.button("Hapus Baris Kosong (NaN / Kosong)"):
      before = len(df)
      df = df.replace("", pd.NA).dropna(how="all")
      df = flatten_dataframe(df)
      st.session_state["scraped_df"] = df
      st.toast(f"Dihapus {before - len(df)} baris kosong.")

    df_export = df.copy()
    if "Tanggal_Ambil" not in df_export.columns:
      df_export["Tanggal_Ambil"] = meta.get(
          "tanggal", datetime.now().strftime("%Y-%m-%d")
      )

    st.markdown("### Pratinjau Data Bersih (Siap Dibekukan)")
    st.dataframe(df_export, use_container_width=True)

    st.markdown("### Validasi Syarat Tugas Mandiri")
    v1 = len(df_export) >= 100
    v2 = len(df_export.columns) >= 4
    st.write(
        f"- Minimal 100 baris: **{'✅ Terpenuhi' if v1 else '❌ Belum'}"
        f" ({len(df_export)} baris)**"
    )
    st.write(
        f"- Minimal 4 kolom bermakna: **{'✅ Terpenuhi' if v2 else '❌ Belum'}"
        f" ({len(df_export.columns)} kolom)**"
    )

    st.markdown("### Kamus Data & Dokumentasi Sumber")
    kamus_df = pd.DataFrame({
        "Nama Kolom": df_export.columns,
        "Tipe Data": [str(dtype) for dtype in df_export.dtypes],
        "Contoh Nilai": [
            str(df_export[col].iloc[0]) if len(df_export) > 0 else "-"
            for col in df_export.columns
        ],
        "Sumber & Tanggal": (
            f"{meta.get('url', '-')} ({meta.get('tanggal', '-')})"
        ),
    })
    st.dataframe(kamus_df, use_container_width=True)

    dl1, dl2 = st.columns(2)
    excel_data = build_excel_bytes(df_export, kamus_df, meta)
    dl1.download_button(
        label="📊 Download Excel Rapi (.XLSX) - 3 Sheet Lengkap",
        data=excel_data,
        file_name=f"P13_Scraping_Hasil_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        use_container_width=True,
    )

    csv_data = df_export.to_csv(index=False, sep=";").encode("utf-8-sig")
    dl2.download_button(
        label="📥 Download CSV Excel Indonesia (.CSV)",
        data=csv_data,
        file_name=f"P13_Scraping_Hasil_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        use_container_width=True,
    )

with tab5:
  st.subheader("Pengumpulan & Standarisasi Data Lowongan Pekerjaan")
  st.info(
      "Catatan Etika & Teknis: Situs seperti Threads, LinkedIn, Instagram,"
      " TikTok, dan X umumnya membatasi akses scraping langsung (memerlukan"
      " login, merender lewat JavaScript, atau memuat data akun/pribadi)."
      " Gunakan URL halaman/RSS publik yang terbuka, atau tempelkan teks/file"
      " data lowongan yang sudah Anda kumpulkan secara sah untuk dinormalisasi"
      " ke kolom standar."
  )

  mode_lowongan = st.radio(
      "Pilih Sumber Data Lowongan:",
      [
          "A. Crawl Halaman Web / Feed Publik (URL & XPath/CSS)",
          (
              "B. Parse Teks Postingan Lowongan (Pisahkan tiap post dengan baris"
              " kosong)"
          ),
          "C. Import File Dataset Lowongan (.CSV / .XLSX / .JSON)",
      ],
  )

  if mode_lowongan == "A. Crawl Halaman Web / Feed Publik (URL & XPath/CSS)":
    job_url = st.text_input(
        "Masukkan URL Halaman / Direktori Lowongan Publik:",
        value="https://example.com/jobs",
    )
    if is_restricted_social_url(job_url):
      st.warning(
          "⚠️ Domain ini termasuk jejaring sosial/platform tertutup"
          " (Threads/LinkedIn/IG/TikTok/X/FB). Permintaan otomatis sering"
          " gagal, kosong karena JS, atau terblokir. Gunakan opsi B/C bila"
          " sudah punya data atau pilih portal/feed publik yang terbuka."
      )

    platform_tag = st.selectbox(
        "Label Sumber Platform:",
        [
            "Portal Web Publik",
            "Threads",
            "LinkedIn",
            "Instagram",
            "TikTok",
            "X",
            "Lainnya",
        ],
    )
    job_syntax = st.radio(
        "Jenis Selektor Lowongan:", ["XPath", "CSS"], horizontal=True, key="jsyn"
    )
    xp_judul = st.text_input(
        "Selektor Judul / Posisi:",
        "//h2/text()" if job_syntax == "XPath" else "h2",
    )
    xp_link = st.text_input(
        "Selektor Tautan / Detail (opsional):",
        "//a/@href" if job_syntax == "XPath" else "a",
    )
    use_browser_j = st.checkbox(
        "Render lewat Playwright (jika halaman lowongan memakai JS)",
        value=False,
        key="jbrow",
    )

    if st.button("Ambil Data Lowongan dari URL"):
      try:
        html_src = fetch_html_content(
            job_url.strip(), use_browser=use_browser_j, wait_sec=2.0
        )
        titles = extract_by_selector(html_src, xp_judul, syntax=job_syntax)
        links = extract_by_selector(
            html_src,
            xp_link,
            syntax=job_syntax,
            attr_name=("href" if job_syntax == "CSS" else ""),
        )

        if not titles:
          st.warning(
              "Tidak ada elemen posisi yang cocok dengan selektor tersebut"
              " (atau konten dimuat lewat JavaScript / butuh Playwright)."
          )
        else:
          rows = []
          now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
          for i, title in enumerate(titles):
            raw_link = links[i] if i < len(links) else ""
            full_link = urljoin(job_url.strip(), raw_link) if raw_link else ""
            rows.append({
                "Posisi": title,
                "Perusahaan": "Cek Detail",
                "Wilayah": detect_city(title),
                "Sistem_Kerja": detect_work_mode(title),
                "Info_Gaji": detect_salary(title),
                "Sumber_Platform": platform_tag,
                "Tautan": full_link,
                "Tanggal_Ambil": now_str,
            })
          df_jobs = flatten_dataframe(pd.DataFrame(rows))
          st.session_state["scraped_df"] = df_jobs
          st.session_state["source_meta"] = {
              "url": job_url.strip(),
              "tanggal": now_str,
              "metode": f"Job Crawl ({platform_tag})",
          }
          st.success(
              f"Berhasil mengambil {len(df_jobs)} baris lowongan dan"
              " mengirimnya ke Tab 4!"
          )
          st.dataframe(df_jobs, use_container_width=True)
      except Exception as e:
        st.error(f"Gagal mengakses URL lowongan: {e}")

  elif (
      mode_lowongan
      == "B. Parse Teks Postingan Lowongan (Pisahkan tiap post dengan baris"
      " kosong)"
  ):
    platform_post = st.selectbox(
        "Asal Platform Postingan:",
        ["Threads", "LinkedIn", "Instagram", "TikTok", "X", "Lainnya"],
    )
    sample_text = (
        "Junior Data Analyst - PT Maju Jaya\n"
        "Bandung | Hybrid | Gaji Rp 6 - 8 jt\n"
        "Kualifikasi SQL, Excel, dan visualisasi data.\n\n"
        "Frontend Developer @ Studio Kreatif\n"
        "Remote / WFH | Gaji Rp 7 juta\n"
        "Menguasai HTML, CSS, JavaScript."
    )
    raw_posts = st.text_area(
        "Tempelkan teks lowongan (pisahkan tiap postingan dengan 1 baris"
        " kosong):",
        value=sample_text,
        height=200,
    )

    if st.button("Ubah Teks Menjadi Tabel Terstruktur"):
      df_jobs = parse_raw_job_posts(raw_posts, platform_post)
      if df_jobs.empty:
        st.warning("Teks lowongan masih kosong.")
      else:
        st.session_state["scraped_df"] = df_jobs
        st.session_state["source_meta"] = {
            "url": f"Manual Input ({platform_post})",
            "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "metode": f"Text Parser ({platform_post})",
        }
        st.success(
            f"Berhasil mem-parsing {len(df_jobs)} postingan lowongan ke Tab 4!"
        )
        st.dataframe(df_jobs, use_container_width=True)

  else:
    uploaded_file = st.file_uploader(
        "Upload file lowongan kerja (.csv, .xlsx, atau .json):",
        type=["csv", "xlsx", "json"],
    )
    platform_file = st.selectbox(
        "Label Sumber Platform File:",
        [
            "LinkedIn",
            "Threads",
            "Instagram",
            "TikTok",
            "X",
            "Portal Kerja / Dataset",
        ],
    )
    if uploaded_file is not None and st.button("Muat & Standarisasi File"):
      try:
        name_lower = uploaded_file.name.lower()
        if name_lower.endswith(".csv"):
          df_up = pd.read_csv(uploaded_file)
        elif name_lower.endswith(".xlsx"):
          df_up = pd.read_excel(uploaded_file)
        else:
          data_json = json.load(uploaded_file)
          df_up = pd.DataFrame(data_json)

        df_up = flatten_dataframe(df_up)
        if "Sumber_Platform" not in df_up.columns:
          df_up["Sumber_Platform"] = platform_file
        if "Tanggal_Ambil" not in df_up.columns:
          df_up["Tanggal_Ambil"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        st.session_state["scraped_df"] = df_up
        st.session_state["source_meta"] = {
            "url": uploaded_file.name,
            "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "metode": f"File Import ({platform_file})",
        }
        st.success(
            f"Berhasil memuat {len(df_up)} baris dari {uploaded_file.name} ke"
            " Tab 4!"
        )
        st.dataframe(df_up.head(20), use_container_width=True)
      except Exception as e:
        st.error(f"Gagal membaca file: {e}")