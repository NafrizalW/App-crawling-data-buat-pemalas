from datetime import datetime
from io import BytesIO, StringIO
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

# Header sopan untuk menghindari pemblokiran 403 dari server (seperti Wikimedia)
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


def flatten_dataframe(df: pd.DataFrame) -> pd.DataFrame:
  """Meratakan MultiIndex columns/index dan merapikan nama kolom agar rapi untuk Excel & Looker Studio."""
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

  # Hindari nama kolom duplikat setelah diratakan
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

  # Bersihkan spasi berlebih pada nilai teks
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


def build_excel_bytes(
    df_data: pd.DataFrame, df_kamus: pd.DataFrame, meta: dict
) -> bytes:
  """Membuat file Excel (.xlsx) lengkap dengan tabel rapi, border, dan multi-sheet."""
  output = BytesIO()

  df_etika = pd.DataFrame([{
      "Sumber_URL": meta.get("url", "-"),
      "Metode_Pengambilan": meta.get("metode", "-"),
      "Tanggal_Ambil": meta.get("tanggal", "-"),
      "Data_Publik": "Ya (Tanpa login/paywall)",
      "Data_Pribadi": "Tidak diambil",
      "Jeda_Permintaan": "Diterapkan (aman untuk server)",
  }])

  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df_data.to_excel(writer, sheet_name="Data_Bersih", index=False)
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

      # Sesuaikan lebar kolom otomatis
      for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
          val = str(cell.value or "")
          max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)

  return output.getvalue()


# Konfigurasi Halaman
st.set_page_config(page_title="Web Scraper PTIK - Pertemuan 13", layout="wide")

st.title("🕷️ Aplikasi Web Scraping & Data Cleaning")
st.caption(
    "Berdasarkan Modul Pertemuan 13: Pengumpulan Data dari Web (D3 Teknik"
    " Informatika, Polban)"
)

# Sidebar: Alur Kerja sesuai Slide 6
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
  st.info(
      "Target Tugas Mandiri: Minimal **100 baris** dan **4 kolom** bermakna,"
      " bersih, serta terdokumentasi."
  )

# Tab sesuai struktur praktik di Slide 15
tab1, tab2, tab3, tab4 = st.tabs([
    "1️⃣ P1: Cek Etika & robots.txt",
    "2️⃣ P3: Scraping Tabel (IMPORTHTML)",
    "3️⃣ P4: Scraping Elemen/XPath (IMPORTXML)",
    "4️⃣ P5-P6: Bersihkan, Kamus Data & Export",
])

# Inisialisasi session state untuk menyimpan hasil scraping
if "scraped_df" not in st.session_state:
  st.session_state["scraped_df"] = None
if "source_meta" not in st.session_state:
  st.session_state["source_meta"] = {}

# ==============================================================================
# TAB 1: CEK ETIKA & ROBOTS.TXT (Slide 9, 10, 11, 16)
# ==============================================================================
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
  st.markdown("**Checklist Etika (Slide 11):**")
  c1, c2, c3 = st.columns(3)
  c1.checkbox("Data bersifat publik (tanpa login/paywall)", value=True)
  c2.checkbox("Tidak mengambil data pribadi (nama, kontak, akun)", value=True)
  c3.checkbox(
      "Memberi jeda antar permintaan (tidak membebani server)", value=True
  )

# ==============================================================================
# TAB 2: SCRAPING TABEL HTML (Pengganti IMPORTHTML - Slide 18)
# ==============================================================================
with tab2:
  st.subheader("Ambil Tabel dari Halaman Web (Seperti `=IMPORTHTML`)")
  url_tabel = st.text_input(
      "URL Halaman yang Memuat Tabel (Contoh: Wikipedia):",
      value="https://id.wikipedia.org/wiki/Daftar_provinsi_di_Indonesia",
  )

  if st.button("Cari Semua Tabel di URL"):
    try:
      res = requests.get(url_tabel.strip(), headers=DEFAULT_HEADERS, timeout=15)
      res.raise_for_status()
      tables = pd.read_html(StringIO(res.text))
      st.session_state["found_tables"] = tables
      st.success(f"Ditemukan **{len(tables)}** tabel pada halaman tersebut!")
    except Exception as e:
      st.error(
          "Gagal mengambil tabel. Pastikan halaman memiliki tag `<table>` HTML"
          f" statis. Error: {e}"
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

# ==============================================================================
# TAB 3: SCRAPING ELEMEN / XPATH (Pengganti IMPORTXML - Slide 19-22)
# ==============================================================================
with tab3:
  st.subheader("Ambil Elemen Spesifik dengan XPath (Seperti `=IMPORTXML`)")

  preset = st.selectbox(
      "Pilih Preset Latihan (Slide 19 - 22) atau Custom:",
      [
          "Preset 1: Books to Scrape (books.toscrape.com)",
          "Preset 2: Quotes to Scrape (quotes.toscrape.com)",
          "Custom XPath Sendiri",
      ],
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
    xpaths = {
        "Judul": "//article[@class='product_pod']/h3/a/@title",
        "Harga_Mentah": "//p[@class='price_color']/text()",
        "Rating_Mentah": "//article[@class='product_pod']/p/@class",
        "Tautan_Relatif": "//article[@class='product_pod']/h3/a/@href",
    }
  elif preset == "Preset 2: Quotes to Scrape (quotes.toscrape.com)":
    base_url = "https://quotes.toscrape.com/page/{}/"
    max_pages = st.slider(
        "Jumlah Halaman (1 halaman = 10 kutipan; pilih 10 halaman untuk 100"
        " baris):",
        1,
        10,
        10,
    )
    xpaths = {
        "Kutipan": "//span[@class='text']/text()",
        "Penulis": "//small[@class='author']/text()",
        "Tags": "//div[@class='tags']/meta/@content",
    }
  else:
    base_url = st.text_input(
        "URL Target (gunakan `{}` jika ada nomor halaman):",
        value="https://quotes.toscrape.com/page/{}/",
    )
    max_pages = st.number_input(
        "Jumlah Halaman:", min_value=1, max_value=20, value=1
    )
    st.write("Masukkan Nama Kolom dan XPath (sesuai hasil Inspect Element):")
    col1_name = st.text_input("Nama Kolom 1", "Kolom_1")
    col1_xpath = st.text_input("XPath Kolom 1", "//span[@class='text']/text()")
    col2_name = st.text_input("Nama Kolom 2", "Kolom_2")
    col2_xpath = st.text_input("XPath Kolom 2", "//small[@class='author']/text()")
    xpaths = {col1_name: col1_xpath, col2_name: col2_xpath}

  delay = st.number_input(
      "Jeda antar permintaan (detik) - Etika Jaga Beban Server:",
      min_value=0.5,
      max_value=5.0,
      value=1.0,
  )

  if st.button("Mulai Crawling Data 🚀"):
    all_rows = []
    progress_bar = st.progress(0)
    status_text = st.empty()

    for page in range(1, max_pages + 1):
      target_url = base_url.format(page) if "{}" in base_url else base_url
      status_text.text(f"Mengambil halaman {page}/{max_pages}: {target_url}")

      try:
        res = requests.get(target_url, headers=DEFAULT_HEADERS, timeout=15)
        res.raise_for_status()
        tree = html.fromstring(res.content)

        extracted = {}
        lengths = []
        for col_name, xp in xpaths.items():
          vals = tree.xpath(xp)
          extracted[col_name] = [str(v).strip() for v in vals]
          lengths.append(len(extracted[col_name]))

        if len(set(lengths)) > 1:
          st.warning(
              f"⚠️ Halaman {page}: Jumlah elemen antar kolom tidak sama"
              f" ({dict(zip(xpaths.keys(), lengths))}). XPath mungkin kurang"
              " tepat."
          )

        min_len = min(lengths) if lengths else 0
        for i in range(min_len):
          row = {col: extracted[col][i] for col in xpaths.keys()}
          row["Sumber_URL"] = target_url
          all_rows.append(row)

      except Exception as e:
        st.error(f"Error pada halaman {page}: {e}")

      progress_bar.progress(page / max_pages)
      if page < max_pages:
        time.sleep(delay)

    if all_rows:
      df_result = flatten_dataframe(pd.DataFrame(all_rows))
      st.session_state["scraped_df"] = df_result
      st.session_state["source_meta"] = {
          "url": base_url,
          "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
          "metode": f"XPath Scraping ({max_pages} halaman)",
      }
      st.success(
          f"🎉 Berhasil mengumpulkan **{len(df_result)} baris** dan"
          f" **{len(df_result.columns)} kolom**!"
      )
      st.dataframe(df_result.head(20), use_container_width=True)

# ==============================================================================
# TAB 4: PEMBERSIHAN DATA, KAMUS DATA & EXPORT (Slide 21 - 26)
# ==============================================================================
with tab4:
  st.subheader("Pembersihan Data, Dokumentasi & Export ke Excel / Looker Studio")

  df = st.session_state.get("scraped_df")
  meta = st.session_state.get("source_meta", {})

  if df is None:
    st.info(
        "Belum ada data yang di-scrape. Silakan ambil data terlebih dahulu di"
        " Tab 2 atau Tab 3."
    )
  else:
    df = flatten_dataframe(df)
    st.write(
        f"**Sumber:** `{meta.get('url', '-')}` | **Waktu Pengambilan:**"
        f" `{meta.get('tanggal', '-')}`"
    )

    # Fitur Pembersihan Otomatis khusus Preset Books to Scrape (Slide 21)
    if "Harga_Mentah" in df.columns and "Rating_Mentah" in df.columns:
      if st.checkbox(
          "Terapkan Pembersihan Otomatis Books to Scrape (Slide 21)", value=True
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

    # Pembersihan teks/baris umum untuk tabel web seperti Wikipedia (Slide 22 & 26)
    with st.expander("🧹 Opsi Rapikan Tabel & Hapus Baris Pengganggu", expanded=True):
      cols_to_keep = st.multiselect(
          "Pilih kolom yang ingin dipertahankan:",
          options=list(df.columns),
          default=list(df.columns),
      )
      if cols_to_keep:
        df = df[cols_to_keep]

      filter_keyword = st.text_input(
          "Buang baris yang mengandung kata kunci tertentu (pisahkan dengan koma, misal: Artikel terkait, Total):",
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

    # Checklist Kualitas Data (Slide 22)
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

    # Tambahkan kolom metadata tanggal ambil (Slide 9 & 23)
    df_export = df.copy()
    df_export["Tanggal_Ambil"] = meta.get(
        "tanggal", datetime.now().strftime("%Y-%m-%d")
    )

    st.markdown("### Pratinjau Data Bersih (Siap Dibekukan)")
    st.dataframe(df_export, use_container_width=True)

    # Validasi Syarat Tugas Mandiri (Slide 25)
    st.markdown("### Validasi Syarat Tugas Mandiri (Slide 25)")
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

    # Kamus Data Otomatis (Slide 23)
    st.markdown("### Kamus Data & Dokumentasi Sumber (Slide 23)")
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

    # Tombol Download Excel (.xlsx) & CSV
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