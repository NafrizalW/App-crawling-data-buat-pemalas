from datetime import datetime
import time

import pandas as pd
import streamlit as st

from modules.cleaner import (
    add_tanggal_ambil,
    build_job_listing_df,
    build_json_df,
    build_scraped_df,
    clean_books_to_scrape,
    drop_duplicate_rows,
    drop_empty_rows,
    filter_rows_by_keywords,
    flatten_dataframe,
    is_books_to_scrape_df,
    parse_raw_job_posts,
    standardize_uploaded_df,
)
from modules.exporter import build_csv_bytes, build_excel_bytes
from modules.scrapper import (
    PLAYWRIGHT_AVAILABLE,
    build_page_url,
    build_robots_url,
    fetch_html_content,
    fetch_html_tables,
    fetch_json_payload,
    fetch_robots_txt,
    get_preset_col_defs,
    is_restricted_social_url,
    read_uploaded_file,
    scrape_job_titles_and_links,
    scrape_page_rows,
)


def init_custom_columns(num_cols: int = 4) -> None:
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


def render_sidebar() -> None:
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


def render_tab_ethics() -> None:
  st.subheader("Cek Etika & Izin Situs (`robots.txt`)")
  st.write(
      "Langkah ini wajib dilakukan sebelum mengambil data untuk memastikan"
      " kepatuhan terhadap aturan situs."
  )

  url_etika = st.text_input(
      "Masukkan URL Situs Target:", value="https://en.wikipedia.org/"
  )

  if st.button("Cek robots.txt"):
    robots_url = build_robots_url(url_etika)
    if not robots_url:
      st.error(
          "Format URL tidak valid. Contoh yang benar:"
          " `https://en.wikipedia.org/`"
      )
    else:
      st.write(f"Mengakses: `{robots_url}`")
      try:
        res = fetch_robots_txt(robots_url)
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


def render_tab_table() -> None:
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
      tables = fetch_html_tables(url_tabel, use_browser=use_browser_t2)
      st.session_state["found_tables"] = tables
      st.success(f"Ditemukan **{len(tables)}** tabel pada halaman tersebut!")
    except Exception as e:
      st.error(
          "Gagal mengambil tabel. Pastikan halaman memiliki tag `<table>` HTML"
          f" atau aktifkan Playwright jika memakai JS. Error: {e}"
      )

  if st.session_state.get("found_tables"):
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


def render_tab_elements() -> None:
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
        payload = fetch_json_payload(
            json_url, record_path=record_path, custom_ua=custom_ua
        )
        df_json = build_json_df(payload, json_url)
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
    return

  syntax_mode = st.radio(
      "Sintaks Selektor:", ["XPath", "CSS"], horizontal=True
  )

  if preset == "Preset 1: Books to Scrape (books.toscrape.com)":
    base_url, col_defs = get_preset_col_defs(preset, syntax_mode)
    max_pages = st.slider(
        "Jumlah Halaman (1 halaman = 20 buku; pilih 5 halaman untuk 100"
        " baris):",
        1,
        10,
        5,
    )
  elif preset == "Preset 2: Quotes to Scrape (quotes.toscrape.com)":
    base_url, col_defs = get_preset_col_defs(preset, syntax_mode)
    max_pages = st.slider(
        "Jumlah Halaman (1 halaman = 10 kutipan; pilih 10 halaman untuk 100"
        " baris):",
        1,
        10,
        10,
    )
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
        target_url = build_page_url(base_url, page)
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
          rows, lengths = scrape_page_rows(
              html_content, col_defs, syntax_mode, target_url
          )

          if len(set(lengths)) > 1:
            st.warning(
                f"⚠️ Halaman {page}: Jumlah elemen antar kolom tidak sama"
                f" ({dict(zip([c[0] for c in col_defs], lengths))}). Selektor"
                " mungkin perlu dicek."
            )

          all_rows.extend(rows)

        except Exception as e:
          st.error(f"Error pada halaman {page}: {e}")

        progress_bar.progress(page / max_pages)
        if page < max_pages and delay > 0:
          time.sleep(delay)

      if all_rows:
        df_result = build_scraped_df(all_rows)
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


def render_tab_clean_export() -> None:
  st.subheader("Pembersihan Data, Dokumentasi & Export ke Excel / Looker Studio")

  df = st.session_state.get("scraped_df")
  meta = st.session_state.get("source_meta", {})

  if df is None:
    st.info(
        "Belum ada data yang di-scrape. Silakan ambil data terlebih dahulu di"
        " Tab 2, Tab 3, atau Tab 5."
    )
    return

  df = flatten_dataframe(df)
  st.write(
      f"**Sumber:** `{meta.get('url', '-')}` | **Waktu Pengambilan:**"
      f" `{meta.get('tanggal', '-')}`"
  )

  if is_books_to_scrape_df(df):
    if st.checkbox(
        "Terapkan Pembersihan Otomatis Books to Scrape", value=True
    ):
      df = clean_books_to_scrape(df)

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
      df = filter_rows_by_keywords(df, filter_keyword)
      st.session_state["scraped_df"] = df
      st.success(f"Baris berubah dari {before_len} menjadi {len(df)} baris.")

  col_a, col_b = st.columns(2)
  if col_a.button("Hapus Baris Duplikat"):
    before = len(df)
    df = drop_duplicate_rows(df)
    st.session_state["scraped_df"] = df
    st.toast(f"Dihapus {before - len(df)} baris duplikat.")

  if col_b.button("Hapus Baris Kosong (NaN / Kosong)"):
    before = len(df)
    df = drop_empty_rows(df)
    st.session_state["scraped_df"] = df
    st.toast(f"Dihapus {before - len(df)} baris kosong.")

  df_export = add_tanggal_ambil(df, meta)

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

  csv_data = build_csv_bytes(df_export, sep=";")
  dl2.download_button(
      label="📥 Download CSV Excel Indonesia (.CSV)",
      data=csv_data,
      file_name=f"P13_Scraping_Hasil_{datetime.now().strftime('%Y%m%d')}.csv",
      mime="text/csv",
      use_container_width=True,
  )


def render_tab_jobs() -> None:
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
        titles, links = scrape_job_titles_and_links(
            job_url,
            xp_judul,
            xp_link,
            syntax=job_syntax,
            use_browser=use_browser_j,
        )

        if not titles:
          st.warning(
              "Tidak ada elemen posisi yang cocok dengan selektor tersebut"
              " (atau konten dimuat lewat JavaScript / butuh Playwright)."
          )
        else:
          now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
          df_jobs = build_job_listing_df(
              titles, links, job_url, platform_tag, now_str
          )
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
        df_up = read_uploaded_file(uploaded_file)
        df_up = standardize_uploaded_df(df_up, platform_file)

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


def main() -> None:
  st.set_page_config(page_title="Web Scraper PTIK - Pertemuan 13", layout="wide")

  st.title("🕷️ Aplikasi Web Scraping & Data Cleaning")
  st.caption(
      "Berdasarkan Modul Pertemuan 13: Pengumpulan Data dari Web (D3 Teknik"
      " Informatika, Polban)"
  )

  render_sidebar()

  if "scraped_df" not in st.session_state:
    st.session_state["scraped_df"] = None
  if "source_meta" not in st.session_state:
    st.session_state["source_meta"] = {}

  tab1, tab2, tab3, tab4, tab5 = st.tabs([
      "1️⃣ P1: Cek Etika & robots.txt",
      "2️⃣ P3: Scraping Tabel (IMPORTHTML)",
      "3️⃣ P4: Scraping Elemen / CSS / XPath",
      "4️⃣ P5-P6: Bersihkan, Kamus Data & Export",
      "5️⃣ Lowongan Pekerjaan (Multi-Sumber)",
  ])

  with tab1:
    render_tab_ethics()
  with tab2:
    render_tab_table()
  with tab3:
    render_tab_elements()
  with tab4:
    render_tab_clean_export()
  with tab5:
    render_tab_jobs()


if __name__ == "__main__":
  main()
