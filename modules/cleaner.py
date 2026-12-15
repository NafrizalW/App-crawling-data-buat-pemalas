"""Modul cleaner: semua fungsi untuk MERAPIKAN data sebelum masuk exporter.

Logika diambil apa adanya dari app_scraping.py. Modul ini tidak memakai
streamlit, jadi bisa dipanggil dari app.py maupun skrip lain.
"""

from datetime import datetime
import re
from urllib.parse import urljoin

import pandas as pd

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

def build_json_df(payload, json_url: str) -> pd.DataFrame:
  """Tab 3 (JSON): payload JSON -> DataFrame rapi + kolom Sumber_URL."""
  df_json = flatten_dataframe(pd.DataFrame(payload))
  df_json["Sumber_URL"] = json_url.strip()
  return df_json


def build_scraped_df(all_rows: list[dict]) -> pd.DataFrame:
  """Tab 3: gabungan baris semua halaman -> DataFrame rapi."""
  return flatten_dataframe(pd.DataFrame(all_rows))


def build_job_listing_df(
    titles: list[str],
    links: list[str],
    job_url: str,
    platform_tag: str,
    now_str: str,
) -> pd.DataFrame:
  """Tab 5 (A): judul + tautan lowongan -> tabel lowongan berkolom standar."""
  rows = []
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
  return flatten_dataframe(pd.DataFrame(rows))


def standardize_uploaded_df(df_up: pd.DataFrame, platform_file: str) -> pd.DataFrame:
  """Tab 5 (C): rapikan file upload + isi Sumber_Platform/Tanggal_Ambil."""
  df_up = flatten_dataframe(df_up)
  if "Sumber_Platform" not in df_up.columns:
    df_up["Sumber_Platform"] = platform_file
  if "Tanggal_Ambil" not in df_up.columns:
    df_up["Tanggal_Ambil"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
  return df_up


def is_books_to_scrape_df(df: pd.DataFrame) -> bool:
  """Tab 4: True jika data berasal dari preset Books to Scrape."""
  return "Harga_Mentah" in df.columns and "Rating_Mentah" in df.columns


def clean_books_to_scrape(df: pd.DataFrame) -> pd.DataFrame:
  """Tab 4: tambah Harga_GBP, Rating_Angka, dan URL_Lengkap."""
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
  return df_clean


def filter_rows_by_keywords(df: pd.DataFrame, filter_keyword: str) -> pd.DataFrame:
  """Tab 4: buang baris berisi kata kunci (dipisah koma) dan baris kosong."""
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
  return flatten_dataframe(df)


def drop_duplicate_rows(df: pd.DataFrame) -> pd.DataFrame:
  """Tab 4: hapus baris duplikat."""
  return flatten_dataframe(df.drop_duplicates())


def drop_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
  """Tab 4: hapus baris yang seluruh kolomnya kosong / NaN."""
  df = df.replace("", pd.NA).dropna(how="all")
  return flatten_dataframe(df)


def add_tanggal_ambil(df: pd.DataFrame, meta: dict) -> pd.DataFrame:
  """Tab 4: salin data + tambah kolom Tanggal_Ambil bila belum ada."""
  df_export = df.copy()
  if "Tanggal_Ambil" not in df_export.columns:
    df_export["Tanggal_Ambil"] = meta.get(
        "tanggal", datetime.now().strftime("%Y-%m-%d")
    )
  return df_export
