from io import BytesIO

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


def prepare_excel_safe_df(df: pd.DataFrame) -> pd.DataFrame:
  """Mengubah string angka murni menjadi angka agar tidak muncul sebagai notasi ilmiah aneh di Excel."""
  safe = df.reset_index(drop=True).copy()
  for col in safe.columns:
    if safe[col].dtype == object:
      cleaned_vals = (
          safe[col].astype(str).str.replace(",", "", regex=False).str.strip()
      )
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


def build_csv_bytes(df_data: pd.DataFrame, sep: str = ";") -> bytes:
  return df_data.to_csv(index=False, sep=sep).encode("utf-8-sig")
