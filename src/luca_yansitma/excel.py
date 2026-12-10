"""Luca MMP 15 sütunlu Fiş Aktarım ve Özet/Sağlama Excel üretici."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from luca_yansitma.engine import LucaEntryRow, VoucherSummary

LUCA_15_HEADERS = [
    "Fiş No",
    "Fiş Tarihi",
    "Fiş Açıklama",
    "Hesap Kodu",
    "Evrak No",
    "Evrak Tarihi",
    "Detay Açıklama",
    "Borç",
    "Alacak",
    "Miktar",
    "Belge Türü",
    "Para Birimi",
    "Kur",
    "Döviz Tutar",
    "TC/Vergi No",
]

SUMMARY_HEADERS = [
    "Fiş No",
    "Fiş Tarihi",
    "Dönem",
    "Fiş Açıklama",
    "Satır Sayısı",
    "Toplam Borç",
    "Toplam Alacak",
    "Fark",
]


def _style_sheet(ws: Worksheet, money_cols: set[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    body_font = Font(name="Arial", size=10)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    ws.row_dimensions[1].height = 26

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.font = body_font
            cell.border = border
            if cell.column in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            text = f"{val:,.2f}" if isinstance(val, float) else str(val or "")
            max_len = max(max_len, len(text))
        ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 4, 12)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_luca_excel(
    rows: list[LucaEntryRow],
    summaries: list[VoucherSummary],
    output_path: Path,
) -> None:
    wb = Workbook()

    ws_data = wb.active
    assert ws_data is not None
    ws_data.title = "Fiş Aktarım"
    ws_data.append(LUCA_15_HEADERS)
    for item in rows:
        ws_data.append(item.to_excel_row())
    _style_sheet(ws_data, money_cols={8, 9})

    ws_sum = wb.create_sheet(title="Özet ve Sağlama")
    ws_sum.append(SUMMARY_HEADERS)
    for s in summaries:
        ws_sum.append(
            [
                s.fis_no,
                s.fis_tarihi,
                s.donem,
                s.fis_aciklama,
                s.satir_sayisi,
                float(s.toplam_borc),
                float(s.toplam_alacak),
                float(s.fark),
            ]
        )
    _style_sheet(ws_sum, money_cols={6, 7, 8})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
