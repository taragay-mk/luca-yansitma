"""Luca standart muavin ve esnek Excel/CSV muavin okuyucu."""

from __future__ import annotations

import csv
import io
import math
import re
from collections.abc import Collection
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

ACCOUNT_CODE_RE = re.compile(r"^(\d{3})(?:[.\-/\s]\d+)*$")
ANY_ACCOUNT_CODE_RE = re.compile(r"^\d{3}(?:[.\-/][A-Za-z0-9]+)*$")
DEFAULT_ALLOWED_GROUPS = frozenset({"740", "750", "760", "770", "780"})
TWO_PLACES = Decimal("0.01")

COL_ALIASES: dict[str, tuple[str, ...]] = {
    "tarih": ("tarih", "fiş tarihi", "fis tarihi", "işlem tarihi", "date", "postingdate"),
    "hesap_kodu": ("hesap kodu", "hesap", "hesap no", "account", "account_code", "kod"),
    "borc": ("borç", "borc", "borç tutarı", "borc tutari", "debit"),
    "alacak": ("alacak", "alacak tutarı", "alacak tutari", "credit"),
}


@dataclass(frozen=True, slots=True)
class LedgerLine:
    tarih: date
    hesap_kodu: str
    borc: Decimal
    alacak: Decimal

    @property
    def donem(self) -> tuple[int, int]:
        return (self.tarih.year, self.tarih.month)

    @property
    def grup(self) -> str:
        return self.hesap_kodu[:3]


def _is_missing(value: Any) -> bool:
    return value is None or (isinstance(value, float) and math.isnan(value))


def _norm_header(val: Any) -> str:
    return re.sub(r"\s+", " ", "" if _is_missing(val) else str(val).strip().lower())


def parse_decimal(value: Any) -> Decimal:
    """Türkçe (1.234,56) ve İngilizce (1234.56) sayı biçimlerini Decimal'a çevirir."""
    if _is_missing(value):
        return Decimal("0.00")
    if isinstance(value, Decimal):
        return value.quantize(TWO_PLACES)
    if isinstance(value, (int, float)):
        return Decimal(str(value)).quantize(TWO_PLACES)

    text = str(value).strip().replace("TL", "").replace("₺", "").strip()
    if not text or text == "-":
        return Decimal("0.00")

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")

    try:
        return Decimal(text).quantize(TWO_PLACES)
    except InvalidOperation:
        return Decimal("0.00")


def parse_date(value: Any) -> date | None:
    if _is_missing(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text[:10], fmt).date()
        except ValueError:
            continue
    for fmt in ("%d.%m.%y", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(text[:8], fmt).date()
        except ValueError:
            continue
    return None


def _detect_columns(columns: list[Any]) -> dict[str, int]:
    found: dict[str, int] = {}
    for idx, col in enumerate(columns):
        norm = _norm_header(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = idx
    return found


def _read_raw_rows(path: Path) -> list[list[Any]]:
    suffix = path.suffix.lower()
    if suffix == ".xls":
        raise ValueError(
            f"Eski .xls formatı desteklenmiyor ({path.name}). "
            "Lütfen dosyayı Excel veya LibreOffice ile .xlsx formatına çevirin."
        )
    if suffix == ".csv":
        for enc in ("utf-8-sig", "cp1254", "latin-1"):
            try:
                text = path.read_text(encoding=enc)
            except UnicodeDecodeError:
                continue
            sample = text[:4096]
            first_line = sample.splitlines()[0] if sample.splitlines() else ""
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=";,\t|")
                delimiter = dialect.delimiter
            except csv.Error:
                delimiter = ";" if ";" in first_line else ","
            return list(csv.reader(io.StringIO(text), delimiter=delimiter))
        raise ValueError(f"CSV kodlaması okunamadı: {path}")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        if ws is None:
            return []
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _find_header_row(raw_rows: list[list[Any]]) -> tuple[list[list[Any]], dict[str, int], str]:
    """Standart Luca veya esnek başlık satırını bulur."""
    if not raw_rows:
        raise ValueError(
            "Gerekli sütunlar bulunamadı (Tarih, Hesap Kodu, Borç, Alacak). Dosya boş."
        )

    header = raw_rows[0]
    direct = _detect_columns(header)
    if len(direct) == 4:
        mode = "Standart Luca" if "Hesap Kodu" in header else "Esnek Tablo"
        return raw_rows[1:], direct, mode

    for idx in range(1, min(16, len(raw_rows))):
        row_vals = raw_rows[idx]
        mapping = _detect_columns(row_vals)
        if len(mapping) == 4:
            return raw_rows[idx + 1 :], mapping, "Luca Başlık Tespiti"

    raise ValueError(
        "Gerekli sütunlar bulunamadı (Tarih, Hesap Kodu, Borç, Alacak). "
        f"Mevcut sütunlar: {header}"
    )


def _cell(row: list[Any], idx: int) -> Any:
    return row[idx] if idx < len(row) else None


def read_ledger(
    path: Path, allowed_groups: Collection[str] | None = None
) -> tuple[list[LedgerLine], str]:
    """Muavin dosyasını okur, izinli hesap gruplarındaki (varsayılan 740-780) hareketleri döndürür."""
    groups = (
        DEFAULT_ALLOWED_GROUPS
        if allowed_groups is None
        else {str(g).strip()[:3] for g in allowed_groups}
    )
    raw_rows = _read_raw_rows(path)
    data_rows, col_map, detected_mode = _find_header_row(raw_rows)

    lines: list[LedgerLine] = []
    current_account: str | None = None

    for row in data_rows:
        raw_val = _cell(row, col_map["hesap_kodu"])
        raw_acc = "" if _is_missing(raw_val) else str(raw_val).strip()
        if raw_acc:
            candidate = raw_acc.split()[0].strip()
            m_acc = ACCOUNT_CODE_RE.match(candidate)
            if m_acc and m_acc.group(1) in groups:
                current_account = candidate
            elif ANY_ACCOUNT_CODE_RE.match(candidate):
                current_account = None

        tarih = parse_date(_cell(row, col_map["tarih"]))
        if tarih is None or current_account is None:
            continue

        borc = parse_decimal(_cell(row, col_map["borc"]))
        alacak = parse_decimal(_cell(row, col_map["alacak"]))
        if borc == Decimal("0.00") and alacak == Decimal("0.00"):
            continue

        lines.append(
            LedgerLine(
                tarih=tarih,
                hesap_kodu=current_account,
                borc=borc,
                alacak=alacak,
            )
        )

    return lines, detected_mode
