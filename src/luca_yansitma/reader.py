"""Luca standart muavin ve esnek Excel/CSV muavin okuyucu."""

from __future__ import annotations

import re
from collections.abc import Collection
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pandas as pd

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


def _norm_header(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "").strip().lower())


def parse_decimal(value: Any) -> Decimal:
    """Türkçe (1.234,56) ve İngilizce (1234.56) sayı biçimlerini Decimal'a çevirir."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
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
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text[:10], fmt).date()
        except ValueError:
            continue
    parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.date()


def _detect_columns(columns: list[Any]) -> dict[str, Any]:
    found: dict[str, Any] = {}
    for col in columns:
        norm = _norm_header(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = col
    return found


def _read_raw_dataframe(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8-sig", "cp1254", "latin-1"):
            try:
                return pd.read_csv(path, sep=None, engine="python", encoding=enc, dtype=str)
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV kodlaması okunamadı: {path}")
    return pd.read_excel(path, dtype=object)


def _find_header_row(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any], str]:
    """Standart Luca veya esnek başlık satırını bulur."""
    direct = _detect_columns(list(df_raw.columns))
    if len(direct) == 4:
        mode = "Standart Luca" if "Hesap Kodu" in df_raw.columns else "Esnek Tablo"
        return df_raw, direct, mode

    for idx in range(min(15, len(df_raw))):
        row_vals = list(df_raw.iloc[idx].values)
        mapping = _detect_columns(row_vals)
        if len(mapping) == 4:
            sub = df_raw.iloc[idx + 1 :].copy()
            sub.columns = row_vals
            return sub.reset_index(drop=True), mapping, "Luca Başlık Tespiti"

    raise ValueError(
        "Gerekli sütunlar bulunamadı (Tarih, Hesap Kodu, Borç, Alacak). "
        f"Mevcut sütunlar: {list(df_raw.columns)}"
    )


def read_ledger(path: Path, allowed_groups: Collection[str] | None = None) -> tuple[list[LedgerLine], str]:
    """Muavin dosyasını okur, izinli hesap gruplarındaki (varsayılan 740-780) hareketleri döndürür."""
    groups = DEFAULT_ALLOWED_GROUPS if allowed_groups is None else {str(g).strip()[:3] for g in allowed_groups}
    df_raw = _read_raw_dataframe(path)
    df, col_map, detected_mode = _find_header_row(df_raw)

    lines: list[LedgerLine] = []
    current_account: str | None = None

    for _, row in df.iterrows():
        raw_val = row[col_map["hesap_kodu"]]
        raw_acc = "" if (raw_val is None or pd.isna(raw_val)) else str(raw_val).strip()
        if raw_acc:
            candidate = raw_acc.split()[0].strip()
            m_acc = ACCOUNT_CODE_RE.match(candidate)
            if m_acc and m_acc.group(1) in groups:
                current_account = candidate
            elif ANY_ACCOUNT_CODE_RE.match(candidate):
                current_account = None

        tarih = parse_date(row[col_map["tarih"]])
        if tarih is None or current_account is None:
            continue

        borc = parse_decimal(row[col_map["borc"]])
        alacak = parse_decimal(row[col_map["alacak"]])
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
