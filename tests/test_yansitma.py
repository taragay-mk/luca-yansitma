"""Luca aylık yansıtma motoru, okuyucu ve Excel çıktı testleri."""

from __future__ import annotations

import json
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from luca_yansitma.cli import main
from luca_yansitma.engine import build_yansitma_vouchers
from luca_yansitma.excel import LUCA_14_HEADERS
from luca_yansitma.mapping import load_mappings
from luca_yansitma.reader import LedgerLine, parse_decimal, read_ledger


def _write_xlsx(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_parse_decimal_formats() -> None:
    assert parse_decimal("1.234,56") == Decimal("1234.56")
    assert parse_decimal("1234.56") == Decimal("1234.56")
    assert parse_decimal("-") == Decimal("0.00")


def test_build_vouchers_balanced_and_reverse_balance() -> None:
    lines = [
        LedgerLine(date(2026, 1, 10), "740.01.0001", Decimal("1000.00"), Decimal("0.00")),
        LedgerLine(date(2026, 1, 15), "770.01.0001", Decimal("500.25"), Decimal("0.00")),
        # Ters (alacak) bakiyeli 770 alt hesabı (ör. iade/düzeltme)
        LedgerLine(date(2026, 1, 20), "770.01.0002", Decimal("0.00"), Decimal("100.25")),
    ]
    rows, summaries = build_yansitma_vouchers(lines, load_mappings())

    assert len(summaries) == 2
    assert summaries[0].fis_tarihi == "31.01.2026"
    assert summaries[0].fark == Decimal("0.00")
    assert summaries[1].fark == Decimal("0.00")
    assert summaries[1].toplam_borc == Decimal("1400.00")  # 740: 1000 + 770 net: 400
    assert all(r.belge_turu == "MF" and r.evrak_no == "1" for r in rows)


def test_cli_end_to_end_excel(tmp_path: Path) -> None:
    in_xlsx = tmp_path / "muavin.xlsx"
    out_xlsx = tmp_path / "yansitma.xlsx"
    _write_xlsx(
        in_xlsx,
        ["Tarih", "Hesap Kodu", "Borç", "Alacak"],
        [
            ["12.01.2026", "740.01.0001", "1.250,50", "0"],
            ["18.02.2026", "770.02.0001", "750,00", "0"],
        ],
    )

    rc = main([str(in_xlsx), "--output", str(out_xlsx), "--fis-tarihi", "31.03.2026"])
    assert rc == 0
    assert out_xlsx.is_file()

    wb = load_workbook(out_xlsx)
    assert wb.sheetnames == ["Fiş Aktarım", "Özet ve Sağlama"]
    ws_data = wb["Fiş Aktarım"]
    assert ws_data.max_column == 14
    assert [ws_data.cell(1, c).value for c in range(1, 15)] == LUCA_14_HEADERS
    assert ws_data.cell(row=2, column=2).value == "31.03.2026"
    ws_sum = wb["Özet ve Sağlama"]
    assert ws_sum.max_row == 5  # 1 başlık + 2 ay * 2 fiş


def test_read_ledger_resets_current_account_on_non_7xx_block(tmp_path: Path) -> None:
    in_xlsx = tmp_path / "mixed_muavin.xlsx"
    _write_xlsx(
        in_xlsx,
        ["Tarih", "Hesap Kodu", "Borç", "Alacak"],
        [
            [None, "740.01.0001", None, None],
            ["10.01.2026", None, "500,00", "0"],
            [None, "741.01.0001", None, None],
            ["31.01.2026", None, "0", "500,00"],
            ["15.01.2026", "100.01.0001", "250,00", "0"],
            ["20.01.2026", "770.01.0001", "300,00", "0"],
        ],
    )

    lines, _ = read_ledger(in_xlsx)
    assert [(ln.hesap_kodu, ln.borc, ln.alacak) for ln in lines] == [
        ("740.01.0001", Decimal("500.00"), Decimal("0.00")),
        ("770.01.0001", Decimal("300.00"), Decimal("0.00")),
    ]


def test_custom_eslestirme_group_is_not_dropped(tmp_path: Path) -> None:
    in_xlsx = tmp_path / "muavin_730.xlsx"
    out_xlsx = tmp_path / "yansitma_730.xlsx"
    map_json = tmp_path / "map.json"
    _write_xlsx(
        in_xlsx,
        ["Tarih", "Hesap Kodu", "Borç", "Alacak"],
        [
            ["10.01.2026", "730.01.0001", "1.000,00", "0"],
            ["15.01.2026", "100.01.0001", "250,00", "0"],
        ],
    )
    map_json.write_text(
        json.dumps(
            {
                "730": {
                    "yansitma": "731.01.0001",
                    "gelir_tablosu": "151.01.0001",
                    "etiket": "GÜG",
                }
            }
        ),
        encoding="utf-8",
    )

    rc = main([str(in_xlsx), "--eslestirme", str(map_json), "--output", str(out_xlsx)])
    assert rc == 0
    wb = load_workbook(out_xlsx)
    ws_data = wb["Fiş Aktarım"]
    codes = {ws_data.cell(row=r, column=4).value for r in range(2, ws_data.max_row + 1)}
    assert {"730.01.0001", "731.01.0001", "151.01.0001"}.issubset(codes)
    assert "100.01.0001" not in codes


def test_xls_rejected_with_clear_error(tmp_path: Path) -> None:
    xls_path = tmp_path / "muavin.xls"
    xls_path.write_bytes(b"fake xls")
    with pytest.raises(ValueError, match=r"\.xlsx"):
        read_ledger(xls_path)
