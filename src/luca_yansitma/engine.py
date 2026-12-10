"""Aylık yansıtma mahsup fişi (Fiş A + Fiş B) hesaplama motoru."""

from __future__ import annotations

import calendar
from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal

from luca_yansitma.mapping import GroupMapping
from luca_yansitma.reader import LedgerLine

ZERO = Decimal("0.00")
AY_ADLARI = {
    1: "OCAK",
    2: "ŞUBAT",
    3: "MART",
    4: "NİSAN",
    5: "MAYIS",
    6: "HAZİRAN",
    7: "TEMMUZ",
    8: "AĞUSTOS",
    9: "EYLÜL",
    10: "EKİM",
    11: "KASIM",
    12: "ARALIK",
}


@dataclass(frozen=True, slots=True)
class LucaEntryRow:
    fis_no: int
    fis_tarihi: str
    fis_aciklama: str
    hesap_kodu: str
    evrak_no: str
    evrak_tarihi: str
    detay_aciklama: str
    borc: Decimal
    alacak: Decimal
    miktar: str = ""
    belge_turu: str = "MF"
    para_birimi: str = "TL"
    kur: int = 1
    doviz_tutar: str = ""
    vkn: str = ""

    def to_excel_row(self) -> list[object]:
        return [
            self.fis_no,
            self.fis_tarihi,
            self.fis_aciklama,
            self.hesap_kodu,
            self.evrak_no,
            self.evrak_tarihi,
            self.detay_aciklama,
            float(self.borc),
            float(self.alacak),
            self.miktar,
            self.belge_turu,
            self.para_birimi,
            self.kur,
            self.doviz_tutar,
            self.vkn,
        ]


@dataclass(frozen=True, slots=True)
class VoucherSummary:
    fis_no: int
    fis_tarihi: str
    donem: str
    fis_aciklama: str
    satir_sayisi: int
    toplam_borc: Decimal
    toplam_alacak: Decimal

    @property
    def fark(self) -> Decimal:
        return self.toplam_borc - self.toplam_alacak


def _month_end_str(year: int, month: int) -> str:
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, last_day).strftime("%d.%m.%Y")


def build_yansitma_vouchers(
    lines: list[LedgerLine],
    mappings: dict[str, GroupMapping],
    override_fis_tarihi: str | None = None,
    start_fis_no: int = 1,
) -> tuple[list[LucaEntryRow], list[VoucherSummary]]:
    """Muavin satırlarından her ay için Fiş A ve Fiş B yansıtma kayıtlarını üretir."""
    by_period: dict[tuple[int, int], dict[str, Decimal]] = defaultdict(lambda: defaultdict(Decimal))

    for line in lines:
        if line.grup not in mappings:
            continue
        net = line.borc - line.alacak
        by_period[line.donem][line.hesap_kodu] += net

    all_rows: list[LucaEntryRow] = []
    summaries: list[VoucherSummary] = []
    fis_no = start_fis_no

    for year, month in sorted(by_period.keys()):
        acc_nets = {k: v for k, v in sorted(by_period[(year, month)].items()) if v != ZERO}
        if not acc_nets:
            continue

        donem_label = f"{AY_ADLARI[month]} {year}"
        fis_tarihi = override_fis_tarihi or _month_end_str(year, month)

        # --- FİŞ A: Gider -> Yansıtma ---
        fis_a_aciklama = f"{donem_label} GİDER YANSITMA FİŞİ"
        fis_a_rows: list[LucaEntryRow] = []
        grup_toplamlari: dict[str, Decimal] = defaultdict(Decimal)

        for hesap_kodu, net_tutar in acc_nets.items():
            grup = hesap_kodu[:3]
            grup_toplamlari[grup] += net_tutar
            # Normal gider bakiyesi (net > 0): Alacak'a yazılır; ters bakiye (net < 0): Borç'a.
            borc = abs(net_tutar) if net_tutar < ZERO else ZERO
            alacak = net_tutar if net_tutar > ZERO else ZERO
            fis_a_rows.append(
                LucaEntryRow(
                    fis_no=fis_no,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_a_aciklama,
                    hesap_kodu=hesap_kodu,
                    evrak_no="1",
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} {hesap_kodu} Yansıtma",
                    borc=borc,
                    alacak=alacak,
                )
            )

        yansitma_rows_a: list[LucaEntryRow] = []
        for grup, toplam in sorted(grup_toplamlari.items()):
            if toplam == ZERO:
                continue
            m = mappings[grup]
            borc = toplam if toplam > ZERO else ZERO
            alacak = abs(toplam) if toplam < ZERO else ZERO
            yansitma_rows_a.append(
                LucaEntryRow(
                    fis_no=fis_no,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_a_aciklama,
                    hesap_kodu=m.yansitma_hesap,
                    evrak_no="1",
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} {m.etiket} Yansıtma",
                    borc=borc,
                    alacak=alacak,
                )
            )

        ordered_a = yansitma_rows_a + fis_a_rows
        borc_a = sum((r.borc for r in ordered_a), ZERO)
        alacak_a = sum((r.alacak for r in ordered_a), ZERO)
        if borc_a != alacak_a:
            raise ValueError(f"Fiş {fis_no} (Fiş A) dengesiz: Borç={borc_a}, Alacak={alacak_a}")

        all_rows.extend(ordered_a)
        summaries.append(
            VoucherSummary(
                fis_no=fis_no,
                fis_tarihi=fis_tarihi,
                donem=donem_label,
                fis_aciklama=fis_a_aciklama,
                satir_sayisi=len(ordered_a),
                toplam_borc=borc_a,
                toplam_alacak=alacak_a,
            )
        )
        fis_no += 1

        # --- FİŞ B: Yansıtma -> Gelir Tablosu ---
        fis_b_aciklama = f"{donem_label} YANSITMA GELİR TABLOSU DEVRİ"
        fis_b_rows: list[LucaEntryRow] = []

        for grup, toplam in sorted(grup_toplamlari.items()):
            if toplam == ZERO:
                continue
            m = mappings[grup]
            gt_borc = toplam if toplam > ZERO else ZERO
            gt_alacak = abs(toplam) if toplam < ZERO else ZERO
            fis_b_rows.append(
                LucaEntryRow(
                    fis_no=fis_no,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_b_aciklama,
                    hesap_kodu=m.gelir_tablosu_hesap,
                    evrak_no="1",
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} {m.etiket} Gelir Tablosu Devri",
                    borc=gt_borc,
                    alacak=gt_alacak,
                )
            )
            fis_b_rows.append(
                LucaEntryRow(
                    fis_no=fis_no,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_b_aciklama,
                    hesap_kodu=m.yansitma_hesap,
                    evrak_no="1",
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} {m.etiket} Yansıtma Kapanışı",
                    borc=gt_alacak,
                    alacak=gt_borc,
                )
            )

        if fis_b_rows:
            borc_b = sum((r.borc for r in fis_b_rows), ZERO)
            alacak_b = sum((r.alacak for r in fis_b_rows), ZERO)
            if borc_b != alacak_b:
                raise ValueError(f"Fiş {fis_no} (Fiş B) dengesiz: Borç={borc_b}, Alacak={alacak_b}")

            all_rows.extend(fis_b_rows)
            summaries.append(
                VoucherSummary(
                    fis_no=fis_no,
                    fis_tarihi=fis_tarihi,
                    donem=donem_label,
                    fis_aciklama=fis_b_aciklama,
                    satir_sayisi=len(fis_b_rows),
                    toplam_borc=borc_b,
                    toplam_alacak=alacak_b,
                )
            )
            fis_no += 1

    return all_rows, summaries
