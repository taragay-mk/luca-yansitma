"""CLI giriş noktası."""

from __future__ import annotations

import argparse
from pathlib import Path

from rich import box
from rich.console import Console
from rich.table import Table

from luca_yansitma import __version__
from luca_yansitma.engine import build_yansitma_vouchers
from luca_yansitma.excel import write_luca_excel
from luca_yansitma.mapping import load_mappings
from luca_yansitma.reader import read_ledger


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="luca-yansitma",
        description=(
            "7'li gider hesap muavinlerinden Luca MMP 15 sütunlu aylık yansıtma "
            "mahsup fişi Excel (.xlsx) dosyası üretir."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "input_file",
        type=Path,
        help="7'li gider hesap muavin dosyası (.xlsx, .xls veya .csv).",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Çıktı Excel yolu (varsayılan: <input_stem>_Luca_Yansitma.xlsx).",
    )
    parser.add_argument(
        "--fis-tarihi",
        default=None,
        help="Tüm fişler için sabit tarih (GG.AA.YYYY); boşsa her ayın son günü kullanılır.",
    )
    parser.add_argument(
        "--eslestirme",
        type=Path,
        default=None,
        help="Opsiyonel özel hesap eşleştirme JSON dosyası.",
    )
    parser.add_argument(
        "--baslangic-fis-no",
        type=int,
        default=1,
        help="İlk fiş numarası (varsayılan: 1).",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()

    input_path = args.input_file.resolve()
    if not input_path.is_file():
        console.print(f"[red]Dosya bulunamadı: {input_path}[/red]")
        return 1

    mappings = load_mappings(args.eslestirme)
    lines, detected_mode = read_ledger(input_path, allowed_groups=mappings.keys())
    console.print(f"[cyan]Algılanan format:[/cyan] {detected_mode} ({len(lines)} 7'li hareket)")

    if not lines:
        grup_liste = "/".join(sorted(mappings.keys()))
        console.print(f"[yellow]{grup_liste} grubunda işlenecek hareket bulunamadı.[/yellow]")
        return 1

    rows, summaries = build_yansitma_vouchers(
        lines=lines,
        mappings=mappings,
        override_fis_tarihi=args.fis_tarihi,
        start_fis_no=args.baslangic_fis_no,
    )

    output_path = (
        args.output.resolve()
        if args.output is not None
        else input_path.with_name(f"{input_path.stem}_Luca_Yansitma.xlsx")
    )
    write_luca_excel(rows, summaries, output_path)

    tbl = Table(title="Yansıtma Fiş Özeti", box=box.SIMPLE_HEAVY)
    tbl.add_column("Fiş No", justify="right")
    tbl.add_column("Tarih", justify="center")
    tbl.add_column("Fiş Açıklama")
    tbl.add_column("Satır", justify="right")
    tbl.add_column("Borç", justify="right")
    tbl.add_column("Alacak", justify="right")
    tbl.add_column("Fark", justify="right")

    for s in summaries:
        tbl.add_row(
            str(s.fis_no),
            s.fis_tarihi,
            s.fis_aciklama,
            str(s.satir_sayisi),
            f"{s.toplam_borc:,.2f}",
            f"{s.toplam_alacak:,.2f}",
            f"[green]{s.fark:,.2f}[/green]",
        )

    console.print(tbl)
    console.print(f"[bold green]✓ Çıktı hazır:[/bold green] {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
