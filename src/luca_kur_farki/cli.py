"""CLI giriş noktası (luca-kur-farki)."""

from __future__ import annotations

import argparse
import datetime as dt
from decimal import Decimal
from pathlib import Path

from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from luca_kur_farki import __version__
from luca_kur_farki.exporters import (
    write_audit_report_xlsx,
    write_luca_voucher_xlsx,
    write_qc_only_xlsx,
)
from luca_kur_farki.models import LUCA_DOLLAR_WARNING, QCReport
from luca_kur_farki.parsers import parse_mizan, parse_muavin
from luca_kur_farki.qc import run_qc
from luca_kur_farki.tcmb import merge_rates, parse_manual_rate_arg
from luca_kur_farki.valuation import compute_valuation


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="luca-kur-farki",
        description=(
            "Luca dövizli mizan ve muavinlerden K1-K5 kalite kontrollü, TCMB XML kurlu "
            "ve VUK md. 280 uyumlu kur farkı değerleme fişi üretir."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("mizan", type=Path, help="Luca dövizli mizan (.xlsx) dosyası.")
    parser.add_argument("muavin", type=Path, help="Luca dövizli muavin (.xlsx) dosyası.")
    parser.add_argument(
        "--tarih", default="", help="Değerleme tarihi YYYY-MM-DD (varsayılan: Mizan)."
    )
    parser.add_argument("--baslangic-hesap", type=int, default=100, help="Başlangıç hesap grubu.")
    parser.add_argument("--bitis-hesap", type=int, default=499, help="Bitiş hesap grubu.")
    parser.add_argument(
        "--haric-hesap",
        action="append",
        default=[],
        help="Hariç tutulacak tam hesap kodu (birden fazla kez verilebilir).",
    )
    parser.add_argument(
        "--kilit-tarihi", default="", help="Son basılan e-Defter tarihi YYYY-MM-DD."
    )
    parser.add_argument("--kilitli-gec", action="store_true", help="Kilitli dönem hatalarını atla.")
    parser.add_argument("--zorla", action="store_true", help="Tüm bloklayıcı QC hatalarını atla.")
    parser.add_argument(
        "--sadece-kontrol",
        action="store_true",
        help="Kur çekmeden yalnızca K1-K5 kalite kontrolünü çalıştır.",
    )
    parser.add_argument(
        "--mukerrer-dahil",
        action="store_true",
        help="Aynı tarihte KF satırı olan (K5a) hesapları da değerlemeye dahil et.",
    )
    parser.add_argument(
        "--kur",
        action="append",
        default=[],
        help="Manuel Döviz Alış kuru (KOD=DEĞER, birden fazla kez verilebilir).",
    )
    parser.add_argument(
        "--efektif-kur",
        action="append",
        default=[],
        help="Manuel Efektif Alış kuru (KOD=DEĞER, birden fazla kez verilebilir).",
    )
    parser.add_argument("--cevrimdisi", action="store_true", help="TCMB HTTP isteği yapma.")
    parser.add_argument("--kar-hesap", default="646.01.0001", help="Kur farkı kâr hesabı.")
    parser.add_argument("--zarar-hesap", default="656.01.0001", help="Kur farkı zarar hesabı.")
    parser.add_argument("--fis-no", default="KF-001", help="Luca fiş numarası.")
    parser.add_argument("--evrak-no", default="", help="Evrak numarası (varsayılan: KF-YYYYAA).")
    parser.add_argument(
        "--detayli-karsi-bacak",
        action="store_true",
        help="646/656 karşı bacağını toplu yerine satır bazlı üret.",
    )
    parser.add_argument("--output-dir", type=Path, default=Path("."), help="Çıktı klasörü.")
    return parser


def _parse_iso_date(raw: str, flag_name: str) -> dt.date:
    try:
        return dt.date.fromisoformat(raw.strip())
    except ValueError as exc:
        raise ValueError(f"Geçersiz {flag_name} tarihi (YYYY-MM-DD bekleniyor): {raw!r}") from exc


def _print_qc_table(console: Console, qc: QCReport) -> None:
    if not qc.findings:
        console.print("[green]✓ K1–K5 kalite kontrolünde bulgu tespit edilmedi.[/green]")
        return
    tbl = Table(title=f"Kalite Kontrol Bulguları ({len(qc.findings)})", box=box.SIMPLE_HEAVY)
    tbl.add_column("Kural", no_wrap=True)
    tbl.add_column("Seviye", no_wrap=True)
    tbl.add_column("Dönem", no_wrap=True)
    tbl.add_column("Hesap", no_wrap=True)
    tbl.add_column("Detay")
    for f in qc.findings[:30]:
        color = "red" if f.seviye == "BLOKLA" else "yellow"
        durum = "Kilitli Dönem" if f.kilitli else "Düzeltilebilir"
        tbl.add_row(f.kural, f"[{color}]{f.seviye}[/{color}]", durum, f.hesap_kod, f.detay)
    console.print(tbl)


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()

    mizan_path = args.mizan.resolve()
    muavin_path = args.muavin.resolve()
    if not mizan_path.is_file():
        console.print(f"[red]Mizan dosyası bulunamadı: {mizan_path}[/red]")
        return 1
    if not muavin_path.is_file():
        console.print(f"[red]Muavin dosyası bulunamadı: {muavin_path}[/red]")
        return 1

    mizan = parse_mizan(mizan_path)
    muavin = parse_muavin(muavin_path)

    if args.tarih.strip():
        val_date = _parse_iso_date(args.tarih, "--tarih")
    elif mizan.end_date is not None:
        val_date = mizan.end_date
    else:
        console.print("[red]Değerleme tarihi belirlenemedi; --tarih YYYY-MM-DD belirtin.[/red]")
        return 1

    kilit_date = (
        _parse_iso_date(args.kilit_tarihi, "--kilit-tarihi") if args.kilit_tarihi.strip() else None
    )

    if mizan.grand_total_diff > Decimal("0.01"):
        console.print(
            f"[yellow]UYARI: Mizan yaprak toplamları ile GENEL TOPLAM farkı: "
            f"{mizan.grand_total_diff:,.2f} TL[/yellow]"
        )

    qc = run_qc(
        mizan,
        muavin,
        valuation_date=val_date,
        baslangic_hesap=args.baslangic_hesap,
        bitis_hesap=args.bitis_hesap,
        haric_hesap=set(args.haric_hesap),
        kilit_tarihi=kilit_date,
    )
    _print_qc_table(console, qc)
    console.print(
        f"[cyan]Kapsam dışı bırakılanlar:[/cyan] 191/391 KDV={qc.excluded_kdv_count}, "
        f"Kapalı TL={qc.excluded_closed_tl_count}, K5a={len(qc.excluded_k5a_accounts)}"
    )

    out_dir = args.output_dir.resolve()
    date_tag = f"{val_date:%Y%m%d}"

    if args.sadece_kontrol:
        qc_path = write_qc_only_xlsx(qc, out_dir / f"kalite_kontrol_rapor_{date_tag}.xlsx")
        console.print(f"[bold cyan]✓ Kalite Kontrol Raporu:[/bold cyan] {qc_path}")
        return 2 if qc.has_blocking else 0

    blocked = False
    if not args.zorla:
        blocked = qc.has_unlocked_blocking if args.kilitli_gec else qc.has_blocking

    if blocked:
        qc_path = write_qc_only_xlsx(qc, out_dir / f"kalite_kontrol_rapor_{date_tag}.xlsx")
        console.print(
            f"[bold red]Bloklayıcı K1–K5 hataları nedeniyle fiş üretilmedi.[/bold red] "
            f"Rapor: {qc_path}"
        )
        return 2

    manual_forex = dict(parse_manual_rate_arg(item) for item in args.kur)
    manual_banknote = dict(parse_manual_rate_arg(item) for item in args.efektif_kur)
    rates = merge_rates(
        target_date=val_date,
        manual_forex=manual_forex,
        manual_banknote=manual_banknote,
        offline=args.cevrimdisi,
    )

    res = compute_valuation(
        mizan,
        rates,
        valuation_date=val_date,
        baslangic_hesap=args.baslangic_hesap,
        bitis_hesap=args.bitis_hesap,
        haric_hesap=set(args.haric_hesap),
        excluded_k5a=qc.excluded_k5a_accounts,
        mukerrer_dahil=args.mukerrer_dahil,
        kar_hesap=args.kar_hesap,
        zarar_hesap=args.zarar_hesap,
        fis_no=args.fis_no,
        evrak_no=args.evrak_no,
    )

    report_path = write_audit_report_xlsx(
        mizan,
        res,
        rates,
        qc,
        out_dir / f"kur_farki_rapor_{date_tag}.xlsx",
        detailed_counter=args.detayli_karsi_bacak,
    )
    console.print(f"[bold green]✓ Denetim Raporu:[/bold green] {report_path}")

    if res.lines:
        fis_path = write_luca_voucher_xlsx(
            res,
            out_dir / f"luca_fis_aktarim_{date_tag}.xlsx",
            detailed_counter=args.detayli_karsi_bacak,
        )
        console.print(f"[bold green]✓ Luca Fiş Aktarımı:[/bold green] {fis_path}")
    else:
        console.print("[yellow]Değerlenecek kur farkı satırı oluşmadı; fiş yazılmadı.[/yellow]")

    console.print(
        f"[bold]Özet:[/bold] Satır={len(res.lines)} | Kâr (646)={res.total_kar:,.2f} TL | "
        f"Zarar (656)={res.total_zarar:,.2f} TL | Net={res.net_etki:,.2f} TL"
    )
    console.print(
        Panel(
            LUCA_DOLLAR_WARNING,
            title="ÖNEMLİ LUCA ($) / İŞLEM DÖVİZ UYARISI",
            border_style="yellow",
        )
    )
    return 0
