"""15 sütunlu Luca fiş aktarım Excel'i, doğrulayıcısı ve 4 sekmeli denetim raporu."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from luca_kur_farki.models import (
    LUCA_DOLLAR_WARNING,
    ZERO,
    MizanData,
    QCReport,
    RateInfo,
    ValuationResult,
    round2,
)

LUCA_SHEET_NAME = "Fiş Aktarım Şablon"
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

_LUCA_HDR_FILL = PatternFill("solid", fgColor="C0C0C0")
_LUCA_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="000000")
_LUCA_BODY_FONT = Font(name="Calibri", size=10, color="000000")

_NAVY_FILL = PatternFill("solid", fgColor="1F4E78")
_SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
_WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
_WARN_FONT = Font(name="Calibri", size=10, bold=True, color="7F6000")
_GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
_GREEN_FONT = Font(name="Calibri", size=10, bold=True, color="375623")
_RED_FILL = PatternFill("solid", fgColor="FCE4D6")
_RED_FONT = Font(name="Calibri", size=10, bold=True, color="9C0006")
_HDR_WHITE = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_REG_FONT = Font(name="Calibri", size=10)
_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_MONEY_FMT = "#,##0.00"
_RATE_FMT = "0.00000"
_DATE_FMT = "dd/mm/yyyy"


def _autofit(ws: Worksheet, min_width: int = 11, max_width: int = 58) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = cell.value
            if val is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                length = 15
            elif isinstance(val, (dt.date, dt.datetime)):
                length = 10
            elif isinstance(val, float):
                length = len(f"{val:,.2f}")
            else:
                length = max((len(line) for line in str(val).splitlines()), default=0)
            max_len = max(max_len, length)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), max_width)


def _build_voucher_entries(
    res: ValuationResult, *, detailed_counter: bool
) -> list[tuple[str, str, Decimal, Decimal]]:
    """(hesap_kod, detay_aciklama, borc, alacak) listesini oluşturur."""
    entries: list[tuple[str, str, Decimal, Decimal]] = []
    for line in res.lines:
        if line.kur_farki > ZERO:
            b, a = line.kur_farki, ZERO
        else:
            b, a = ZERO, abs(line.kur_farki)
        entries.append((line.hesap_kod, line.detay_aciklama, b, a))
        if detailed_counter:
            entries.append((line.karsi_hesap, line.detay_aciklama, a, b))

    if not detailed_counter:
        if res.total_zarar > ZERO:
            entries.append(
                (
                    res.zarar_hesap,
                    f"{res.valuation_date:%d/%m/%Y} tarihli kur farkı gideri toplamı",
                    res.total_zarar,
                    ZERO,
                )
            )
        if res.total_kar > ZERO:
            entries.append(
                (
                    res.kar_hesap,
                    f"{res.valuation_date:%d/%m/%Y} tarihli kur farkı geliri toplamı",
                    ZERO,
                    res.total_kar,
                )
            )
    return entries


def write_luca_voucher_xlsx(
    res: ValuationResult,
    out_path: Path,
    *,
    detailed_counter: bool = False,
) -> Path:
    """Tek sekmeli, 15 sütunlu Luca fiş aktarım şablonunu yazar ve doğrular."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = LUCA_SHEET_NAME
    ws.append(LUCA_15_HEADERS)

    for cell in ws[1]:
        cell.fill = _LUCA_HDR_FILL
        cell.font = _LUCA_HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _BORDER

    entries = _build_voucher_entries(res, detailed_counter=detailed_counter)
    for hesap_kod, detay, borc, alacak in entries:
        ws.append(
            [
                res.fis_no,
                res.valuation_date,
                res.fis_aciklama,
                hesap_kod,
                res.evrak_no,
                res.valuation_date,
                detay,
                float(borc),
                float(alacak),
                None,
                "MF",
                None,
                None,
                None,
                None,
            ]
        )

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=15):
        for cell in row:
            cell.font = _LUCA_BODY_FONT
            cell.border = _BORDER
            if cell.column in (2, 6):
                cell.number_format = _DATE_FMT
                cell.alignment = Alignment(horizontal="center")
            elif cell.column in (8, 9):
                cell.number_format = _MONEY_FMT
                cell.alignment = Alignment(horizontal="right")

    _autofit(ws)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    validate_luca_voucher_xlsx(out_path)
    return out_path


def validate_luca_voucher_xlsx(path: Path) -> None:
    """Üretilen Luca 15 sütunlu fiş aktarım Excel'ini programatik olarak doğrular."""
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        if wb.sheetnames != [LUCA_SHEET_NAME]:
            raise ValueError(f"Beklenen tek sekme {LUCA_SHEET_NAME!r}, bulunan: {wb.sheetnames!r}")
        ws = wb[LUCA_SHEET_NAME]
        headers = [ws.cell(1, c).value for c in range(1, 16)]
        if headers != LUCA_15_HEADERS:
            raise ValueError(f"15 başlık uyuşmuyor: {headers!r}")
        if ws.max_row < 2:
            raise ValueError("Fiş aktarım şablonunda veri satırı bulunamadı.")

        evrak_nos: set[str] = set()
        sum_borc = ZERO
        sum_alacak = ZERO
        for r in range(2, ws.max_row + 1):
            belge_turu = ws.cell(r, 11).value
            if belge_turu != "MF":
                raise ValueError(f"Satır {r} Belge Türü 'MF' değil: {belge_turu!r}")

            fis_tar = ws.cell(r, 2).value
            evr_tar = ws.cell(r, 6).value
            f_date = fis_tar.date() if isinstance(fis_tar, dt.datetime) else fis_tar
            e_date = evr_tar.date() if isinstance(evr_tar, dt.datetime) else evr_tar
            if not isinstance(f_date, dt.date) or f_date != e_date:
                raise ValueError(
                    f"Satır {r} Fiş Tarihi ({fis_tar!r}) != Evrak Tarihi ({evr_tar!r})"
                )

            evr_no = str(ws.cell(r, 5).value or "").strip()
            if not evr_no:
                raise ValueError(f"Satır {r} Evrak No boş olamaz.")
            evrak_nos.add(evr_no)

            for empty_col, col_name in (
                (12, "Para Birimi"),
                (13, "Kur"),
                (14, "Döviz Tutar"),
            ):
                if ws.cell(r, empty_col).value is not None:
                    raise ValueError(f"Satır {r} {col_name} boş olmalıdır.")

            sum_borc += round2(Decimal(str(ws.cell(r, 8).value or 0)))
            sum_alacak += round2(Decimal(str(ws.cell(r, 9).value or 0)))

        if len(evrak_nos) != 1:
            raise ValueError(f"Tek fişte tek Evrak No olmalı, bulunanlar: {sorted(evrak_nos)}")
        if sum_borc != sum_alacak:
            raise ValueError(f"Fiş denk değil: Borç={sum_borc} != Alacak={sum_alacak}")
    finally:
        wb.close()


def _write_qc_sheet(ws: Worksheet, qc: QCReport) -> None:
    ws.append(
        [
            "Kural",
            "Seviye",
            "Dönem Durumu",
            "Hesap Kodu",
            "Hesap Adı",
            "Döviz",
            "Tarih",
            "Fiş No",
            "Açıklama",
            "Detay",
        ]
    )
    for cell in ws[1]:
        cell.fill = _NAVY_FILL
        cell.font = _HDR_WHITE
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _BORDER

    for f in qc.findings:
        r = ws.max_row + 1
        durum = "Kilitli Dönem" if f.kilitli else "Düzeltilebilir"
        ws.append(
            [
                f.kural,
                f.seviye,
                durum,
                f.hesap_kod,
                f.hesap_ad,
                f.hesap_doviz,
                f.tarih,
                f.fis_no,
                f.aciklama,
                f.detay,
            ]
        )
        for c in range(1, 11):
            cell = ws.cell(r, c)
            cell.border = _BORDER
            cell.font = _RED_FONT if f.seviye == "BLOKLA" else _REG_FONT
            if f.seviye == "BLOKLA":
                cell.fill = _RED_FILL
            if c == 7 and f.tarih is not None:
                cell.number_format = _DATE_FMT
                cell.alignment = Alignment(horizontal="center")

    ws.append([])
    summary_start = ws.max_row + 1
    ws.append(["OTOMATİK ELEME VE KAPSAM ÖZETİ", "Adet / Bilgi"])
    for c in range(1, 3):
        ws.cell(summary_start, c).fill = _SUB_FILL
        ws.cell(summary_start, c).font = _BOLD_FONT
        ws.cell(summary_start, c).border = _BORDER

    excl_rows = [
        ("K3 Harici 191/391 KDV Hesapları", qc.excluded_kdv_count),
        ("K3 Harici Kapalı TL Hesaplar (|TL Net| < 0,005)", qc.excluded_closed_tl_count),
        (
            "K5a Mükerrer Değerleme Harici Hesaplar",
            ", ".join(sorted(qc.excluded_k5a_accounts)) or "Yok",
        ),
    ]
    for lbl, val in excl_rows:
        r = ws.max_row + 1
        ws.append([lbl, val])
        ws.cell(r, 1).border = _BORDER
        ws.cell(r, 2).border = _BORDER
        ws.cell(r, 1).font = _REG_FONT
        ws.cell(r, 2).font = _BOLD_FONT

    ws.freeze_panes = "A2"
    _autofit(ws)


def write_qc_only_xlsx(qc: QCReport, out_path: Path) -> Path:
    """Bloklayıcı kalite kontrol hatası durumunda yalnızca QC raporu Excel'i yazar."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Kalite Kontrol"
    _write_qc_sheet(ws, qc)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def write_audit_report_xlsx(
    mizan: MizanData,
    res: ValuationResult,
    rates: dict[str, RateInfo],
    qc: QCReport,
    out_path: Path,
    *,
    detailed_counter: bool = False,
) -> Path:
    """4 sekmeli denetim & hızlı fiş giriş Excel raporunu üretir."""
    wb = openpyxl.Workbook()

    # 1. Özet Sekmesi
    ws_ozet = wb.active
    assert ws_ozet is not None
    ws_ozet.title = "Özet"
    ws_ozet["A1"] = f"{mizan.company or 'Mükellef'} — KUR FARKI DEĞERLEME ÖZETİ"
    ws_ozet["A1"].font = Font(name="Calibri", size=12, bold=True, color="1F4E78")

    ws_ozet["A2"] = f"LUCA ($) UYARISI: {LUCA_DOLLAR_WARNING}"
    ws_ozet.merge_cells("A2:E2")
    ws_ozet["A2"].fill = _WARN_FILL
    ws_ozet["A2"].font = _WARN_FONT
    ws_ozet["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws_ozet.row_dimensions[2].height = 54

    ws_ozet.append([])
    rate_hdr_r = ws_ozet.max_row + 1
    ws_ozet.append(["Para Birimi", "Döviz Alış", "Efektif Alış", "Kaynak", "Kur Tarihi"])
    for c in range(1, 6):
        cell = ws_ozet.cell(rate_hdr_r, c)
        cell.fill = _NAVY_FILL
        cell.font = _HDR_WHITE
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center")

    used_ccys = sorted({line.hesap_doviz for line in res.lines})
    for ccy in used_ccys:
        ri = rates.get(ccy)
        r = ws_ozet.max_row + 1
        ws_ozet.append(
            [
                ccy,
                float(ri.forex_buying) if ri and ri.forex_buying is not None else None,
                float(ri.banknote_buying) if ri and ri.banknote_buying is not None else None,
                ri.source if ri else "-",
                ri.rate_date if ri else None,
            ]
        )
        for c in range(1, 6):
            cell = ws_ozet.cell(r, c)
            cell.border = _BORDER
            cell.font = _REG_FONT
            if c in (2, 3) and cell.value is not None:
                cell.number_format = _RATE_FMT
                cell.alignment = Alignment(horizontal="right")
            elif c == 5 and cell.value is not None:
                cell.number_format = _DATE_FMT
                cell.alignment = Alignment(horizontal="center")

    ws_ozet.append([])
    grp_hdr_r = ws_ozet.max_row + 1
    ws_ozet.append(["Ana Grup", "Hesap Adedi", "TL Net Bakiye", "Değerlenmiş TL", "Kur Farkı (TL)"])
    for c in range(1, 6):
        cell = ws_ozet.cell(grp_hdr_r, c)
        cell.fill = _NAVY_FILL
        cell.font = _HDR_WHITE
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center")

    det_end_row = max(2, len(res.lines) + 1)
    grp_start_r = ws_ozet.max_row + 1
    ana_gruplar = sorted({line.ana_grup for line in res.lines})
    for grp in ana_gruplar:
        r = ws_ozet.max_row + 1
        crit = f"'Değerleme Detay'!$C$2:$C${det_end_row},A{r}"
        ws_ozet.append(
            [
                grp,
                f"=COUNTIF({crit})",
                f"=SUMIF({crit},'Değerleme Detay'!$E$2:$E${det_end_row})",
                f"=SUMIF({crit},'Değerleme Detay'!$J$2:$J${det_end_row})",
                f"=SUMIF({crit},'Değerleme Detay'!$K$2:$K${det_end_row})",
            ]
        )
        for c in range(1, 6):
            cell = ws_ozet.cell(r, c)
            cell.border = _BORDER
            cell.font = _REG_FONT
            if c in (3, 4, 5):
                cell.number_format = _MONEY_FMT
                cell.alignment = Alignment(horizontal="right")
            elif c == 2:
                cell.alignment = Alignment(horizontal="right")

    grp_end_r = ws_ozet.max_row
    tot_r = grp_end_r + 1
    ws_ozet.append(
        [
            "TOPLAM",
            f"=SUM(B{grp_start_r}:B{grp_end_r})" if ana_gruplar else 0,
            f"=SUM(C{grp_start_r}:C{grp_end_r})" if ana_gruplar else 0.0,
            f"=SUM(D{grp_start_r}:D{grp_end_r})" if ana_gruplar else 0.0,
            f"=SUM(E{grp_start_r}:E{grp_end_r})" if ana_gruplar else 0.0,
        ]
    )
    for c in range(1, 6):
        cell = ws_ozet.cell(tot_r, c)
        cell.fill = _SUB_FILL
        cell.font = _BOLD_FONT
        cell.border = _BORDER
        if c in (3, 4, 5):
            cell.number_format = _MONEY_FMT
            cell.alignment = Alignment(horizontal="right")

    _autofit(ws_ozet)

    # 2. Değerleme Detay Sekmesi
    ws_det = wb.create_sheet("Değerleme Detay")
    ws_det.append(
        [
            "Hesap Kodu",
            "Hesap Adı",
            "Ana Grup",
            "Döviz Cinsi",
            "TL Net Bakiye",
            "Döviz Net Bakiye",
            "Kur Türü",
            "Karşı Hesap",
            "Uygulanan Kur",
            "Değerlenmiş TL",
            "Kur Farkı (TL)",
            "Sonuç",
            "Detay Açıklama",
        ]
    )
    for cell in ws_det[1]:
        cell.fill = _NAVY_FILL
        cell.font = _HDR_WHITE
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _BORDER

    for line in res.lines:
        r = ws_det.max_row + 1
        ws_det.append(
            [
                line.hesap_kod,
                line.hesap_ad,
                line.ana_grup,
                line.hesap_doviz,
                float(line.tl_net),
                float(line.dvz_net),
                line.kur_turu,
                line.karsi_hesap,
                float(line.kur),
                f"=ROUND(F{r}*I{r},2)",
                f"=ROUND(J{r}-E{r},2)",
                f'=IF(K{r}>0,"Kur Farkı Kârı",IF(K{r}<0,"Kur Farkı Zararı","Fark Yok"))',
                line.detay_aciklama,
            ]
        )
        for c in range(1, 14):
            cell = ws_det.cell(r, c)
            cell.border = _BORDER
            cell.font = _REG_FONT
            if c in (5, 6, 10, 11):
                cell.number_format = _MONEY_FMT
                cell.alignment = Alignment(horizontal="right")
            elif c == 9:
                cell.number_format = _RATE_FMT
                cell.alignment = Alignment(horizontal="right")

    if res.lines:
        ws_det.conditional_formatting.add(
            f"K2:K{ws_det.max_row}",
            CellIsRule(operator="greaterThan", formula=["0"], fill=_GREEN_FILL, font=_GREEN_FONT),
        )
        ws_det.conditional_formatting.add(
            f"K2:K{ws_det.max_row}",
            CellIsRule(operator="lessThan", formula=["0"], fill=_RED_FILL, font=_RED_FONT),
        )
    ws_det.freeze_panes = "A2"
    ws_det.auto_filter.ref = f"A1:M{max(1, ws_det.max_row)}"
    _autofit(ws_det)

    # 3. KF Fiş Giriş Tablosu
    ws_kf = wb.create_sheet("KF Fiş Giriş Tablosu")
    ws_kf.append(["#", "Hesap Kodu", "Borç (TL)", "Alacak (TL)", "Detay Açıklama"])
    for cell in ws_kf[1]:
        cell.fill = _NAVY_FILL
        cell.font = _HDR_WHITE
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _BORDER

    entries = _build_voucher_entries(res, detailed_counter=detailed_counter)
    for idx, (hesap_kod, detay, borc, alacak) in enumerate(entries, start=1):
        r = ws_kf.max_row + 1
        ws_kf.append([idx, hesap_kod, float(borc), float(alacak), detay])
        for c in range(1, 6):
            cell = ws_kf.cell(r, c)
            cell.border = _BORDER
            cell.font = _REG_FONT
            if c in (3, 4):
                cell.number_format = _MONEY_FMT
                cell.alignment = Alignment(horizontal="right")

    kf_end = ws_kf.max_row
    kf_tot = kf_end + 1
    ws_kf.append(
        [
            "",
            "TOPLAM",
            f"=SUM(C2:C{kf_end})" if entries else 0.0,
            f"=SUM(D2:D{kf_end})" if entries else 0.0,
            "",
        ]
    )
    for c in range(1, 6):
        cell = ws_kf.cell(kf_tot, c)
        cell.fill = _SUB_FILL
        cell.font = _BOLD_FONT
        cell.border = _BORDER
        if c in (3, 4):
            cell.number_format = _MONEY_FMT
            cell.alignment = Alignment(horizontal="right")

    ws_kf.freeze_panes = "A2"
    _autofit(ws_kf)

    # 4. Kalite Kontrol Sekmesi
    ws_qc = wb.create_sheet("Kalite Kontrol")
    _write_qc_sheet(ws_qc, qc)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
