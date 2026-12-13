"""Sentetik Luca mizan ve muavin .xlsx üreticileri (gizlilik uyumlu, gerçek veri yok)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import openpyxl


def write_synthetic_mizan(
    path: Path,
    rows: list[list[Any]],
    *,
    company: str = "ÖRNEK TİCARET A.Ş.",
    period: str = "01/01/2026-31/12/2026",
    date_range: str = "01/01/2026-30/11/2026",
    grand_total: tuple[float, float, float, float] | None = None,
) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "MİZAN"
    ws.append(["MİZAN"])
    ws.append([company])
    ws.append(["Dönem :", period])
    ws.append(["Tarih Aralığı :", date_range])
    ws.append([])
    ws.append(
        [
            "HESAP KODU",
            "HESAP ADI",
            "DÖVİZ",
            "TL BORÇ",
            "TL ALACAK",
            "TL BORÇ BAKİYESİ",
            "TL ALACAK BAKİYESİ",
            "",
            "DVZ BORÇ",
            "DVZ ALACAK",
            "DVZ BORÇ BAKİYESİ",
            "DVZ ALACAK BAKİYESİ",
            "İŞLEM DÖVİZİ",
        ]
    )
    for row in rows:
        ws.append(row)

    if grand_total is not None:
        ws.append(
            [
                "GENEL TOPLAM :",
                None,
                None,
                grand_total[0],
                grand_total[1],
                grand_total[2],
                grand_total[3],
            ]
        )

    wb.save(path)
    return path


def write_synthetic_muavin(
    path: Path,
    sections: list[tuple[str, str, list[list[Any]]]],
) -> Path:
    """Her bölüm: (hesap_kodu, hesap_adi, [satirlar]) olacak şekilde sentetik muavin yazar."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "MUAVİN"
    ws.append(["MUAVİN DEFTERİ"])
    ws.append(
        [
            "Tarih",
            "Tip",
            "Fiş No",
            "Açıklama",
            "TL Borç",
            "TL Alacak",
            "",
            "",
            "",
            "Dvz Borç",
            "Dvz Alacak",
            "",
            "",
            "İşlem Dövizi",
        ]
    )

    for kod, ad, txns in sections:
        ws.append([f"{kod} {ad}", None, None, None, "TL"])
        for t in txns:
            # t: [tarih, tip, fis_no, aciklama, tl_b, tl_a, dvz_b, dvz_a, islem_doviz]
            row = [
                t[0],
                t[1],
                t[2],
                t[3],
                t[4],
                t[5],
                None,
                None,
                None,
                t[6],
                t[7],
                None,
                None,
                t[8],
            ]
            ws.append(row)
    wb.save(path)
    return path


def make_sample_date(y: int, m: int, d: int) -> dt.date:
    return dt.date(y, m, d)
