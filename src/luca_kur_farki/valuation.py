"""VUK md. 280 uyumlu kur farkı değerleme motoru."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal

from luca_kur_farki.models import (
    ZERO,
    MizanData,
    RateInfo,
    ValuationLine,
    ValuationResult,
    round2,
)


def _format_rate_tr(rate: Decimal) -> str:
    return f"{rate:.5f}".replace(".", ",")


def compute_valuation(
    mizan: MizanData,
    rates: dict[str, RateInfo],
    *,
    valuation_date: dt.date,
    baslangic_hesap: int = 100,
    bitis_hesap: int = 499,
    haric_hesap: set[str] | None = None,
    excluded_k5a: set[str] | None = None,
    mukerrer_dahil: bool = False,
    kar_hesap: str = "646.01.0001",
    zarar_hesap: str = "656.01.0001",
    fis_no: str = "KF-001",
    evrak_no: str = "",
) -> ValuationResult:
    """Aktif (1xx/2xx) ve pasif (3xx/4xx) hesapları tek işaretli formülle değerler."""
    haric = haric_hesap or set()
    k5a_skip = set() if mukerrer_dahil else (excluded_k5a or set())
    resolved_evrak = evrak_no.strip() or f"KF-{valuation_date:%Y%m}"

    lines: list[ValuationLine] = []
    total_kar = ZERO
    total_zarar = ZERO

    for acc in mizan.leaf_accounts:
        if not (baslangic_hesap <= acc.ana_grup <= bitis_hesap):
            continue
        if acc.kod in haric or acc.kod in k5a_skip:
            continue
        if acc.hesap_doviz == "TL":
            continue
        if acc.dvz_net == ZERO and acc.tl_net == ZERO:
            continue

        is_kasa = acc.ana_grup == 100
        kur_turu = "Efektif Alış" if is_kasa else "Döviz Alış"
        rate_info = rates.get(acc.hesap_doviz)
        if acc.dvz_net == ZERO:
            # K5b: dvz_net == 0 iken kur olsa da olmasa da değerlenmiş TL sıfırdır
            kur = (
                (rate_info.banknote_buying if is_kasa else rate_info.forex_buying)
                if rate_info is not None
                else None
            ) or ZERO
        else:
            if rate_info is None:
                raise ValueError(
                    f"{acc.kod} ({acc.hesap_doviz}) hesabı için değerleme kuru bulunamadı."
                )
            kur_raw = rate_info.banknote_buying if is_kasa else rate_info.forex_buying
            if kur_raw is None:
                raise ValueError(
                    f"{acc.kod} ({acc.hesap_doviz}) için {kur_turu} kuru tanımlı değil."
                )
            kur = kur_raw

        degerlenmis_tl = round2(acc.dvz_net * kur)
        kur_farki = round2(degerlenmis_tl - acc.tl_net)
        if kur_farki == ZERO:
            continue

        if kur_farki > ZERO:
            karsi = kar_hesap
            total_kar += kur_farki
        else:
            karsi = zarar_hesap
            total_zarar += abs(kur_farki)

        detay = (
            f"{valuation_date:%d/%m/%Y} tarihli kur değerleme işlemi. "
            f"değerleme kuru: {_format_rate_tr(kur)}"
        )
        lines.append(
            ValuationLine(
                hesap_kod=acc.kod,
                hesap_ad=acc.ad,
                ana_grup=acc.ana_grup,
                hesap_doviz=acc.hesap_doviz,
                tl_net=acc.tl_net,
                dvz_net=acc.dvz_net,
                kur=kur,
                kur_turu=kur_turu,
                degerlenmis_tl=degerlenmis_tl,
                kur_farki=kur_farki,
                karsi_hesap=karsi,
                detay_aciklama=detay,
            )
        )

    return ValuationResult(
        lines=lines,
        valuation_date=valuation_date,
        kar_hesap=kar_hesap,
        zarar_hesap=zarar_hesap,
        evrak_no=resolved_evrak,
        fis_no=fis_no,
        fis_aciklama=f"{valuation_date:%d/%m/%Y} Kur Değerleme Mahsup Fişi",
        total_kar=round2(total_kar),
        total_zarar=round2(total_zarar),
        net_etki=round2(total_kar - total_zarar),
    )
