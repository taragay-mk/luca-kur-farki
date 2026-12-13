"""VUK md. 280 aktif/pasif değerleme, kur seçimi ve K5b artık sıfırlama testleri."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal
from pathlib import Path

from luca_kur_farki.models import RateInfo
from luca_kur_farki.parsers import parse_mizan
from luca_kur_farki.valuation import compute_valuation
from tests.conftest import write_synthetic_mizan


def test_vuk_280_active_passive_and_k5b_valuation(tmp_path: Path) -> None:
    val_date = dt.date(2026, 11, 30)
    mizan_path = write_synthetic_mizan(
        tmp_path / "mizan.xlsx",
        [
            # 100 Kasa -> Efektif Alış (42.40): 1000 * 42.40 = 42,400 - 40,000 = +2,400 Kâr (646)
            ["100.01.001", "Kasa USD", "USD", 40000, 0, 40000, 0, None, 1000, 0, 1000, 0, "USD"],
            # 102 Artık bakiye (K5b): dvz=0, tl_net=+150 -> 0 - 150 = -150 Zarar (656)
            ["102.02.001", "Artık USD", "USD", 150, 0, 150, 0, None, 0, 0, 0, 0, "USD"],
            # 120 Alıcılar -> Döviz Alış (42.50): 1000 * 42.50 = 42,500 - 43,000 = -500 Zarar (656)
            ["120.01.001", "Alıcı USD", "USD", 43000, 0, 43000, 0, None, 1000, 0, 1000, 0, "USD"],
            # 320 Satıcılar (pasif alacak bakiyesi): dvz=-1000, tl=-40000
            # degerlenmis = -42500, kur_farki = -42500 - (-40000) = -2500 (320 Alacak, 656 Borç)
            ["320.01.001", "Satıcı USD", "USD", 0, 40000, 0, 40000, None, 0, 1000, 0, 1000, "USD"],
        ],
    )
    mizan = parse_mizan(mizan_path)
    rates = {
        "USD": RateInfo(
            currency="USD",
            forex_buying=Decimal("42.50000"),
            banknote_buying=Decimal("42.40000"),
            source="Test",
            rate_date=val_date,
        )
    }
    res = compute_valuation(mizan, rates, valuation_date=val_date)
    by_code = {line.hesap_kod: line for line in res.lines}

    assert by_code["100.01.001"].kur_turu == "Efektif Alış"
    assert by_code["100.01.001"].kur_farki == Decimal("2400.00")
    assert by_code["100.01.001"].karsi_hesap == "646.01.0001"

    assert by_code["102.02.001"].kur_farki == Decimal("-150.00")
    assert by_code["102.02.001"].karsi_hesap == "656.01.0001"

    assert by_code["120.01.001"].kur_turu == "Döviz Alış"
    assert by_code["120.01.001"].kur_farki == Decimal("-500.00")

    assert by_code["320.01.001"].kur_farki == Decimal("-2500.00")
    assert by_code["320.01.001"].karsi_hesap == "656.01.0001"
    assert (
        "30/11/2026 tarihli kur değerleme işlemi. değerleme kuru: 42,50000"
        in by_code["320.01.001"].detay_aciklama
    )

    assert res.total_kar == Decimal("2400.00")
    assert res.total_zarar == Decimal("3150.00")
    assert res.net_etki == Decimal("-750.00")
