"""TCMB XML ayrıştırma, tatil geri sarma, JPY Unit ölçekleme ve manuel kur testleri."""

from __future__ import annotations

import datetime as dt
import urllib.error
from decimal import Decimal
from email.message import Message

import pytest

from luca_kur_farki.tcmb import fetch_tcmb_rates, merge_rates, parse_manual_rate_arg, parse_tcmb_xml

SAMPLE_TCMB_XML = b"""<?xml version="1.0" encoding="UTF-8"?>
<Tarih_Date Date="11/27/2026">
  <Currency CurrencyCode="USD">
    <Unit>1</Unit>
    <ForexBuying>42.5000</ForexBuying>
    <BanknoteBuying>42.4000</BanknoteBuying>
  </Currency>
  <Currency CurrencyCode="JPY">
    <Unit>100</Unit>
    <ForexBuying>28.1200</ForexBuying>
    <BanknoteBuying>27.9500</BanknoteBuying>
  </Currency>
</Tarih_Date>
"""


def test_parse_tcmb_xml_scales_by_unit() -> None:
    rates = parse_tcmb_xml(SAMPLE_TCMB_XML, rate_date=dt.date(2026, 11, 27))
    assert rates["USD"].forex_buying == Decimal("42.5000")
    assert rates["USD"].banknote_buying == Decimal("42.4000")
    assert rates["JPY"].forex_buying == Decimal("0.2812")
    assert rates["JPY"].banknote_buying == Decimal("0.2795")


def test_fetch_tcmb_rates_rewinds_on_404() -> None:
    visited: list[str] = []

    def fake_fetch(url: str) -> bytes:
        visited.append(url)
        if "29112026" in url or "28112026" in url:
            raise urllib.error.HTTPError(url, 404, "Not Found", Message(), None)
        return SAMPLE_TCMB_XML

    rates, used_date = fetch_tcmb_rates(dt.date(2026, 11, 29), fetcher=fake_fetch)
    assert used_date == dt.date(2026, 11, 27)
    assert len(visited) == 3
    assert rates["USD"].forex_buying == Decimal("42.5000")


def test_manual_rate_parsing_and_offline_merge() -> None:
    assert parse_manual_rate_arg("usd=50,6044") == ("USD", Decimal("50.6044"))
    assert parse_manual_rate_arg("EUR=53.1234") == ("EUR", Decimal("53.1234"))
    with pytest.raises(ValueError):
        parse_manual_rate_arg("USD_50")

    rates = merge_rates(
        target_date=dt.date(2026, 11, 30),
        manual_forex={"USD": Decimal("43.0000")},
        manual_banknote={"USD": Decimal("42.9000")},
        offline=True,
    )
    assert rates["USD"].forex_buying == Decimal("43.0000")
    assert rates["USD"].banknote_buying == Decimal("42.9000")
    assert rates["USD"].source == "Manuel"
