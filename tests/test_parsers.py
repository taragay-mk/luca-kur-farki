"""Mizan ve muavin ayrıştırıcı testleri."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal
from pathlib import Path

from luca_kur_farki.parsers import parse_date, parse_decimal, parse_mizan, parse_muavin
from tests.conftest import write_synthetic_mizan, write_synthetic_muavin


def test_parse_decimal_and_date_formats() -> None:
    assert parse_decimal("1.234,56") == Decimal("1234.56")
    assert parse_decimal("1,234.56") == Decimal("1234.56")
    assert parse_decimal("42,505") == Decimal("42.51")  # ROUND_HALF_UP
    assert parse_decimal(None) == Decimal("0.00")

    assert parse_date(dt.datetime(2026, 11, 30, 14, 0)) == dt.date(2026, 11, 30)
    assert parse_date(dt.date(2026, 11, 30)) == dt.date(2026, 11, 30)
    assert parse_date("30/11/2026") == dt.date(2026, 11, 30)
    assert parse_date("30.11.2026") == dt.date(2026, 11, 30)
    assert parse_date("2026-11-30") == dt.date(2026, 11, 30)
    assert parse_date("geçersiz") is None


def test_parse_mizan_skips_parent_rows_and_checks_grand_total(tmp_path: Path) -> None:
    mizan_path = write_synthetic_mizan(
        tmp_path / "mizan.xlsx",
        [
            # Üst grup satırı (C sütunu boş -> atlanmalı)
            ["100", "KASA", None, 40000, 0, 40000, 0, None, 1000, 0, 1000, 0, None],
            ["100.01.001", "USD Kasa", "USD", 40000, 0, 40000, 0, None, 1000, 0, 1000, 0, "USD"],
            [
                "320.01.001",
                "Yurtdışı Satıcı",
                "USD",
                0,
                40000,
                0,
                40000,
                None,
                0,
                1000,
                0,
                1000,
                "USD",
            ],
        ],
        grand_total=(40000.0, 40000.0, 40000.0, 40000.0),
    )

    m = parse_mizan(mizan_path)
    assert m.company == "ÖRNEK TİCARET A.Ş."
    assert m.end_date == dt.date(2026, 11, 30)
    assert "100" not in m.accounts
    assert len(m.leaf_accounts) == 2
    assert m.grand_total_diff == Decimal("0.00")


def test_parse_muavin_multiple_date_formats(tmp_path: Path) -> None:
    muavin_path = write_synthetic_muavin(
        tmp_path / "muavin.xlsx",
        [
            (
                "102.01.001",
                "Banka USD",
                [
                    [dt.date(2026, 11, 1), "MH", "1", "Açılış", 40000, 0, 1000, 0, "USD"],
                    ["15/11/2026", "MH", "2", "Tahsilat", 20000, 0, 500, 0, "USD"],
                    ["20.11.2026", "MH", "3", "Ödeme", 0, 10000, 0, 250, "USD"],
                    [
                        "2026-11-30",
                        "KF",
                        "4",
                        "30/11/2026 tarihli kur değerleme işlemi",
                        500,
                        0,
                        0,
                        0,
                        "",
                    ],
                ],
            )
        ],
    )
    mv = parse_muavin(muavin_path)
    txns = mv.txns_by_account["102.01.001"]
    assert len(txns) == 4
    assert [t.tarih for t in txns] == [
        dt.date(2026, 11, 1),
        dt.date(2026, 11, 15),
        dt.date(2026, 11, 20),
        dt.date(2026, 11, 30),
    ]
    assert txns[3].islem_doviz == ""
