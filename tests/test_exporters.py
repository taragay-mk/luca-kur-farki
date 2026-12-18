"""14 sütunlu Luca şablonu, 4 sekmeli denetim raporu ve uçtan uca CLI testleri."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from luca_kur_farki.cli import main
from luca_kur_farki.exporters import LUCA_14_HEADERS, LUCA_SHEET_NAME
from luca_kur_farki.models import LUCA_DOLLAR_WARNING
from tests.conftest import write_synthetic_mizan, write_synthetic_muavin


def test_end_to_end_cli_offline_outputs_and_blocking_exit_code(tmp_path: Path) -> None:
    mizan_path = write_synthetic_mizan(
        tmp_path / "mizan.xlsx",
        [
            ["100.01.001", "Kasa USD", "USD", 40000, 0, 40000, 0, None, 1000, 0, 1000, 0, "USD"],
            ["320.01.001", "Satıcı USD", "USD", 0, 40000, 0, 40000, None, 0, 1000, 0, 1000, "USD"],
        ],
    )
    muavin_path = write_synthetic_muavin(
        tmp_path / "muavin.xlsx",
        [
            (
                "100.01.001",
                "Kasa USD",
                [[dt.date(2026, 11, 1), "MH", "1", "Giriş", 40000, 0, 1000, 0, "USD"]],
            ),
            (
                "320.01.001",
                "Satıcı USD",
                [[dt.date(2026, 11, 1), "MH", "2", "Alış", 0, 40000, 0, 1000, "USD"]],
            ),
        ],
    )
    out_dir = tmp_path / "out"
    rc = main(
        [
            str(mizan_path),
            str(muavin_path),
            "--cevrimdisi",
            "--kur",
            "USD=42,5000",
            "--efektif-kur",
            "USD=42,4000",
            "--output-dir",
            str(out_dir),
        ]
    )
    assert rc == 0

    fis_path = out_dir / "luca_fis_aktarim_20261130.xlsx"
    rapor_path = out_dir / "kur_farki_rapor_20261130.xlsx"
    assert fis_path.is_file()
    assert rapor_path.is_file()

    # 14 sütunlu tek sekme doğrulaması
    wb_fis = openpyxl.load_workbook(fis_path)
    assert wb_fis.sheetnames == [LUCA_SHEET_NAME]
    ws_fis = wb_fis[LUCA_SHEET_NAME]
    assert ws_fis.max_column == 14
    assert [ws_fis.cell(1, c).value for c in range(1, 15)] == LUCA_14_HEADERS
    assert ws_fis.cell(1, 1).fill.fgColor.rgb.endswith("C0C0C0")
    assert ws_fis.cell(1, 1).font.bold is True
    assert ws_fis.max_row == 5  # 2 hesap + 656 + 646 (alt toplam satırı yok)

    # 4 sekmeli denetim raporu doğrulaması
    wb_rep = openpyxl.load_workbook(rapor_path)
    assert wb_rep.sheetnames == [
        "Özet",
        "Değerleme Detay",
        "KF Fiş Giriş Tablosu",
        "Kalite Kontrol",
    ]
    assert LUCA_DOLLAR_WARNING[:40] in str(wb_rep["Özet"]["A2"].value)
    assert wb_rep["Değerleme Detay"]["J2"].value == "=ROUND(F2*I2,2)"
    assert wb_rep["Değerleme Detay"]["K2"].value == "=ROUND(J2-E2,2)"
    assert wb_rep["KF Fiş Giriş Tablosu"]["B6"].value == "TOPLAM"


def test_blocking_qc_returns_exit_code_2_and_writes_qc_report(tmp_path: Path) -> None:
    mizan_path = write_synthetic_mizan(
        tmp_path / "mizan_bad.xlsx",
        [
            ["102.01.001", "Banka USD", "USD", 5000, 0, 5000, 0, None, 0, 0, 0, 0, "USD"],
        ],
    )
    muavin_path = write_synthetic_muavin(
        tmp_path / "muavin_bad.xlsx",
        [
            (
                "102.01.001",
                "Banka USD",
                [[dt.date(2026, 11, 2), "MH", "1", "Hatalı satır", 5000, 0, 0, 0, "TL"]],
            )
        ],
    )
    out_dir = tmp_path / "blocked"
    rc = main([str(mizan_path), str(muavin_path), "--cevrimdisi", "--output-dir", str(out_dir)])
    assert rc == 2
    assert (out_dir / "kalite_kontrol_rapor_20261130.xlsx").is_file()
    assert not (out_dir / "luca_fis_aktarim_20261130.xlsx").exists()
