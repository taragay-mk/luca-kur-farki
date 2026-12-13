"""K1-K5 Kalite Kontrol kapısı ve kilit tarihi testleri."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from luca_kur_farki.parsers import parse_mizan, parse_muavin
from luca_kur_farki.qc import run_qc
from tests.conftest import write_synthetic_mizan, write_synthetic_muavin


def test_qc_detects_k1_to_k5_and_excludes_kdv_and_closed_tl(tmp_path: Path) -> None:
    val_date = dt.date(2026, 11, 30)
    kilit = dt.date(2026, 10, 31)

    mizan_path = write_synthetic_mizan(
        tmp_path / "mizan.xlsx",
        [
            # K1 + K2 + K4a + K4c üzerinde test edilecek USD banka
            ["102.01.001", "Banka USD", "USD", 130000, 0, 130000, 0, None, 2000, 0, 2000, 0, "USD"],
            # K4b: mizan bakiyesi muavinden farklı
            ["120.01.001", "Alıcı USD", "USD", 50000, 0, 50000, 0, None, 1000, 0, 1000, 0, "USD"],
            # K5a: değerleme tarihinde geçerli KF satırı var
            [
                "120.01.002",
                "Değerlenmiş USD",
                "USD",
                42000,
                0,
                42000,
                0,
                None,
                1000,
                0,
                1000,
                0,
                "USD",
            ],
            # K5b: dvz_net == 0 ama tl_net != 0
            ["102.02.001", "Artık USD", "USD", 150, 0, 150, 0, None, 0, 0, 0, 0, "USD"],
            # K3: açık TL kartında USD işlem (kilitli tarihte)
            ["120.02.001", "Açık TL Cari", "TL", 1000, 0, 1000, 0, None, 0, 0, 0, 0, "TL"],
            # Hariç tutulacak: 191 KDV ve kapalı TL hesap (içinde USD işlem olsa bile K3 dışı)
            ["191.01.001", "İndirilecek KDV", "TL", 500, 0, 500, 0, None, 0, 0, 0, 0, "TL"],
            ["320.09.001", "Kapalı TL Cari", "TL", 1000, 1000, 0, 0, None, 0, 0, 0, 0, "TL"],
        ],
    )

    muavin_path = write_synthetic_muavin(
        tmp_path / "muavin.xlsx",
        [
            (
                "102.01.001",
                "Banka USD",
                [
                    # K1: TL işlem dövizi
                    [dt.date(2026, 11, 2), "MH", "1", "TL hata", 5000, 0, 0, 0, "TL"],
                    # K2: boş döviz ama geçerli KF açıklaması değil
                    [dt.date(2026, 11, 3), "MH", "2", "Normal açıklama", 5000, 0, 0, 0, ""],
                    # K4a: islem_doviz == USD, tl_amt > 0, dvz_amt == 0
                    [dt.date(2026, 11, 4), "MH", "3", "Dövizi sıfır", 1000, 0, 0, 0, "USD"],
                    # K4c için 3 normal + 1 aşırı kur (medyan ~40, biri 200 -> >2x)
                    [dt.date(2026, 11, 5), "MH", "4", "Normal 1", 20000, 0, 500, 0, "USD"],
                    [dt.date(2026, 11, 6), "MH", "5", "Normal 2", 20000, 0, 500, 0, "USD"],
                    [dt.date(2026, 11, 7), "MH", "6", "Normal 3", 20000, 0, 500, 0, "USD"],
                    [dt.date(2026, 11, 8), "MH", "7", "Hatalı kur", 59000, 0, 500, 0, "USD"],
                ],
            ),
            (
                "120.01.001",
                "Alıcı USD",
                [
                    [dt.date(2026, 11, 10), "MH", "8", "Eksik kayıt", 40000, 0, 800, 0, "USD"],
                ],
            ),
            (
                "120.01.002",
                "Değerlenmiş USD",
                [
                    [dt.date(2026, 11, 1), "MH", "9", "Fatura", 40000, 0, 1000, 0, "USD"],
                    [
                        dt.date(2026, 11, 30),
                        "KF",
                        "10",
                        "30/11/2026 tarihli kur değerleme işlemi",
                        2000,
                        0,
                        0,
                        0,
                        "",
                    ],
                ],
            ),
            (
                "102.02.001",
                "Artık USD",
                [
                    [dt.date(2026, 11, 1), "MH", "11", "Giriş", 40150, 0, 1000, 0, "USD"],
                    [dt.date(2026, 11, 2), "MH", "12", "Çıkış", 0, 40000, 0, 1000, "USD"],
                ],
            ),
            (
                "120.02.001",
                "Açık TL Cari",
                [
                    # Kilitli dönem (<= 2026-10-31)
                    [dt.date(2026, 10, 15), "MH", "13", "Kilitli USD", 1000, 0, 0, 0, "USD"],
                ],
            ),
            (
                "191.01.001",
                "İndirilecek KDV",
                [
                    [dt.date(2026, 11, 15), "MH", "14", "KDV", 500, 0, 0, 0, "USD"],
                ],
            ),
            (
                "320.09.001",
                "Kapalı TL Cari",
                [
                    [dt.date(2026, 11, 15), "MH", "15", "Kapalı", 1000, 1000, 0, 0, "USD"],
                ],
            ),
        ],
    )

    mizan = parse_mizan(mizan_path)
    muavin = parse_muavin(muavin_path)
    qc = run_qc(mizan, muavin, valuation_date=val_date, kilit_tarihi=kilit)

    rules = {f.kural for f in qc.findings}
    assert {"K1", "K2", "K3", "K4a", "K4b", "K4c", "K5a", "K5b"}.issubset(rules)
    assert qc.excluded_kdv_count == 1
    assert qc.excluded_closed_tl_count == 1
    assert "120.01.002" in qc.excluded_k5a_accounts

    k3 = [f for f in qc.findings if f.kural == "K3"]
    assert len(k3) == 1
    assert k3[0].kilitli is True
    assert qc.has_locked_blocking is True
    assert qc.has_unlocked_blocking is True
