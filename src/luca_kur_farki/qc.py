"""K1-K5 Kalite Kontrol Kapısı (100-499 Bilanço Hesapları)."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal
from statistics import median

from luca_kur_farki.models import (
    CLOSED_TL_EPS,
    DIFF_EPS,
    ZERO,
    MizanData,
    MuavinData,
    MuavinTxn,
    QCFinding,
    QCReport,
    tr_lower,
)

KDV_ANA_GRUPLAR = {191, 391}


def is_valid_kf_row(txn: MuavinTxn) -> bool:
    """Geçerli kur değerleme satırı kriterini kontrol eder."""
    return (
        "kur değerleme" in tr_lower(txn.aciklama)
        and txn.dvz_borc == ZERO
        and txn.dvz_alacak == ZERO
    )


def _is_locked(txn_date: dt.date | None, kilit_tarihi: dt.date | None) -> bool:
    return kilit_tarihi is not None and txn_date is not None and txn_date <= kilit_tarihi


def run_qc(
    mizan: MizanData,
    muavin: MuavinData,
    *,
    valuation_date: dt.date | None,
    baslangic_hesap: int = 100,
    bitis_hesap: int = 499,
    haric_hesap: set[str] | None = None,
    kilit_tarihi: dt.date | None = None,
) -> QCReport:
    """Mizan ve muavin üzerinde K1-K5 kalite kontrol kurallarını çalıştırır."""
    report = QCReport()
    haric = haric_hesap or set()

    for acc in mizan.leaf_accounts:
        if not (baslangic_hesap <= acc.ana_grup <= bitis_hesap):
            continue
        if acc.kod in haric:
            continue

        txns = muavin.txns_by_account.get(acc.kod, [])

        # TL kartlı hesaplar -> K3 (191/391 ve kapalı TL hesaplar hariç)
        if acc.hesap_doviz == "TL":
            if acc.ana_grup in KDV_ANA_GRUPLAR:
                report.excluded_kdv_count += 1
                continue
            if abs(acc.tl_net) < CLOSED_TL_EPS:
                report.excluded_closed_tl_count += 1
                continue
            for t in txns:
                if t.islem_doviz not in ("", "TL"):
                    report.findings.append(
                        QCFinding(
                            kural="K3",
                            seviye="BLOKLA",
                            hesap_kod=acc.kod,
                            hesap_ad=acc.ad,
                            hesap_doviz=acc.hesap_doviz,
                            tarih=t.tarih,
                            fis_no=t.fis_no,
                            aciklama=t.aciklama,
                            kilitli=_is_locked(t.tarih, kilit_tarihi),
                            detay=f"TL kartlı açık hesapta yabancı para işlemi ({t.islem_doviz})",
                        )
                    )
            continue

        # Döviz kartlı hesaplar -> K1, K2, K4a, K4b, K4c, K5a, K5b
        implied_rates: list[tuple[MuavinTxn, Decimal]] = []
        has_same_date_kf = False

        for t in txns:
            locked = _is_locked(t.tarih, kilit_tarihi)
            if t.islem_doviz and t.islem_doviz != acc.hesap_doviz:
                report.findings.append(
                    QCFinding(
                        kural="K1",
                        seviye="BLOKLA",
                        hesap_kod=acc.kod,
                        hesap_ad=acc.ad,
                        hesap_doviz=acc.hesap_doviz,
                        tarih=t.tarih,
                        fis_no=t.fis_no,
                        aciklama=t.aciklama,
                        kilitli=locked,
                        detay=(
                            f"İşlem dövizi ({t.islem_doviz}) kart dövizinden ({acc.hesap_doviz}) "
                            "farklı"
                        ),
                    )
                )
            elif not t.islem_doviz and not is_valid_kf_row(t):
                report.findings.append(
                    QCFinding(
                        kural="K2",
                        seviye="BLOKLA",
                        hesap_kod=acc.kod,
                        hesap_ad=acc.ad,
                        hesap_doviz=acc.hesap_doviz,
                        tarih=t.tarih,
                        fis_no=t.fis_no,
                        aciklama=t.aciklama,
                        kilitli=locked,
                        detay="İşlem dövizi boş ve geçerli kur değerleme satırı değil",
                    )
                )

            if t.islem_doviz == acc.hesap_doviz:
                if t.dvz_amt == ZERO and t.tl_amt > ZERO:
                    report.findings.append(
                        QCFinding(
                            kural="K4a",
                            seviye="BLOKLA",
                            hesap_kod=acc.kod,
                            hesap_ad=acc.ad,
                            hesap_doviz=acc.hesap_doviz,
                            tarih=t.tarih,
                            fis_no=t.fis_no,
                            aciklama=t.aciklama,
                            kilitli=locked,
                            detay=f"TL tutar ({t.tl_amt:,.2f}) var ancak döviz tutarı 0",
                        )
                    )
                elif t.dvz_amt > ZERO and t.tl_amt > ZERO:
                    implied_rates.append((t, t.tl_amt / t.dvz_amt))

            if valuation_date is not None and t.tarih == valuation_date and is_valid_kf_row(t):
                has_same_date_kf = True

        # K4b: Mizan-Muavin bakiye mutabakatı
        muavin_tl_net = sum((t.tl_borc - t.tl_alacak for t in txns), ZERO)
        muavin_dvz_net = sum((t.dvz_borc - t.dvz_alacak for t in txns), ZERO)
        tl_diff = abs(acc.tl_net - muavin_tl_net)
        dvz_diff = abs(acc.dvz_net - muavin_dvz_net)
        if tl_diff > DIFF_EPS or dvz_diff > DIFF_EPS:
            report.findings.append(
                QCFinding(
                    kural="K4b",
                    seviye="BLOKLA",
                    hesap_kod=acc.kod,
                    hesap_ad=acc.ad,
                    hesap_doviz=acc.hesap_doviz,
                    tarih=None,
                    fis_no="",
                    aciklama="Mizan–Muavin Mutabakatı",
                    kilitli=False,
                    detay=(
                        f"TL fark={tl_diff:,.2f} (Mizan={acc.tl_net:,.2f}, "
                        f"Muavin={muavin_tl_net:,.2f}) | "
                        f"Dvz fark={dvz_diff:,.2f} (Mizan={acc.dvz_net:,.2f}, "
                        f"Muavin={muavin_dvz_net:,.2f})"
                    ),
                )
            )

        # K4c: En az 3 dövizli satırda medyanın %50 altı veya 2x üstü kur uyarısı
        if len(implied_rates) >= 3:
            med_rate = Decimal(str(median([r for _, r in implied_rates])))
            low_lim = med_rate * Decimal("0.5")
            high_lim = med_rate * Decimal("2")
            for t, rate in implied_rates:
                if rate < low_lim or rate > high_lim:
                    report.findings.append(
                        QCFinding(
                            kural="K4c",
                            seviye="UYARI",
                            hesap_kod=acc.kod,
                            hesap_ad=acc.ad,
                            hesap_doviz=acc.hesap_doviz,
                            tarih=t.tarih,
                            fis_no=t.fis_no,
                            aciklama=t.aciklama,
                            kilitli=_is_locked(t.tarih, kilit_tarihi),
                            detay=(
                                f"Zımni kur ({rate:.4f}) hesap medyanının ({med_rate:.4f}) "
                                "dışında (<%50 veya >2x)"
                            ),
                        )
                    )

        # K5a: Aynı değerleme tarihinde zaten geçerli KF satırı mevcut
        if has_same_date_kf and valuation_date is not None:
            report.excluded_k5a_accounts.add(acc.kod)
            report.findings.append(
                QCFinding(
                    kural="K5a",
                    seviye="UYARI",
                    hesap_kod=acc.kod,
                    hesap_ad=acc.ad,
                    hesap_doviz=acc.hesap_doviz,
                    tarih=valuation_date,
                    fis_no="",
                    aciklama=f"{valuation_date:%d/%m/%Y} tarihli KF satırı mevcut",
                    kilitli=False,
                    detay="Mükerrer değerlemeyi önlemek için hariç tutuldu (--mukerrer-dahil)",
                )
            )

        # K5b: Döviz bakiyesi 0 ama TL bakiyesi açık
        if acc.dvz_net == ZERO and acc.tl_net != ZERO:
            report.findings.append(
                QCFinding(
                    kural="K5b",
                    seviye="UYARI",
                    hesap_kod=acc.kod,
                    hesap_ad=acc.ad,
                    hesap_doviz=acc.hesap_doviz,
                    tarih=valuation_date,
                    fis_no="",
                    aciklama="Döviz bakiyesi 0 ancak TL artık bakiyesi mevcut",
                    kilitli=False,
                    detay=f"TL artık bakiye ({acc.tl_net:,.2f} TL) 646/656 ile sıfırlanacak",
                )
            )

    return report
