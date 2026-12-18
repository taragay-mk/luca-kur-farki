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

        def add_finding(
            kural: str,
            seviye: str,
            detay: str,
            *,
            account=acc,
            txn: MuavinTxn | None = None,
            tarih: dt.date | None = None,
            fis_no: str = "",
            aciklama: str = "",
            kilitli: bool | None = None,
        ) -> None:
            t_date = txn.tarih if txn is not None else tarih
            report.findings.append(
                QCFinding(
                    kural=kural,
                    seviye=seviye,
                    hesap_kod=account.kod,
                    hesap_ad=account.ad,
                    hesap_doviz=account.hesap_doviz,
                    tarih=t_date,
                    fis_no=txn.fis_no if txn is not None else fis_no,
                    aciklama=txn.aciklama if txn is not None else aciklama,
                    kilitli=_is_locked(t_date, kilit_tarihi) if kilitli is None else kilitli,
                    detay=detay,
                )
            )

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
                    add_finding(
                        "K3",
                        "BLOKLA",
                        f"TL kartlı açık hesapta yabancı para işlemi ({t.islem_doviz})",
                        txn=t,
                    )
            continue

        # Döviz kartlı hesaplar -> K1, K2, K4a, K4b, K4c, K5a, K5b
        implied_rates: list[tuple[MuavinTxn, Decimal]] = []
        has_same_date_kf = False

        for t in txns:
            locked = _is_locked(t.tarih, kilit_tarihi)
            if t.islem_doviz and t.islem_doviz != acc.hesap_doviz:
                add_finding(
                    "K1",
                    "BLOKLA",
                    f"İşlem dövizi ({t.islem_doviz}) kart dövizinden ({acc.hesap_doviz}) farklı",
                    txn=t,
                    kilitli=locked,
                )
            elif not t.islem_doviz and not is_valid_kf_row(t):
                add_finding(
                    "K2",
                    "BLOKLA",
                    "İşlem dövizi boş ve geçerli kur değerleme satırı değil",
                    txn=t,
                    kilitli=locked,
                )

            if t.islem_doviz == acc.hesap_doviz:
                if t.dvz_amt == ZERO and t.tl_amt > ZERO:
                    add_finding(
                        "K4a",
                        "BLOKLA",
                        f"TL tutar ({t.tl_amt:,.2f}) var ancak döviz tutarı 0",
                        txn=t,
                        kilitli=locked,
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
            add_finding(
                "K4b",
                "BLOKLA",
                (
                    f"TL fark={tl_diff:,.2f} (Mizan={acc.tl_net:,.2f}, "
                    f"Muavin={muavin_tl_net:,.2f}) | "
                    f"Dvz fark={dvz_diff:,.2f} (Mizan={acc.dvz_net:,.2f}, "
                    f"Muavin={muavin_dvz_net:,.2f})"
                ),
                aciklama="Mizan–Muavin Mutabakatı",
                kilitli=False,
            )

        # K4c: En az 3 dövizli satırda medyanın %50 altı veya 2x üstü kur uyarısı
        if len(implied_rates) >= 3:
            med_rate = Decimal(str(median([r for _, r in implied_rates])))
            low_lim = med_rate * Decimal("0.5")
            high_lim = med_rate * Decimal("2")
            for t, rate in implied_rates:
                if rate < low_lim or rate > high_lim:
                    add_finding(
                        "K4c",
                        "UYARI",
                        (
                            f"Zımni kur ({rate:.4f}) hesap medyanının ({med_rate:.4f}) "
                            "dışında (<%50 veya >2x)"
                        ),
                        txn=t,
                    )

        # K5a: Aynı değerleme tarihinde zaten geçerli KF satırı mevcut
        if has_same_date_kf and valuation_date is not None:
            report.excluded_k5a_accounts.add(acc.kod)
            add_finding(
                "K5a",
                "UYARI",
                "Mükerrer değerlemeyi önlemek için hariç tutuldu (--mukerrer-dahil)",
                tarih=valuation_date,
                aciklama=f"{valuation_date:%d/%m/%Y} tarihli KF satırı mevcut",
                kilitli=False,
            )

        # K5b: Döviz bakiyesi 0 ama TL bakiyesi açık
        if acc.dvz_net == ZERO and acc.tl_net != ZERO:
            add_finding(
                "K5b",
                "UYARI",
                f"TL artık bakiye ({acc.tl_net:,.2f} TL) 646/656 ile sıfırlanacak",
                tarih=valuation_date,
                aciklama="Döviz bakiyesi 0 ancak TL artık bakiyesi mevcut",
                kilitli=False,
            )

    return report
