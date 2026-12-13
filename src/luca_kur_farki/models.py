"""Veri modelleri, Decimal sabitleri ve ortak Türkçe metin yardımcıları."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal

ZERO = Decimal("0.00")
TWO_PLACES = Decimal("0.01")
CLOSED_TL_EPS = Decimal("0.005")
DIFF_EPS = Decimal("0.01")

LUCA_DOLLAR_WARNING = (
    "Luca'nın Excel'den Fiş Aktarımı motoru veritabanındaki dahili kur değerleme bayrağını "
    "Excel şablonundan okumadığı için döviz tanımlı hesaplarda $ (Döviz İşlemleri) tetikleyip "
    "İŞLEM DÖVİZ bakiyesini bozabilir. Excel aktarımından sonra ilk dövizli hesabın mizan "
    "İŞLEM DÖVİZ bakiyesi kontrol edilmeli; bozulma varsa fiş silinip Luca içindeki mevcut veya "
    "boş bir Kur Değerleme fişi 'Fiş Kopyala' ile çoğaltılarak 'KF Fiş Giriş Tablosu' "
    "sekmesinden girilmelidir ($ üretmez ve KF listesinde görünür)."
)


def tr_lower(text: str) -> str:
    """Türkçe İ/I harflerini birleştirici nokta olmadan küçük harfe çevirir."""
    return text.replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "")


def round2(value: Decimal) -> Decimal:
    """Parasal tutarları ROUND_HALF_UP ile 2 ondalığa yuvarlar."""
    return value.quantize(TWO_PLACES, rounding=ROUND_HALF_UP)


@dataclass(frozen=True, slots=True)
class MizanAccount:
    kod: str
    ad: str
    hesap_doviz: str
    tl_borc: Decimal
    tl_alacak: Decimal
    tl_borc_bakiye: Decimal
    tl_alacak_bakiye: Decimal
    dvz_borc: Decimal
    dvz_alacak: Decimal
    dvz_borc_bakiye: Decimal
    dvz_alacak_bakiye: Decimal
    islem_doviz: str

    @property
    def ana_grup(self) -> int:
        return int(self.kod[:3])

    @property
    def tl_net(self) -> Decimal:
        """Borç (+), Alacak (-)."""
        return self.tl_borc_bakiye - self.tl_alacak_bakiye

    @property
    def dvz_net(self) -> Decimal:
        """Borç (+), Alacak (-)."""
        return self.dvz_borc_bakiye - self.dvz_alacak_bakiye


@dataclass(frozen=True, slots=True)
class MizanData:
    company: str
    period: str
    date_range: str
    end_date: dt.date | None
    accounts: dict[str, MizanAccount]
    leaf_accounts: list[MizanAccount]
    grand_total_diff: Decimal


@dataclass(frozen=True, slots=True)
class MuavinTxn:
    hesap_kod: str
    tarih: dt.date
    tip: str
    fis_no: str
    aciklama: str
    tl_borc: Decimal
    tl_alacak: Decimal
    dvz_borc: Decimal
    dvz_alacak: Decimal
    islem_doviz: str

    @property
    def tl_amt(self) -> Decimal:
        return self.tl_borc + self.tl_alacak

    @property
    def dvz_amt(self) -> Decimal:
        return self.dvz_borc + self.dvz_alacak


@dataclass(frozen=True, slots=True)
class MuavinData:
    txns_by_account: dict[str, list[MuavinTxn]]


@dataclass(frozen=True, slots=True)
class QCFinding:
    kural: str
    seviye: str  # "BLOKLA" | "UYARI"
    hesap_kod: str
    hesap_ad: str
    hesap_doviz: str
    tarih: dt.date | None
    fis_no: str
    aciklama: str
    kilitli: bool
    detay: str


@dataclass(slots=True)
class QCReport:
    findings: list[QCFinding] = field(default_factory=list)
    excluded_kdv_count: int = 0
    excluded_closed_tl_count: int = 0
    excluded_k5a_accounts: set[str] = field(default_factory=set)

    @property
    def has_blocking(self) -> bool:
        return any(f.seviye == "BLOKLA" for f in self.findings)

    @property
    def has_unlocked_blocking(self) -> bool:
        return any(f.seviye == "BLOKLA" and not f.kilitli for f in self.findings)

    @property
    def has_locked_blocking(self) -> bool:
        return any(f.seviye == "BLOKLA" and f.kilitli for f in self.findings)


@dataclass(frozen=True, slots=True)
class RateInfo:
    currency: str
    forex_buying: Decimal | None
    banknote_buying: Decimal | None
    source: str
    rate_date: dt.date | None


@dataclass(frozen=True, slots=True)
class ValuationLine:
    hesap_kod: str
    hesap_ad: str
    ana_grup: int
    hesap_doviz: str
    tl_net: Decimal
    dvz_net: Decimal
    kur: Decimal
    kur_turu: str
    degerlenmis_tl: Decimal
    kur_farki: Decimal
    karsi_hesap: str
    detay_aciklama: str


@dataclass(frozen=True, slots=True)
class ValuationResult:
    lines: list[ValuationLine]
    valuation_date: dt.date
    kar_hesap: str
    zarar_hesap: str
    evrak_no: str
    fis_no: str
    fis_aciklama: str
    total_kar: Decimal
    total_zarar: Decimal
    net_etki: Decimal
