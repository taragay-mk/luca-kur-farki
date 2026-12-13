"""TCMB XML kur istemcisi ve manuel kur ayrıştırıcısı (stdlib urllib + xml.etree)."""

from __future__ import annotations

import datetime as dt
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from collections.abc import Callable
from decimal import Decimal

from luca_kur_farki.models import RateInfo


def build_tcmb_url(target_date: dt.date) -> str:
    return f"https://www.tcmb.gov.tr/kurlar/{target_date:%Y%m}/{target_date:%d%m%Y}.xml"


def parse_tcmb_xml(xml_bytes: bytes, rate_date: dt.date | None = None) -> dict[str, RateInfo]:
    """TCMB kurlar XML gövdesini <Unit> değerine bölerek RateInfo sözlüğüne çevirir."""
    root = ET.fromstring(xml_bytes)
    rates: dict[str, RateInfo] = {}
    for curr in root.findall("Currency"):
        code = (curr.attrib.get("CurrencyCode") or "").strip().upper()
        if not code:
            continue
        unit_text = (curr.findtext("Unit") or "1").strip()
        unit = Decimal(unit_text) if unit_text else Decimal("1")
        if unit <= 0:
            unit = Decimal("1")

        fb_raw = (curr.findtext("ForexBuying") or "").strip().replace(",", ".")
        bb_raw = (curr.findtext("BanknoteBuying") or "").strip().replace(",", ".")

        forex_buying = (Decimal(fb_raw) / unit) if fb_raw else None
        banknote_buying = (Decimal(bb_raw) / unit) if bb_raw else None
        rates[code] = RateInfo(
            currency=code,
            forex_buying=forex_buying,
            banknote_buying=banknote_buying,
            source="TCMB XML",
            rate_date=rate_date,
        )
    return rates


def _default_urlopen(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "luca-kur-farki/1.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:  # noqa: S310
        return resp.read()


def fetch_tcmb_rates(
    target_date: dt.date,
    *,
    max_rewind_days: int = 10,
    fetcher: Callable[[str], bytes] = _default_urlopen,
) -> tuple[dict[str, RateInfo], dt.date]:
    """Hedef tarihten başlayarak HTTP 404 durumunda en fazla 10 gün geriye sarar."""
    last_err: Exception | None = None
    for delta in range(max_rewind_days + 1):
        candidate = target_date - dt.timedelta(days=delta)
        url = build_tcmb_url(candidate)
        try:
            xml_bytes = fetcher(url)
            return parse_tcmb_xml(xml_bytes, rate_date=candidate), candidate
        except urllib.error.HTTPError as exc:
            if exc.code == 404:
                last_err = exc
                continue
            raise
    raise RuntimeError(
        f"TCMB kuru alınamadı ({target_date:%d/%m/%Y} ve önceki {max_rewind_days} gün 404): "
        f"{last_err}"
    )


def parse_manual_rate_arg(spec: str) -> tuple[str, Decimal]:
    """'USD=50,6044' veya 'USD=50.6044' biçimindeki kur parametresini ayrıştırır."""
    if "=" not in spec:
        raise ValueError(f"Geçersiz kur formatı (KOD=DEĞER bekleniyor): {spec!r}")
    code_raw, val_raw = spec.split("=", 1)
    code = code_raw.strip().upper()
    if not code:
        raise ValueError(f"Kur kodu boş olamaz: {spec!r}")
    val_text = val_raw.strip().replace(",", ".")
    try:
        rate = Decimal(val_text)
    except Exception as exc:
        raise ValueError(f"Geçersiz kur sayısı: {spec!r}") from exc
    if rate <= 0:
        raise ValueError(f"Kur değeri pozitif olmalıdır: {spec!r}")
    return code, rate


def merge_rates(
    *,
    target_date: dt.date,
    manual_forex: dict[str, Decimal] | None = None,
    manual_banknote: dict[str, Decimal] | None = None,
    offline: bool = False,
    fetcher: Callable[[str], bytes] = _default_urlopen,
) -> dict[str, RateInfo]:
    """TCMB kurlarını (çevrimdışı değilse) çeker ve manuel kur geçersiz kılmalarını uygular."""
    rates: dict[str, RateInfo] = {}
    if not offline:
        rates, _ = fetch_tcmb_rates(target_date, fetcher=fetcher)

    for code, val in (manual_forex or {}).items():
        prev = rates.get(code)
        rates[code] = RateInfo(
            currency=code,
            forex_buying=val,
            banknote_buying=prev.banknote_buying if prev else val,
            source="Manuel" if offline or prev is None else "TCMB + Manuel",
            rate_date=target_date,
        )

    for code, val in (manual_banknote or {}).items():
        prev = rates.get(code)
        rates[code] = RateInfo(
            currency=code,
            forex_buying=prev.forex_buying if prev else val,
            banknote_buying=val,
            source="Manuel" if offline or prev is None else "TCMB + Manuel",
            rate_date=target_date,
        )

    return rates
