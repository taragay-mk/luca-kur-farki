"""Luca dövizli mizan ve muavin Excel (.xlsx) ayrıştırıcısı (pandas olmadan)."""

from __future__ import annotations

import datetime as dt
import re
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

from luca_kur_farki.models import (
    ZERO,
    MizanAccount,
    MizanData,
    MuavinData,
    MuavinTxn,
    round2,
    tr_lower,
)

CODE_RE = re.compile(r"^\d{3}(?:[.\-/][A-Za-z0-9çğıöşüÇĞİÖŞÜ_]+)*$")
DATE_RANGE_RE = re.compile(r"(\d{2}[./]\d{2}[./]\d{4})\s*-\s*(\d{2}[./]\d{2}[./]\d{4})")
DATE_STR_FORMATS = ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d")


def parse_decimal(value: Any) -> Decimal:
    """Hücre değerini ROUND_HALF_UP ile 2 ondalıklı Decimal'e çevirir."""
    if value is None:
        return ZERO
    if isinstance(value, Decimal):
        return round2(value)
    if isinstance(value, (int, float)):
        return round2(Decimal(str(value)))
    text = str(value).strip().replace("TL", "").replace("₺", "").strip()
    if not text or text == "-":
        return ZERO
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return round2(Decimal(text))
    except Exception as exc:
        raise ValueError(f"Sayısal değer ayrıştırılamadı: {value!r}") from exc


def parse_date(value: Any) -> dt.date | None:
    """Excel tarih nesnesi veya DD/MM/YYYY, DD.MM.YYYY, YYYY-MM-DD metnini ayrıştırır."""
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in DATE_STR_FORMATS:
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _cell_str(row: tuple[Any, ...], idx: int) -> str:
    if idx >= len(row) or row[idx] is None:
        return ""
    return str(row[idx]).strip()


def _cell_dec(row: tuple[Any, ...], idx: int) -> Decimal:
    if idx >= len(row):
        return ZERO
    return parse_decimal(row[idx])


def _normalize_ccy(raw: str) -> str:
    val = raw.strip().upper()
    if val == "TRY":
        return "TL"
    return val


def _extract_end_date(date_range: str) -> dt.date | None:
    m = DATE_RANGE_RE.search(date_range)
    if not m:
        return None
    return parse_date(m.group(2))


def _mark_leaf_accounts(accounts: list[MizanAccount]) -> list[MizanAccount]:
    codes = [a.kod for a in accounts]
    leaves: list[MizanAccount] = []
    for acc in accounts:
        prefixes = (f"{acc.kod}.", f"{acc.kod}-", f"{acc.kod}/", f"{acc.kod} ")
        has_child = any(c != acc.kod and c.startswith(prefixes) for c in codes)
        if not has_child:
            leaves.append(acc)
    return leaves


def parse_mizan(path: Path) -> MizanData:
    """Luca dövizli mizan Excel dosyasını okur ve genel toplam mutabakatını hesaplar."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb["MİZAN"] if "MİZAN" in wb.sheetnames else wb.active
        if ws is None:
            raise ValueError(f"Mizan çalışma sayfası bulunamadı: {path}")
        all_rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    company = _cell_str(all_rows[1], 0) if len(all_rows) > 1 else ""
    period = _cell_str(all_rows[2], 1) if len(all_rows) > 2 else ""
    date_range = _cell_str(all_rows[3], 1) if len(all_rows) > 3 else ""
    end_date = _extract_end_date(date_range)

    header_idx: int | None = None
    for idx, row in enumerate(all_rows):
        if tr_lower(_cell_str(row, 0)) == "hesap kodu":
            header_idx = idx
            break
    if header_idx is None:
        raise ValueError(f"Mizan başlık satırı ('HESAP KODU') bulunamadı: {path}")

    parsed: list[MizanAccount] = []
    gt_vals: tuple[Decimal, Decimal, Decimal, Decimal] | None = None

    for row in all_rows[header_idx + 1 :]:
        kod_raw = _cell_str(row, 0)
        if not kod_raw:
            continue
        kod_norm = tr_lower(kod_raw)
        if kod_norm.startswith("genel toplam"):
            gt_vals = (
                _cell_dec(row, 3),
                _cell_dec(row, 4),
                _cell_dec(row, 5),
                _cell_dec(row, 6),
            )
            break

        kod = kod_raw.split()[0].strip()
        if not CODE_RE.match(kod):
            continue

        hesap_doviz = _normalize_ccy(_cell_str(row, 2))
        if not hesap_doviz:
            # C(2) boşsa üst grup satırıdır, atlanır
            continue

        parsed.append(
            MizanAccount(
                kod=kod,
                ad=_cell_str(row, 1),
                hesap_doviz=hesap_doviz,
                tl_borc=_cell_dec(row, 3),
                tl_alacak=_cell_dec(row, 4),
                tl_borc_bakiye=_cell_dec(row, 5),
                tl_alacak_bakiye=_cell_dec(row, 6),
                dvz_borc=_cell_dec(row, 8),
                dvz_alacak=_cell_dec(row, 9),
                dvz_borc_bakiye=_cell_dec(row, 10),
                dvz_alacak_bakiye=_cell_dec(row, 11),
                islem_doviz=_normalize_ccy(_cell_str(row, 12)),
            )
        )

    leaves = _mark_leaf_accounts(parsed)
    accounts = {a.kod: a for a in parsed}

    grand_total_diff = ZERO
    if gt_vals is not None:
        leaf_tl_b = sum((a.tl_borc for a in leaves), ZERO)
        leaf_tl_a = sum((a.tl_alacak for a in leaves), ZERO)
        leaf_tl_bb = sum((a.tl_borc_bakiye for a in leaves), ZERO)
        leaf_tl_ab = sum((a.tl_alacak_bakiye for a in leaves), ZERO)
        grand_total_diff = max(
            abs(leaf_tl_b - gt_vals[0]),
            abs(leaf_tl_a - gt_vals[1]),
            abs(leaf_tl_bb - gt_vals[2]),
            abs(leaf_tl_ab - gt_vals[3]),
        )

    return MizanData(
        company=company,
        period=period,
        date_range=date_range,
        end_date=end_date,
        accounts=accounts,
        leaf_accounts=leaves,
        grand_total_diff=grand_total_diff,
    )


def parse_muavin(path: Path) -> MuavinData:
    """Luca dövizli muavin Excel dosyasını okur ve hesap kodu bazında gruplar."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        if ws is None:
            raise ValueError(f"Muavin çalışma sayfası bulunamadı: {path}")
        all_rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    txns_by_account: dict[str, list[MuavinTxn]] = {}
    current_code: str | None = None

    for row in all_rows:
        col0_raw = _cell_str(row, 0)
        col4_raw = _cell_str(row, 4).upper()
        if col4_raw == "TL" and col0_raw:
            candidate = col0_raw.split()[0].strip()
            if CODE_RE.match(candidate):
                current_code = candidate
                txns_by_account.setdefault(current_code, [])
                continue

        if current_code is None:
            continue

        txn_date = parse_date(row[0] if row else None)
        if txn_date is None:
            continue

        txns_by_account[current_code].append(
            MuavinTxn(
                hesap_kod=current_code,
                tarih=txn_date,
                tip=_cell_str(row, 1),
                fis_no=_cell_str(row, 2),
                aciklama=_cell_str(row, 3),
                tl_borc=_cell_dec(row, 4),
                tl_alacak=_cell_dec(row, 5),
                dvz_borc=_cell_dec(row, 9),
                dvz_alacak=_cell_dec(row, 10),
                islem_doviz=_normalize_ccy(_cell_str(row, 13)),
            )
        )

    return MuavinData(txns_by_account=txns_by_account)
