# luca-kur-farki

Luca MMP dövizli mizan ve muavin `.xlsx` dosyalarından **K1–K5 kalite kontrol kapısı**, **TCMB XML kur çekimi** (tatil/hafta sonu otomatik geri sarma ve `<Unit>` ölçekleme) ve **VUK md. 280** değerleme hesaplamasıyla 14 sütunlu Luca fiş aktarım şablonu ve 4 sekmeli denetim raporu üreten çevrimdışı Python CLI aracı.

---

> [!WARNING]
> **ÖNEMLİ LUCA (`$`) / İŞLEM DÖVİZ UYARISI**
>
> Luca'nın **Excel'den Fiş Aktarımı** motoru veritabanındaki dahili kur değerleme bayrağını Excel şablonundan okumadığı için döviz tanımlı hesaplarda `$` (Döviz İşlemleri) tetikleyip **İŞLEM DÖVİZ** bakiyesini bozabilir.
>
> Excel aktarımından sonra ilk dövizli hesabın mizan **İŞLEM DÖVİZ** bakiyesi kontrol edilmelidir. Bozulma varsa aktarılan fiş silinip Luca içindeki mevcut veya boş bir Kur Değerleme fişi **Fiş Kopyala** ile çoğaltılarak raporun `KF Fiş Giriş Tablosu` sekmesinden girilmelidir (`$` üretmez ve KF listesinde görünür).

---

## Kurulum

### Linux / macOS (Bash / Zsh / Fish)
```bash
git clone https://github.com/taragay-mk/luca-kur-farki.git
cd luca-kur-farki
uv sync --dev
# veya sistem genelinde kurulum:
uv tool install .
```

### Windows 11 (PowerShell)
```powershell
git clone https://github.com/taragay-mk/luca-kur-farki.git
cd luca-kur-farki
uv sync --dev
# veya sistem genelinde kurulum:
uv tool install .
```

---

## Kullanım Örnekleri

```bash
# Standart çalıştırma (değerleme tarihini mizandan alır, TCMB XML çeker)
luca-kur-farki mizan.xlsx muavin.xlsx

# Kilitli e-Defter tarihi belirterek (kilitli dönem hatalarını ayrı raporlar)
luca-kur-farki mizan.xlsx muavin.xlsx --kilit-tarihi 2026-10-31 --kilitli-gec

# Çevrimdışı manuel kur ile (örn. JPY, USD, EUR)
luca-kur-farki mizan.xlsx muavin.xlsx --tarih 2026-11-30 --cevrimdisi --kur USD=42,5000 --efektif-kur USD=42,4000

# Yalnızca K1-K5 kalite kontrolü çalıştır (kur çekmeden)
luca-kur-farki mizan.xlsx muavin.xlsx --sadece-kontrol
```

---

## K1–K5 Kalite Kontrol Kapısı (`100–499`)

`191` / `391` KDV hesapları ve `|TL Net| < 0,005` olan kapalı TL hesaplar K3'ten otomatik elenir.

| Kural | Seviye | Koşul |
|---|---|---|
| **K1** | `BLOKLA` | Döviz kartlı hesapta işlem dövizi dolu ancak kart dövizinden farklı (ör. `TL`) |
| **K2** | `BLOKLA` | Döviz kartlı hesapta işlem dövizi boş ve satır geçerli kur değerleme satırı değil |
| **K3** | `BLOKLA` | Açık ve KDV dışı `TL` kartlı hesapta yabancı para (`islem_doviz` `TL`/boş dışı) satırı |
| **K4a** | `BLOKLA` | Döviz kartlı hesapta aynı dövizli satırda `dvz_amt == 0` iken `tl_amt > 0` |
| **K4b** | `BLOKLA` | Döviz kartlı hesapta Mizan–Muavin TL veya Döviz bakiye farkı `> 0,01` |
| **K4c** | `UYARI` | En az 3 dövizli satırlı hesapta zımni kur (`TL / Dvz`) medyanın `<%50` veya `>2x` dışında |
| **K5a** | `UYARI` | Değerleme tarihinde zaten geçerli kur değerleme satırı mevcut (varsayılan hariç tutulur) |
| **K5b** | `UYARI` | `dvz_net == 0` ama `tl_net != 0` olan döviz kartlı hesap (fişte `646`/`656` ile sıfırlanır) |

Bloklayıcı hata varsa çıkış kodu `2` ile durur ve yalnızca `kalite_kontrol_rapor_YYYYMMDD.xlsx` üretir (`--kilitli-gec` kilitli dönemleri, `--zorla` tüm bloklayıcıları atlar).

---

## Çıktılar

1. **`luca_fis_aktarim_YYYYMMDD.xlsx`:** Tek sekmeli (`Fiş Aktarım Şablon`), 14 sütunlu (`A:N`), `MF` belgeli, `Fiş Tarihi == Evrak Tarihi` (`dd/mm/yyyy`), tek `Evrak No`, boş `Para Birimi / Kur / Döviz Tutar` ve kaydedildikten hemen sonra `validate_luca_voucher_xlsx()` ile doğrulanan Luca aktarım dosyası.
2. **`kur_farki_rapor_YYYYMMDD.xlsx`:** 4 sekmeli (`Özet`, `Değerleme Detay`, `KF Fiş Giriş Tablosu`, `Kalite Kontrol`) formüllü denetim ve hızlı giriş raporu.

---

## Geliştirme

```bash
uv sync --dev
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```
