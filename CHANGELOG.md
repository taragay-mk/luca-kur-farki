# Changelog

## [1.0.0] - 2026-12-13

- İlk sürüm: Luca dövizli mizan ve muavin `.xlsx` ayrıştırıcısı (`openpyxl`).
- K1–K5 kalite kontrol kapısı (`--kilit-tarihi`, `--kilitli-gec`, `--zorla`, `--sadece-kontrol`, `191/391` ve kapalı `TL` hesap elemesi).
- TCMB XML kur çekimi (10 güne kadar tatil/hafta sonu geri sarma, `<Unit>` ölçekleme) + çevrimdışı `--kur` / `--efektif-kur` desteği.
- VUK md. 280 uyumlu değerleme (`100` Efektif Alış, `101–499` Döviz Alış, işaretli aktif/pasif formülü).
- 15 sütunlu tek sekmeli `luca_fis_aktarim_YYYYMMDD.xlsx` üretimi ve `validate_luca_voucher_xlsx()` doğrulaması.
- 4 sekmeli `kur_farki_rapor_YYYYMMDD.xlsx` denetim & hızlı fiş giriş raporu ve Luca `$` (Döviz İşlemleri) uyarısı.
