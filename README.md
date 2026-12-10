# luca-yansitma

7'li gider hesap muavinlerinden (`740`, `750`, `760`, `770`, `780`) ay bazında **kuruşu kuruşuna denk** (`Decimal` hassasiyetli) ikili yansıtma mahsup fişleri üretip **Luca MMP 15 sütunlu Fiş Aktarım Excel (`.xlsx`)** dosyasına dönüştüren çevrimdışı CLI aracı.

Her ay için 2 ayrı mahsup fişi üretir:
1. **Fiş A (Gider → Yansıtma):** `741 / 751 / 761 / 771 / 781` Borç ↔ `740 / 750 / 760 / 770 / 780` yaprak alt hesaplar Alacak (ters/alacak bakiyeli alt hesaplar otomatik ters yönlü kapatılır).
2. **Fiş B (Yansıtma → Gelir Tablosu):** `622 / 630 / 631 / 632 / 660` Borç ↔ `741 / 751 / 761 / 771 / 781` Alacak.

---

## Kurulum

### Linux (CachyOS / Arch)
```bash
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/luca-yansitma.git
```

### Windows 11 (PowerShell)
```powershell
winget install --id=Git.Git -e
winget install --id=astral-sh.uv -e
uv tool install git+https://github.com/taragay-mk/luca-yansitma.git
```

---

## Kullanım

```bash
# Standart Luca muavin Excel/CSV dosyasından her ayın son gününe yansıtma fişi üret
luca-yansitma muavin_7li.xlsx

# Gecikmiş ayları tek bir dönem sonu tarihine (örn. 30.06.2026) toplu kes
luca-yansitma muavin_7li.xlsx --fis-tarihi 30.06.2026 --output Yansitma_2026Q2.xlsx

# Firmaya özel yansıtma/gelir tablosu hesap kodlarıyla çalıştır
luca-yansitma muavin_7li.xlsx --eslestirme ./hesap_eslestirme.json
```

### Girdi Doğrulama (Standart Luca + Esnek Algılama)
* Araç önce dosyanın **standart Luca muavin** formatında olup olmadığını kontrol eder (`Hesap Kodu`, `Tarih`, `Borç`, `Alacak` başlıkları ve blok/satır yapısı).
* Standart Luca değilse (ör. `edefter-muavin` veya özel ERP çıktısı) sütun adlarını normalize ederek otomatik eşleştirir ve terminalde hangi formatın algılandığını bildirir.

### Opsiyonel Hesap Eşleştirme (`hesap_eslestirme.json`)
Varsayılan THP 7/A eşleştirmeleri:
* `740` → `741.01.0001` → `622.01.0001`
* `750` → `751.01.0001` → `630.01.0001`
* `760` → `761.01.0001` → `631.01.0001`
* `770` → `771.01.0001` → `632.01.0001`
* `780` → `781.01.0001` → `660.01.0001`

Farklı alt hesaplar kullanıyorsanız `--eslestirme` ile JSON verebilirsiniz:
```json
{
  "740": { "yansitma": "741.01.0001", "gelir_tablosu": "622.01.0001" },
  "770": { "yansitma": "771.01.0001", "gelir_tablosu": "632.01.0001" },
  "780": { "yansitma": "781.01.0001", "gelir_tablosu": "660.01.0001" }
}
```

---

## Çıktı Yapısı (Luca MMP 15 Sütun)

Oluşturulan `.xlsx` dosyası 2 sekmeden oluşur (tüm sütunlar `auto-fit` genişlikli, sayı formatı `#,##0.00`):
1. **`Fiş Aktarım`:** Luca MMP *"Fiş İşlemleri > Fiş Aktar (Excel)"* 15 sütun şablonu (`Evrak No = 1`, `Evrak Tarihi = Fiş Tarihi`, `Belge Türü = MF`, `Para Birimi = TL`, `Kur = 1`).
2. **`Özet ve Sağlama`:** Her fişin Borç, Alacak ve Fark (`0,00 TL`) kontrol tablosu.

---

## Geliştirme & Yerel Kontroller

```bash
uv sync --dev
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```

## Lisans

MIT
