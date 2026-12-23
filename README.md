# Fenerbahçe Sofascore Scraper

🇹🇷 [Türkçe](#-türkçe) · 🇬🇧 [English](#-english)

---

## 🇹🇷 Türkçe

Fenerbahçe'nin 2023-24 sezonundan bu yana oynadığı tüm resmi ve hazırlık maçlarının takım istatistiklerini **Sofascore**'dan çeken ve analize hazır bir veri setine dönüştüren veri toplama aracı.

Projenin amacı analiz değil, ileride kullanılmak üzere sağlam veri çekmektir: ham veriyi güvenilir şekilde çekmek, saklamak ve hem Python'da hem Excel'de kullanılabilir hale getirmek.

### Veri Seti

| | |
|---|---|
| **Kapsam** | Temmuz 2023 – Ağustos 2026, **186 maç** |
| **Kulvarlar** | Süper Lig, Türkiye Kupası, Süper Kupa, Şampiyonlar Ligi, Avrupa Ligi, Konferans Ligi, hazırlık maçları |
| **Metrikler** | Maç başına ~50 istatistik: xG, topa sahip olma, şut, net fırsat, pas, ikili mücadele, korner, kart vb. |
| **Format** | Her maç için Fenerbahçe ve rakip olmak üzere 2 satır |

### Nasıl Çalışır

```
Sofascore API  →  fb_sofascore_scraper.py  →  fb_team_match_stats.parquet  →  fb_excel_export.py  →  fenerbahce_istatistik.xlsx
                         ↓
                    cache/ (ham JSON)
```

1. **`fb_sofascore_scraper.py`:** Takımı arama ile bulur, maç listesini sayfa sayfa geriye doğru çeker, her maçın istatistiklerini toplar ve tek bir parquet dosyasına yazar.
2. **`fb_excel_export.py`:** Parquet dosyasını 4 sayfalı bir Excel'e dönüştürür:
   - **Fenerbahce:** maç başına 1 satır, Fenerbahçe ve rakip değerleri yan yana
   - **Sezon_Ozeti:** sezon × kulvar bazında galibiyet/beraberlik/mağlubiyet, puan ortalaması, xG vb.
   - **Ham_Veri:** scraper'ın çektiği tüm veri
   - **Sozluk:** hangi sütunun ne anlama geldiği

### Tasarım Kararları

- **Cache:** Her ham yanıt `cache/` klasörüne JSON olarak kaydedilir. Sofascore'un veri yapısı değişirse veriyi yeniden çekmeye gerek kalmaz, sadece parse fonksiyonu güncellenir.
- **Rate limit:** İstekler arasında 1,2 saniye beklenir (429 hatasını önlemek için).
- **ID'ler koda gömülü değil:** Takım ID'si arama endpoint'inden dinamik olarak bulunur.
- **Excel'de formüller:** Maç sonucu (G/B/M) ve sezon özeti hazır değer olarak değil, **Excel formülü** olarak yazılır. Veri güncellendiğinde özet kendiliğinden yeniden hesaplanır.

### Nasıl Çalıştırılır

```bash
pip install -r requirements.txt
python fb_sofascore_scraper.py   # veriyi çeker → fb_team_match_stats.parquet
python fb_excel_export.py        # Excel'e dönüştürür → fenerbahce_istatistik.xlsx
```

> **Not:** Sofascore'un resmi bir public API'si yoktur, endpoint yapısı zamanla değişebilir. Veriler Sofascore'a aittir ve bu projede yalnızca eğitim ve kişisel analiz amacıyla kullanılmıştır.

---

## 🇬🇧 English

A data collection tool that scrapes team-level match statistics from **Sofascore** for every Fenerbahçe match (competitive and friendly) since the 2023-24 season, and turns them into an analysis-ready dataset.

The goal of this project is just data collection for further project, not analysis: reliably fetching raw data, storing it, and making it usable in both Python and Excel.

### Dataset

| | |
|---|---|
| **Coverage** | July 2023 – August 2026, **186 matches** |
| **Competitions** | Süper Lig, Turkish Cup, Super Cup, Champions League, Europa League, Conference League, friendlies |
| **Metrics** | ~50 stats per match: xG, possession, shots, big chances, passes, duels, corners, cards, etc. |
| **Format** | 2 rows per match (Fenerbahçe + opponent) |

### How It Works

1. **`fb_sofascore_scraper.py`:** finds the team via search, pages backward through the match history, collects per-match statistics and writes a single parquet file.
2. **`fb_excel_export.py`:** converts the parquet file into a 4-sheet Excel workbook: one row per match with Fenerbahçe vs. opponent side by side, a season × competition summary (W/D/L, points per game, xG, etc.), raw data, and a data dictionary.

### Design Decisions

- **Caching:** every raw response is saved as JSON in `cache/`. If Sofascore's schema changes, only the parser needs fixing, with no re-scraping.
- **Rate limiting:** 1.2 s delay between requests to avoid HTTP 429 errors.
- **No hardcoded IDs:** the team ID is resolved dynamically via the search endpoint.
- **Formulas, not values:** match results (W/D/L) and the season summary are written as **live Excel formulas**, so the summary recalculates automatically when the data changes.

### How to Run

```bash
pip install -r requirements.txt
python fb_sofascore_scraper.py   # scrape → fb_team_match_stats.parquet
python fb_excel_export.py        # export → fenerbahce_istatistik.xlsx
```

> **Note:** Sofascore has no official public API and its endpoints may change over time. All data belongs to Sofascore and is used here for educational and personal analysis purposes only.

---

**Harun Yılmaz**, İşletme / Business Administration, İstanbul Üniversitesi