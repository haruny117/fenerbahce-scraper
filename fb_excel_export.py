"""
fb_team_match_stats.parquet -> analiz edilebilir Excel

Kurulum:
    pip install pandas openpyxl pyarrow

Cikti: fenerbahce_istatistik.xlsx
    Fenerbahce   -> mac basina 1 satir, FB / Rakip kolonlari yan yana
    Ham_Veri     -> scraper'in cektigi her sey (mac basina 2 satir)
    Sezon_Ozeti  -> sezon x kulvar ozet, EXCEL FORMULLERIYLE
    Sozluk       -> hangi kolon ne demek

Not: Sezon_Ozeti'ndeki hucreler formul. Excel'de acinca hesaplanir.
Pandas ile geri okursan None gorursun - bu normal, once Excel'de bir
kez acip kaydet.
"""

import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

GIRDI = "fb_team_match_stats.parquet"
CIKTI = "fenerbahce_istatistik.xlsx"
TAKIM = "Fenerbah"  # esleme icin, Turkce karakter sorunu olmasin diye kisa

# --- Sofascore key -> Turkce ad --------------------------------------------
# Scraper'in cektigi key'ler burada yoksa script sana soyleyecek, ekle.
METRIKLER = {
    "expectedGoals":          "xG",
    "ballPossession":         "Topa sahip olma",
    "totalShotsOnGoal":       "Toplam sut",
    "shotsOnGoal":            "Isabetli sut",
    "shotsOffGoal":           "Isabetsiz sut",
    "blockedScoringAttempt":  "Bloklanan sut",
    "shotsInsideBox":         "Ceza sahasi ici sut",
    "shotsOutsideBox":        "Ceza sahasi disi sut",
    "bigChanceCreated":       "Net firsat",
    "bigChanceMissed":        "Kacan net firsat",
    "touchesInOppBox":        "Rakip ceza sahasinda bulusma",
    "finalThirdEntries":      "Son bolgeye giris",
    "duelWonPercent":         "Ikili mucadele kazanma %",
    "groundDuelsPercentage":  "Yerde mucadele %",
    "aerialDuelsPercentage":  "Havada mucadele %",
    "passes":                 "Pas",
    "accuratePasses":         "Isabetli pas",
    "totalTackle":            "Mudahale",
    "interceptionWon":        "Top kapma",
    "totalClearance":         "Uzaklastirma",
    "cornerKicks":            "Korner",
    "fouls":                  "Faul",
    "offsides":               "Ofsayt",
    "yellowCards":            "Sari kart",
    "goalkeeperSaves":        "Kaleci kurtarisi",
}

# Ozet tabloda ortalamasi alinacaklar (METRIKLER icinden)
OZET_METRIKLER = [
    "expectedGoals", "ballPossession", "totalShotsOnGoal",
    "touchesInOppBox", "duelWonPercent",
]

ARIAL = "Arial"


def veriyi_hazirla():
    df = pd.read_parquet(GIRDI)
    df = df[[c for c in df.columns if not c.endswith("_raw")]].copy()

    mevcut = [k for k in METRIKLER if k in df.columns]
    eksik = [k for k in METRIKLER if k not in df.columns]
    tanimsiz = [
        c for c in df.columns
        if c not in METRIKLER
        and c not in {"event_id", "date", "competition", "season", "round",
                      "team", "opponent", "is_home",
                      "goals_for", "goals_against"}
    ]

    print(f"Bulunan metrik : {len(mevcut)}")
    if eksik:
        print(f"Veride yok     : {eksik}")
    if tanimsiz:
        print(f"Sozlukte yok   : {tanimsiz}\n  -> METRIKLER'e ekleyebilirsin")

    for k in mevcut:
        df[k] = pd.to_numeric(df[k], errors="coerce")

    fb = df[df["team"].str.contains(TAKIM, na=False)]
    rk = df[~df["team"].str.contains(TAKIM, na=False)]

    if fb.empty:
        raise SystemExit(f"'{TAKIM}' iceren takim bulunamadi. TAKIM'i kontrol et.")

    birlesik = fb.merge(
        rk[["event_id"] + mevcut],
        on="event_id", suffixes=("", "_rakip"),
    )

    kolonlar = ["date", "season", "competition", "round", "opponent",
                "is_home", "goals_for", "goals_against"]
    ad = {
        "date": "Tarih", "season": "Sezon", "competition": "Kulvar",
        "round": "Hafta", "opponent": "Rakip", "is_home": "Saha",
        "goals_for": "Atilan", "goals_against": "Yenilen",
    }
    for k in mevcut:
        kolonlar += [k, f"{k}_rakip"]
        ad[k] = f"{METRIKLER[k]} (FB)"
        ad[f"{k}_rakip"] = f"{METRIKLER[k]} (Rakip)"

    birlesik = birlesik[kolonlar].rename(columns=ad)
    birlesik["Saha"] = birlesik["Saha"].map({True: "Ev", False: "Deplasman"})
    birlesik = birlesik.sort_values("Tarih").reset_index(drop=True)

    # Sonuc kolonunu formul olarak sonradan ekleyecegiz
    birlesik.insert(8, "Sonuc", None)

    return birlesik, df, mevcut


def basliklari_bicimlendir(ws, dondur_kolon=1):
    kalin = Font(name=ARIAL, bold=True, color="FFFFFF", size=10)
    dolgu = PatternFill("solid", fgColor="1F3864")
    for h in ws[1]:
        h.font = kalin
        h.fill = dolgu
        h.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = ws.cell(row=2, column=dondur_kolon + 1)
    ws.auto_filter.ref = ws.dimensions

    for i, sutun in enumerate(ws.columns, start=1):
        harf = get_column_letter(i)
        genislik = max(
            (len(str(c.value)) for c in sutun[1:] if c.value is not None),
            default=8,
        )
        basdan = min(len(str(sutun[0].value or "")), 14)
        ws.column_dimensions[harf].width = min(max(genislik + 2, basdan, 9), 26)


def govdeyi_bicimlendir(ws, ilk_veri_satiri=2):
    normal = Font(name=ARIAL, size=10)
    for satir in ws.iter_rows(min_row=ilk_veri_satiri):
        for h in satir:
            h.font = normal


def main():
    fb, ham, mevcut = veriyi_hazirla()

    ozet_satirlari = (
        fb.groupby(["Sezon", "Kulvar"], dropna=False)
          .size().reset_index(name="Mac")
          .sort_values(["Sezon", "Kulvar"])
          .reset_index(drop=True)
    )

    with pd.ExcelWriter(CIKTI, engine="openpyxl") as w:
        fb.to_excel(w, sheet_name="Fenerbahce", index=False)
        ham.to_excel(w, sheet_name="Ham_Veri", index=False)

        sozluk = pd.DataFrame(
            [{"Sofascore key": k, "Turkce": v, "Veride var mi": "evet" if k in mevcut else "HAYIR"}
             for k, v in METRIKLER.items()]
        )
        sozluk.to_excel(w, sheet_name="Sozluk", index=False)

        wb = w.book
        ws = wb["Fenerbahce"]
        son = ws.max_row

        # --- Sonuc kolonu: formul, hardcode degil ---
        s_kol = {c.value: c.column for c in ws[1]}
        atilan = get_column_letter(s_kol["Atilan"])
        yenilen = get_column_letter(s_kol["Yenilen"])
        sonuc = get_column_letter(s_kol["Sonuc"])
        for r in range(2, son + 1):
            ws[f"{sonuc}{r}"] = (
                f'=IF({atilan}{r}>{yenilen}{r},"G",'
                f'IF({atilan}{r}={yenilen}{r},"B","M"))'
            )

        for h in ws[1]:
            baslik = str(h.value)
            harf = get_column_letter(h.column)
            if baslik.startswith("xG"):
                bicim = "0.00"
            elif "%" in baslik or baslik.startswith("Topa sahip"):
                bicim = "0.0"
            elif baslik == "Tarih":
                bicim = "yyyy-mm-dd"
            else:
                continue
            for r in range(2, son + 1):
                ws[f"{harf}{r}"].number_format = bicim

        basliklari_bicimlendir(ws, dondur_kolon=5)
        govdeyi_bicimlendir(ws)
        basliklari_bicimlendir(wb["Ham_Veri"])
        govdeyi_bicimlendir(wb["Ham_Veri"])
        basliklari_bicimlendir(wb["Sozluk"])
        govdeyi_bicimlendir(wb["Sozluk"])

        # --- Sezon_Ozeti: tamami formul, Fenerbahce sayfasina bagli ---
        oz = wb.create_sheet("Sezon_Ozeti")
        sezon_k = get_column_letter(s_kol["Sezon"])
        kulvar_k = get_column_letter(s_kol["Kulvar"])
        sonuc_k = sonuc
        rng = lambda k: f"Fenerbahce!${k}$2:${k}${son}"

        basliklar = ["Sezon", "Kulvar", "Mac", "G", "B", "M", "Puan/Mac",
                     "Gol", "Yenilen"]
        for k in OZET_METRIKLER:
            if k in mevcut:
                basliklar += [f"{METRIKLER[k]} (FB)", f"{METRIKLER[k]} (Rakip)"]
        oz.append(basliklar)

        for i, satir in ozet_satirlari.iterrows():
            r = i + 2
            oz[f"A{r}"] = satir["Sezon"]
            oz[f"B{r}"] = satir["Kulvar"]
            kosul = f'{rng(sezon_k)},$A{r},{rng(kulvar_k)},$B{r}'

            oz[f"C{r}"] = f"=COUNTIFS({kosul})"
            for sut, harf in zip("GBM", ["D", "E", "F"]):
                oz[f"{harf}{r}"] = f'=COUNTIFS({kosul},{rng(sonuc_k)},"{sut}")'
            oz[f"G{r}"] = f"=IFERROR((D{r}*3+E{r})/C{r},0)"
            oz[f"H{r}"] = f"=IFERROR(AVERAGEIFS({rng(atilan)},{kosul}),0)"
            oz[f"I{r}"] = f"=IFERROR(AVERAGEIFS({rng(yenilen)},{kosul}),0)"

            sutun_i = 10
            for k in OZET_METRIKLER:
                if k not in mevcut:
                    continue
                for etiket in [f"{METRIKLER[k]} (FB)", f"{METRIKLER[k]} (Rakip)"]:
                    veri_k = get_column_letter(s_kol[etiket])
                    harf = get_column_letter(sutun_i)
                    oz[f"{harf}{r}"] = f"=IFERROR(AVERAGEIFS({rng(veri_k)},{kosul}),0)"
                    oz[f"{harf}{r}"].number_format = (
                        "0.00" if etiket.startswith("xG") else "0.0"
                    )
                    sutun_i += 1
            for harf in ["G", "H", "I"]:
                oz[f"{harf}{r}"].number_format = "0.00"

        not_r = len(ozet_satirlari) + 3
        oz[f"A{not_r}"] = (
            "Tum degerler mac basina ortalamadir; hucreler Fenerbahce "
            "sayfasina bagli formuldur. Kaynak: Sofascore, scraper ciktisi."
        )
        oz[f"A{not_r}"].font = Font(name=ARIAL, size=9, italic=True,
                                    color="808080")

        basliklari_bicimlendir(oz, dondur_kolon=2)
        govdeyi_bicimlendir(oz)

        wb.move_sheet("Sezon_Ozeti", offset=-3)

    print(f"\nYazildi: {CIKTI}")
    print(f"  Fenerbahce  : {len(fb)} mac")
    print(f"  Ham_Veri    : {len(ham)} satir")
    print(f"  Sezon_Ozeti : {len(ozet_satirlari)} sezon x kulvar")


if __name__ == "__main__":
    main()
