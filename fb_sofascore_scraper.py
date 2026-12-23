"""
Fenerbahce takim bazli mac istatistikleri - Sofascore
2023-24 sezonundan bugune, tum kulvarlar (Super Lig, kupa, Avrupa).

Kurulum:
    pip install curl_cffi pandas pyarrow

Not: Sofascore'un resmi bir public API'si yok. Endpoint semasi zaman zaman
degisiyor - bu yuzden ham JSON'lar cache/ altina yaziliyor. Sema degisirse
yeniden cekmek zorunda kalmazsin, sadece parse fonksiyonunu duzeltirsin.
"""

import json
import time
import pathlib
from datetime import datetime, timezone

import pandas as pd
from curl_cffi import requests  # TLS parmak izi taklidi -> Cloudflare gecisi

BASE = "https://api.sofascore.com/api/v1"
CACHE = pathlib.Path("cache")
CACHE.mkdir(exist_ok=True)

# Sezon baslangici: 2023-24 oncesini alma
SINCE = datetime(2023, 7, 1, tzinfo=timezone.utc)

SLEEP = 1.2  # saniye. Dusurme - 429 yersin.


def get(path: str, cache_key: str | None = None) -> dict | None:
    """Cache'li GET. Cache varsa ag'a hic cikmaz."""
    if cache_key:
        f = CACHE / f"{cache_key}.json"
        if f.exists():
            return json.loads(f.read_text())

    r = requests.get(f"{BASE}/{path}", impersonate="chrome", timeout=30)
    time.sleep(SLEEP)

    if r.status_code == 404:
        return None  # bazi maclarda istatistik yok
    r.raise_for_status()
    data = r.json()

    if cache_key:
        (CACHE / f"{cache_key}.json").write_text(json.dumps(data))
    return data


def find_team_id(name: str = "Fenerbahce") -> int:
    """Takim ID'sini arama endpoint'inden bul. Hardcode etme, degisebilir."""
    res = get(f"search/all?q={name}")
    for item in res["results"]:
        if item["type"] == "team":
            e = item["entity"]
            print(f"Bulundu: {e['name']} (id={e['id']}, {e.get('country', {}).get('name')})")
            return e["id"]
    raise ValueError(f"{name} bulunamadi")


def fetch_events(team_id: int) -> list[dict]:
    """SINCE tarihine kadar geriye dogru tum gecmis maclari topla."""
    events, page = [], 0
    while True:
        data = get(f"team/{team_id}/events/last/{page}", f"events_{team_id}_p{page}")
        if not data or not data.get("events"):
            break

        batch = data["events"]
        events.extend(batch)

        oldest = min(e["startTimestamp"] for e in batch)
        print(f"  sayfa {page}: {len(batch)} mac, en eski "
              f"{datetime.fromtimestamp(oldest, timezone.utc):%Y-%m-%d}")

        if oldest < SINCE.timestamp():
            break
        page += 1

    # Filtrele: sadece bitmis ve SINCE sonrasi maclar
    return [
        e for e in events
        if e["startTimestamp"] >= SINCE.timestamp()
        and e["status"]["type"] == "finished"
    ]


def parse_stats(event: dict, stats: dict) -> list[dict]:
    """Bir macin istatistiklerini 2 satira (ev / deplasman) cevir."""
    if not stats or "statistics" not in stats:
        return []

    # period: "ALL" | "1ST" | "2ND" -> sadece mac geneli
    all_period = next(
        (p for p in stats["statistics"] if p["period"] == "ALL"), None
    )
    if not all_period:
        return []

    home, away = {}, {}
    for group in all_period["groups"]:
        for item in group["statisticsItems"]:
            key = item.get("key") or item["name"]
            # homeValue/awayValue sayisal, home/away string ("54%", "12/20")
            home[key] = item.get("homeValue", item.get("home"))
            away[key] = item.get("awayValue", item.get("away"))
            home[f"{key}_raw"] = item.get("home")
            away[f"{key}_raw"] = item.get("away")

    meta = {
        "event_id": event["id"],
        "date": datetime.fromtimestamp(
            event["startTimestamp"], timezone.utc
        ).date(),
        "competition": event["tournament"]["name"],
        "season": event.get("season", {}).get("name"),
        "round": event.get("roundInfo", {}).get("round"),
    }

    h_name = event["homeTeam"]["name"]
    a_name = event["awayTeam"]["name"]
    h_score = event["homeScore"].get("current")
    a_score = event["awayScore"].get("current")

    return [
        {**meta, "team": h_name, "opponent": a_name, "is_home": True,
         "goals_for": h_score, "goals_against": a_score, **home},
        {**meta, "team": a_name, "opponent": h_name, "is_home": False,
         "goals_for": a_score, "goals_against": h_score, **away},
    ]


def main():
    team_id = find_team_id("Fenerbahce")

    print("\nMaclar cekiliyor...")
    events = fetch_events(team_id)
    print(f"-> {len(events)} bitmis mac bulundu\n")

    rows, missing = [], []
    for i, ev in enumerate(events, 1):
        stats = get(f"event/{ev['id']}/statistics", f"stats_{ev['id']}")
        parsed = parse_stats(ev, stats)
        if parsed:
            rows.extend(parsed)
        else:
            missing.append(ev["id"])
        if i % 20 == 0:
            print(f"  {i}/{len(events)} islendi")

    df = pd.DataFrame(rows)
    df = df.sort_values(["date", "event_id"]).reset_index(drop=True)
    df.to_parquet("fb_team_match_stats.parquet", index=False)

    print(f"\nBitti: {len(df)} satir ({df['event_id'].nunique()} mac)")
    if missing:
        print(f"Istatistigi olmayan {len(missing)} mac: {missing[:10]}...")

    # Kolon envanteri - hangi metrikler gercekten dolu?
    print("\nDoluluk orani (ilk 30 kolon):")
    fill = df.notna().mean().sort_values(ascending=False)
    print(fill[~fill.index.str.endswith("_raw")].head(30).to_string())

    # Sezon x kulvar dagilimi
    print("\nSezon x kulvar:")
    fb = df[df["team"].str.contains("Fenerbah", na=False)]
    print(pd.crosstab(fb["season"], fb["competition"]).to_string())


if __name__ == "__main__":
    main()
    
