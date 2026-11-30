"""Stage 1 - COLLECT: pull data from PokeAPI and save raw CSVs."""
import json
import time
from pathlib import Path

import pandas as pd
import requests

BASE = "https://pokeapi.co/api/v2"
DATA = Path(__file__).parent / "data"
CACHE = DATA / "cache"
NUM_POKEMON = 200
DELAY = 0.1  # seconds between uncached requests


def get(url):
    """GET a URL as JSON, using a local cache so reruns don't hit the API."""
    CACHE.mkdir(parents=True, exist_ok=True)
    f = CACHE / (url.replace(BASE, "").strip("/").replace("/", "_").replace("?", "_") + ".json")
    if f.exists():
        return json.loads(f.read_text())
    r = requests.get(url, timeout=30)
    r.raise_for_status()
    f.write_text(r.text)
    time.sleep(DELAY)
    return r.json()


def collect():
    pokemon, p_types, p_abilities = [], [], []
    listing = get(f"{BASE}/pokemon?limit={NUM_POKEMON}")["results"]
    for item in listing:
        d = get(item["url"])
        row = {
            "id": d["id"], "name": d["name"], "height": d["height"],
            "weight": d["weight"], "base_experience": d["base_experience"],
        }
        for s in d["stats"]:
            row[s["stat"]["name"]] = s["base_stat"]
        pokemon.append(row)
        for t in d["types"]:
            p_types.append({"pokemon_id": d["id"], "type_name": t["type"]["name"], "slot": t["slot"]})
        for a in d["abilities"]:
            p_abilities.append({"pokemon_id": d["id"], "ability_name": a["ability"]["name"],
                                "is_hidden": a["is_hidden"]})

    types = [{"type_id": int(t["url"].rstrip("/").split("/")[-1]), "type_name": t["name"]}
             for t in get(f"{BASE}/type")["results"]]
    abilities = [{"ability_id": int(a["url"].rstrip("/").split("/")[-1]), "ability_name": a["name"]}
                 for a in get(f"{BASE}/ability?limit=400")["results"]]

    DATA.mkdir(exist_ok=True)
    for name, rows in [("pokemon", pokemon), ("pokemon_types", p_types),
                       ("pokemon_abilities", p_abilities), ("types", types),
                       ("abilities", abilities)]:
        pd.DataFrame(rows).to_csv(DATA / f"raw_{name}.csv", index=False)
        print(f"raw_{name}.csv: {len(rows)} rows")


if __name__ == "__main__":
    collect()
