"""Stage 2 - CLEANSE: clean raw CSVs and save cleaned CSVs."""
from pathlib import Path

import pandas as pd

DATA = Path(__file__).parent / "data"


def nice(s):
    return s.str.replace("-", " ").str.title()


def cleanse():
    p = pd.read_csv(DATA / "raw_pokemon.csv")
    pt = pd.read_csv(DATA / "raw_pokemon_types.csv")
    pa = pd.read_csv(DATA / "raw_pokemon_abilities.csv")
    t = pd.read_csv(DATA / "raw_types.csv")
    a = pd.read_csv(DATA / "raw_abilities.csv")
    print("before:", {"pokemon": len(p), "pokemon_types": len(pt), "pokemon_abilities": len(pa),
                      "types": len(t), "abilities": len(a)})

    # Pokemon: dedupe, fix nulls, convert units, rename columns, tidy names
    p = p.drop_duplicates("id")
    p["base_experience"] = p["base_experience"].fillna(p["base_experience"].median())
    p["height_m"] = p["height"] / 10      # decimeters -> meters
    p["weight_kg"] = p["weight"] / 10     # hectograms -> kg
    p["name"] = nice(p["name"])
    p = p.rename(columns={"id": "pokemon_id", "special-attack": "sp_attack",
                          "special-defense": "sp_defense"})
    p = p[["pokemon_id", "name", "height_m", "weight_kg", "base_experience",
           "hp", "attack", "defense", "sp_attack", "sp_defense", "speed"]]

    # Lookup tables: only types/abilities that exist, tidy names, dedupe
    t = t[~t["type_name"].isin(["unknown", "shadow", "stellar"])].drop_duplicates("type_id")
    t["type_name"] = nice(t["type_name"])
    a = a.drop_duplicates("ability_id")
    a["ability_name"] = nice(a["ability_name"])

    # Junction tables: swap names for foreign-key ids
    pt["type_name"] = nice(pt["type_name"])
    pt = pt.merge(t, on="type_name").drop(columns="type_name").drop_duplicates(["pokemon_id", "type_id"])
    pa["ability_name"] = nice(pa["ability_name"])
    pa = pa.merge(a, on="ability_name").drop(columns="ability_name").drop_duplicates(["pokemon_id", "ability_id"])
    pa["is_hidden"] = pa["is_hidden"].astype(int)

    # Keep only abilities used by our Pokemon so the table matches the data collected
    a = a[a["ability_id"].isin(pa["ability_id"])]

    out = {"pokemon": p, "pokemon_types": pt[["pokemon_id", "type_id", "slot"]],
           "pokemon_abilities": pa[["pokemon_id", "ability_id", "is_hidden"]],
           "types": t, "abilities": a}
    for name, df in out.items():
        df.to_csv(DATA / f"clean_{name}.csv", index=False)
    print("after:", {k: len(v) for k, v in out.items()})


if __name__ == "__main__":
    cleanse()
