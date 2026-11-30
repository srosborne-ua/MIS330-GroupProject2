"""Stage 3 - LOAD: create the 3NF SQLite database and load cleaned CSVs."""
import sqlite3
from pathlib import Path

import pandas as pd

DATA = Path(__file__).parent / "data"
DB = Path(__file__).parent / "pokemon.db"

SCHEMA = """
DROP TABLE IF EXISTS pokemon_abilities;
DROP TABLE IF EXISTS pokemon_types;
DROP TABLE IF EXISTS abilities;
DROP TABLE IF EXISTS types;
DROP TABLE IF EXISTS pokemon;

CREATE TABLE pokemon (
    pokemon_id INTEGER PRIMARY KEY, name TEXT NOT NULL,
    height_m REAL, weight_kg REAL, base_experience REAL,
    hp INTEGER, attack INTEGER, defense INTEGER,
    sp_attack INTEGER, sp_defense INTEGER, speed INTEGER);
CREATE TABLE types (type_id INTEGER PRIMARY KEY, type_name TEXT NOT NULL UNIQUE);
CREATE TABLE abilities (ability_id INTEGER PRIMARY KEY, ability_name TEXT NOT NULL UNIQUE);
CREATE TABLE pokemon_types (
    pokemon_id INTEGER NOT NULL REFERENCES pokemon(pokemon_id),
    type_id INTEGER NOT NULL REFERENCES types(type_id),
    slot INTEGER NOT NULL, PRIMARY KEY (pokemon_id, type_id));
CREATE TABLE pokemon_abilities (
    pokemon_id INTEGER NOT NULL REFERENCES pokemon(pokemon_id),
    ability_id INTEGER NOT NULL REFERENCES abilities(ability_id),
    is_hidden INTEGER NOT NULL, PRIMARY KEY (pokemon_id, ability_id));
"""


def load():
    con = sqlite3.connect(DB)
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(SCHEMA)
    # parents first, then junction tables
    for name in ["pokemon", "types", "abilities", "pokemon_types", "pokemon_abilities"]:
        df = pd.read_csv(DATA / f"clean_{name}.csv")
        df.to_sql(name, con, if_exists="append", index=False)
        n = con.execute(f"SELECT COUNT(*) FROM {name}").fetchone()[0]
        print(f"{name}: {n} rows")
    con.commit()
    con.close()


if __name__ == "__main__":
    load()
