"""Stage 4 - QUERY: five SQL questions answered from the database."""
import sqlite3
from pathlib import Path

import pandas as pd

DB = Path(__file__).parent / "pokemon.db"

TOTAL = "(p.hp + p.attack + p.defense + p.sp_attack + p.sp_defense + p.speed)"

QUERIES = {
    "Q1: Which types have the most Pokemon?": """
        SELECT t.type_name, COUNT(*) AS pokemon_count
        FROM pokemon_types pt JOIN types t ON t.type_id = pt.type_id
        GROUP BY t.type_name ORDER BY pokemon_count DESC""",
    "Q2: Which types have the highest average total base stats?": f"""
        SELECT t.type_name, ROUND(AVG({TOTAL}), 1) AS avg_total_stats
        FROM pokemon p JOIN pokemon_types pt ON pt.pokemon_id = p.pokemon_id
        JOIN types t ON t.type_id = pt.type_id
        GROUP BY t.type_name ORDER BY avg_total_stats DESC""",
    "Q3: Which 10 Pokemon are strongest overall?": f"""
        SELECT p.name, {TOTAL} AS total_stats FROM pokemon p
        ORDER BY total_stats DESC LIMIT 10""",
    "Q4: Which abilities are shared by the most Pokemon?": """
        SELECT a.ability_name, COUNT(*) AS pokemon_count
        FROM pokemon_abilities pa JOIN abilities a ON a.ability_id = pa.ability_id
        GROUP BY a.ability_name ORDER BY pokemon_count DESC, a.ability_name LIMIT 10""",
    "Q5: Do dual-type Pokemon have higher average stats than single-type?": f"""
        SELECT CASE WHEN n.cnt = 2 THEN 'Dual-type' ELSE 'Single-type' END AS category,
               COUNT(*) AS pokemon_count, ROUND(AVG({TOTAL}), 1) AS avg_total_stats
        FROM pokemon p JOIN (SELECT pokemon_id, COUNT(*) AS cnt FROM pokemon_types
                             GROUP BY pokemon_id) n ON n.pokemon_id = p.pokemon_id
        GROUP BY category""",
}


def run_all():
    con = sqlite3.connect(DB)
    results = {q: pd.read_sql_query(sql, con) for q, sql in QUERIES.items()}
    con.close()
    return results


if __name__ == "__main__":
    for q, df in run_all().items():
        print(f"\n{q}\n{df.to_string(index=False)}")
