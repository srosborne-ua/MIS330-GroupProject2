# MIS 330 Group Project 2: PokéAPI Data Pipeline

Pipeline: Collect → Cleanse → Load → Query → Visualize. Presentation Dec 1; deliverable due Dec 3. Team of 3 presenters (names not yet decided; placeholder "[add names]" is in the report and slides). Slides are deliberately NOT labeled with presenters; the team splits them up themselves.

## Decisions already made (don't re-ask)
- API: PokéAPI (chosen over DummyJSON and TMDB). First 200 Pokémon.
- Database: SQLite (instructor approved). Charts: matplotlib.
- Slide style: white, dark text, simple, with a light Pokémon touch (user asked for it Nov 30, "simple and not overwhelming"). Crimson (#9E1B32) marks meaning only (the chart bars, and the current stage in the Collect → … → Visualize tracker, which the user specifically likes). Pokémon yellow (#FFCB05) is the decoration: a thin band along the top edge of every slide, a short bar above the cover title, and a pale-yellow circle behind Pikachu on the cover. Pictures are official artwork from PokéAPI's sprite URLs (downloaded to `data/cache/art/`, not committed), used on the cover (Pikachu), the team slide (Bulbasaur, Charmander, Squirtle), the Bulbasaur JSON example, and one small top-right picture per question slide tied to its answer (Squirtle=Water, Articuno=Ice, Mewtwo=strongest, Bulbasaur=Chlorophyll, Charizard=dual-type; all checked in pokemon.db). Don't add more. Titles are dark, not crimson. Cover only what the rubric requires; don't go beyond the requirements.
- Slide writing: full sentences that a presenter can read aloud, slightly verbose rather than terse (the user found bullet fragments too lean); about 20 slides, split rather than crammed. Simple, clear language at an advanced-college level. Do NOT explain basics (what SQL or a JOIN is, kiddie analogies). Spend the space on the advanced points: 1NF/2NF/3NF and anomalies, junction-table design (composite PKs, relationship attributes), enforced FKs and load order, counting pairs vs. entities through junction tables, derived tables, sample-size caveats, and limitations. Each question slide shows Answer / What it means / How the query works, plus the exact SQL (pulled from data_analysis.QUERIES). Every slide except the title has speaker notes.
- Every claim in the slides and report must come from the code's output (or simple arithmetic on it). No stats computed ad hoc outside the pipeline, and no general Pokemon knowledge (legendary status, generations, total Pokedex size).
- Presentation: 15 minutes, 3 presenters, assume Dec 1.
- The `types` table has 18 rows (API only has 18); the other tables have at least 50 rows. This is allowed by the requirements.

## Files
| File | Purpose |
|---|---|
| `data_collection.py` | Calls PokéAPI (cached in `data/cache/`), writes `data/raw_*.csv` |
| `data_cleansing.py` | Writes `data/clean_*.csv` |
| `data_loading.py` | Builds the 3NF schema, loads `pokemon.db` |
| `data_analysis.py` | 5 SQL queries (`run_all()`) |
| `data_visualization.py` | 5 charts in `charts/` |
| `build_documents.py` | Builds `MIS330_Group2_Report.docx` and `MIS330_Group2_Presentation.pptx` from the charts. Findings text is hardcoded; update it if results change. |
| `CHARTS.md` | Explains how the charts are created (query → DataFrame → `bar()` → PNG). Matches slide 14; update both if `data_visualization.py` changes. |
| `run_all.sh` | Runs everything in order (creates the venv in `~/.venvs/mis330-pokeapi` if missing or broken) |
| `requirements.txt` | Python packages |

Rubric requires the five `data_*.py` names exactly. Do not rename them. `build_documents.py` and `run_all.sh` are helpers, not graded deliverables.

## Run
```
./run_all.sh
```
This creates a venv at `~/.venvs/mis330-pokeapi` from `requirements.txt` if needed (it is kept outside the project on purpose: the project sits in iCloud-synced Documents, and iCloud offloads venv files, which made Python hang on import), runs the five pipeline scripts, then rebuilds the report and slides. Rebuilding overwrites the .docx and .pptx, so any hand edits made in Word/PowerPoint (such as team names) are lost. Add names in `build_documents.py` instead.

## Database (3NF)
pokemon (200), types (18), abilities (122), pokemon_types (290), pokemon_abilities (523). The two junction tables resolve the many-to-many relationships.

## Analysis questions
1. Pokémon count by type
2. Average total base stats by type
3. Top 10 strongest Pokémon
4. Top 10 most shared abilities
5. Dual-type vs. single-type average stats

## Key findings
- Water is the most common type (43). Poison has 36 and Flying 32.
- Ice has the highest average stats (514) and Dark has 465, but Ice has only 5 Pokémon and Dark only 2, so the averages are unreliable. Keep this caveat in the report and slides.
- Mewtwo is the strongest at 680 total stats.
- Chlorophyll is the most shared ability (18).
- Dual-type averages 406 vs. 395 for single-type.

## Open items
- Add team member names (cover page, title slide, intro slide).
- Open the .docx and .pptx to check layout. The deck was checked with an approximate renderer (real Calibri/Consolas metrics), not in PowerPoint itself.
- Before zipping for Blackboard, remove `__pycache__/` (and `data/cache/`, 22 MB of saved API responses). There is no venv in the project folder anymore.
