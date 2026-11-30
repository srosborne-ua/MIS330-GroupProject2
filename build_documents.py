"""Builds the Word report and PowerPoint slides from the charts.

Run after data_visualization.py. The findings text below is written by hand;
update it if the query results change.

Slide style: white background, dark text, light Pokemon touches. Crimson marks
meaning (the pipeline stage each slide covers). Pokemon yellow is the decoration:
a thin band along the top edge of every slide, a short bar above the cover title,
and a soft circle behind Pikachu on the cover. A few slides show official artwork
of a Pokemon from our data that ties to the slide (e.g. Squirtle on the Water answer).
"""
import json
from pathlib import Path
import requests
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from docx import Document
from docx.shared import Inches as DI, Pt as DP

ROOT = Path(__file__).parent
CH = ROOT / "charts"
ACC = RGBColor(0x9E, 0x1B, 0x32)
YELLOW = RGBColor(0xFF, 0xCB, 0x05)
PALE_YELLOW = RGBColor(0xFF, 0xF4, 0xC7)
DARK = RGBColor(0x22, 0x22, 0x22)
MID = RGBColor(0x55, 0x55, 0x55)
LIGHT = RGBColor(0xAA, 0xAA, 0xAA)
MONO = "Consolas"
STAGES = ["Collect", "Cleanse", "Load", "Query", "Visualize"]

# Used by the report
QS = [
    ("Which types have the most Pokemon?", "q1_type_counts.png",
     "Water is the most common type (43 Pokemon), followed by Poison (36) and Flying (32). Steel and Dark have only 2 each."),
    ("Which types have the highest average total base stats?", "q2_type_stats.png",
     "Ice (514) and Dark (465) lead, but Ice has only 5 Pokemon and Dark only 2, so small groups skew the averages. Bug (337) and Fairy (338) are lowest."),
    ("Which 10 Pokemon are strongest overall?", "q3_top10.png",
     "Mewtwo is far ahead at 680 total stats. Dragonite and Mew follow at 600. Articuno, Zapdos and Moltres tie at 580."),
    ("Which abilities are shared by the most Pokemon?", "q4_abilities.png",
     "Chlorophyll is the most common ability (18 Pokemon), then Run Away (14). Abilities are widely shared, so the abilities table is many-to-many."),
    ("Do dual-type Pokemon have higher average stats than single-type?", "q5_dual_vs_single.png",
     "Slightly. Dual-type averages 406 (90 Pokemon) vs. 395 for single-type (110 Pokemon), a gap of only 11 points."),
]

# Used by the slides: (title, chart, answer, what it means, how the query works, speaker notes).
# The SQL shown on each slide is taken from data_analysis.QUERIES, so it always matches the graded code.
# Every claim here must come from the query output (or simple arithmetic on it), not general knowledge.
SLIDE_QS = [
    ("Q1: Which type has the most Pokemon?", "q1_type_counts.png",
     "Water is the most common type, with 43 Pokemon.",
     "Poison is second with 36 and Flying is third with 32, while Steel and Dark have only 2 each. Because a "
     "dual-type Pokemon is counted once for each of its types, the bars add up to 290 rather than 200, so each "
     "bar shows how many Pokemon have that type.",
     "The query joins pokemon_types to types to get each type's name, groups the rows by type, and counts the "
     "rows in each group.",
     "Point out that the bars add up to 290, not 200. That's the junction-table effect from the previous slide."),
    ("Q2: Which type has the highest average stats?", "q2_type_stats.png",
     "Ice has the highest average at 514, followed by Dark at 465.",
     "Both of those averages come from very small groups: Ice has only 5 Pokemon and Dark has only 2, so a few "
     "strong Pokemon can pull the average up a lot. Psychic, with 18 Pokemon and an average of 456, is the most "
     "reliable high score. Bug (337) and Fairy (338) have the lowest averages.",
     "The query joins three tables (pokemon for the stats, pokemon_types for the pairs, and types for the names), "
     "then averages total stats for each type. A dual-type Pokemon counts toward both of its types' averages.",
     "The key point is the sample-size caveat. The group sizes come from the Q1 counts."),
    ("Q3: Which 10 Pokemon are strongest?", "q3_top10.png",
     "Mewtwo is the strongest Pokemon, with 680 total stats.",
     "Mewtwo is 80 points ahead of Dragonite and Mew, which tie for second at 600. Articuno, Zapdos, and Moltres "
     "tie at 580, and the top 10 cuts off at 535.",
     "This query uses only the pokemon table. It adds the six stat columns together for each Pokemon, sorts from "
     "highest to lowest, and keeps the first 10.",
     "This is the only single-table query. Total stats is calculated on the fly, not stored."),
    ("Q4: Which abilities are shared by the most Pokemon?", "q4_abilities.png",
     "Chlorophyll is the most shared ability, found on 18 Pokemon.",
     "Run Away comes next with 14, and these counts include hidden abilities. One ability can belong to many "
     "Pokemon, and one Pokemon can have several abilities. That many-to-many relationship is exactly why "
     "abilities have their own table plus a junction table.",
     "The query joins pokemon_abilities to abilities, groups by ability name, counts each group, and keeps the "
     "top 10. When two abilities have the same count, they're sorted alphabetically.",
     "Same pattern as Q1, but on the abilities junction table. Connect it back to the schema design."),
    ("Q5: Are dual-type Pokemon stronger than single-type?", "q5_dual_vs_single.png",
     "Dual-type Pokemon average 406 total stats, compared with 395 for single-type.",
     "The 90 dual-type Pokemon come out 11 points ahead of the 110 single-type Pokemon. On averages around 400, "
     "that's a difference of less than 3%, so having a second type barely changes overall strength.",
     "A derived table first counts how many types each Pokemon has. The outer query then uses CASE to label each "
     "Pokemon as single-type or dual-type, and averages total stats for each group.",
     "This is the query with the derived table. The answer is technically yes, but the gap is small."),
]

# ---------------- Slides ----------------
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]


def P(*runs, size=20, after=10):
    """One paragraph. Each run is plain text or (text, 'b'/'acc'/'mid'/'light'/'mono', combined with '+')."""
    return {"runs": runs, "size": size, "after": after}


def fill(tf, paras):
    tf.word_wrap = True
    for i, para in enumerate(paras):
        if isinstance(para, str):
            para = P(para)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(para["after"])
        for r in para["runs"]:
            text, style = (r, "") if isinstance(r, str) else r
            style = style.split("+")
            run = p.add_run()
            run.text = text
            f = run.font
            f.size = Pt(para["size"])
            f.bold = "b" in style
            f.color.rgb = ACC if "acc" in style else MID if "mid" in style else LIGHT if "light" in style else DARK
            if "mono" in style:
                f.name = MONO


def write(s, l, t, w, h, paras):
    box = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    fill(box.text_frame, paras)
    return box


def bar(s, l, t, w, h, color=YELLOW, shape=MSO_SHAPE.RECTANGLE):
    """Solid shape with no outline (used for the small decorative accents)."""
    r = s.shapes.add_shape(shape, Inches(l), Inches(t), Inches(w), Inches(h))
    r.fill.solid()
    r.fill.fore_color.rgb = color
    r.line.fill.background()
    r.shadow.inherit = False
    return r


ART = ROOT / "data" / "cache" / "art"


def art(pokemon_id):
    """Official artwork for one Pokemon, downloaded once from the sprite URL in its cached API response."""
    path = ART / f"{pokemon_id}.png"
    if not path.exists():
        record = json.loads((ROOT / "data" / "cache" / f"pokemon_{pokemon_id}.json").read_text())
        url = record["sprites"]["other"]["official-artwork"]["front_default"]
        resp = requests.get(url, timeout=30)
        resp.raise_for_status()
        ART.mkdir(parents=True, exist_ok=True)
        path.write_bytes(resp.content)
    return path


def pic(s, pokemon_id, l, t, h):
    """Place a Pokemon's artwork (square, transparent background) with its top-left corner at (l, t)."""
    return s.shapes.add_picture(str(art(pokemon_id)), Inches(l), Inches(t), height=Inches(h))


def blank_slide():
    """Every slide starts with a thin yellow band along the top edge."""
    s = prs.slides.add_slide(blank)
    bar(s, 0, 0, 13.333, 0.1)
    return s


def new(title, stage=(), notes=None):
    """A slide with a title and, for pipeline slides, a stage tracker showing where we are."""
    s = blank_slide()
    write(s, 0.6, 0.3, 12.1, 0.8, [P((title, "b"), size=30, after=0)])
    if stage:
        runs = []
        for i, name in enumerate(STAGES):
            if i:
                runs.append(("  →  ", "light"))
            runs.append((name, "b+acc" if name in stage else "light"))
        write(s, 0.6, 1.0, 12.1, 0.4, [P(*runs, size=14, after=0)])
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    return s


def table(s, rows, l, t, colw, size=15):
    """Plain grid table: bold header row, no fills or banding."""
    gf = s.shapes.add_table(len(rows), len(rows[0]), Inches(l), Inches(t), Inches(sum(colw)), Inches(0.4 * len(rows)))
    tblPr = gf.table._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = tblPr.makeelement(qn("a:tableStyleId"), {})
        tblPr.append(sid)
    sid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # "No Style, Table Grid"
    for j, w in enumerate(colw):
        gf.table.columns[j].width = Inches(w)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = gf.table.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.text_frame.text = ""
            fill(cell.text_frame, [P((val, "b" if i == 0 else ""), size=size, after=0)])
    return gf


def bullets(items, size=20, after=10):
    return [P("• " + x, size=size, after=after) if isinstance(x, str) else x for x in items]


# 1. Title
s = blank_slide()
bar(s, 0.9, 2.0, 1.3, 0.1)
bar(s, 8.4, 1.45, 4.3, 4.3, color=PALE_YELLOW, shape=MSO_SHAPE.OVAL)
pic(s, 25, 8.75, 1.8, 3.6)  # Pikachu
write(s, 0.8, 2.2, 7.4, 3, [
    P(("Pokemon Data Pipeline", "b"), size=44, after=6),
    P("MIS 330 Group Project 2", size=24, after=30),
    P("Team members: [add names]", size=20, after=6),
    P(("December 1", "mid"), size=20),
])

def paras(s, items, top=1.55, size=19, after=12, left=0.6, width=12.1, height=None):
    """Full-sentence paragraphs. Each item is a sentence string, or (bold lead, sentence)."""
    out = []
    for it in items:
        if isinstance(it, tuple):
            out.append(P((it[0] + " ", "b"), it[1], size=size, after=after))
        else:
            out.append(P(it, size=size, after=after))
    return write(s, left, top, width, height or (7.3 - top), out)


# 2. Team and project
s = new("Team and project", notes=(
    "Introduce each team member, then the data source and what we set out to do."))
paras(s, [
    ("Team:", "[add names]"),
    ("Data source:", "We used PokeAPI (pokeapi.co), a free public REST API that returns Pokemon data as JSON and "
     "doesn't require an API key or a login."),
    ("Scope:", "We collected the first 200 Pokemon by ID number, along with the full lists of types and abilities "
     "that the API provides."),
    ("Purpose:", "Our goal was to build a complete data pipeline, from raw API responses to a normalized database, "
     "and then use SQL to answer five questions about Pokemon types, abilities, and strength."),
], size=21, after=18, height=3.9)
for i, pid in enumerate([1, 4, 7]):  # Bulbasaur, Charmander, Squirtle (#1, #4, #7 in our data)
    pic(s, pid, 7.4 + i * 1.85, 5.35, 1.75)

# 3. Questions
s = new("Our five questions", notes=(
    "Read each question and the sentence under it. These are the questions the Query and Visualize stages answer."))
qs = [
    ("1.  Which type has the most Pokemon?", "This shows how our 200 Pokemon are spread across the 18 types."),
    ("2.  Which type has the highest average stats?", "This compares how strong each type is on average, using total base stats."),
    ("3.  Which 10 Pokemon are strongest?", "This ranks individual Pokemon by the sum of their six base stats."),
    ("4.  Which abilities are shared by the most Pokemon?", "This shows which abilities are most common and how heavily abilities are shared."),
    ("5.  Are dual-type Pokemon stronger than single-type?", "This tests whether having a second type goes along with higher stats."),
]
out = []
for q, why in qs:
    out += [P((q, "b"), size=20, after=2), P((why, "mid"), size=17, after=14)]
write(s, 0.6, 1.5, 12.1, 5.8, out)

# 4. Pipeline overview
s = new("Pipeline overview", notes=(
    "Walk through the five stages at a high level. The next slides go through each one in detail."))
table(s, [
    ["Stage", "What we did", "Output"],
    ["1. Collect", "Python's requests library calls the PokeAPI list endpoint, then makes one detail call for each of "
                   "the 200 Pokemon and downloads the full type and ability lists. Every response is cached to disk.",
     "5 raw CSV files"],
    ["2. Cleanse", "pandas flattens the nested JSON into tables, converts units, standardizes names, trims the lookup "
                   "tables to what we use, and replaces names with ID numbers so the tables can be linked.",
     "5 clean CSV files"],
    ["3. Load", "SQLite stores the clean data in a five-table schema in Third Normal Form, with primary keys and "
                "enforced foreign keys.", "pokemon.db"],
    ["4. Query", "Five SQL queries answer our questions using multi-table joins, GROUP BY aggregates, and a derived "
                 "table.", "5 result tables"],
    ["5. Visualize", "matplotlib turns each query result into a bar chart, and those charts go straight into the "
                     "report and these slides.", "5 PNG charts"],
], 0.6, 1.55, [1.8, 8.1, 2.2], size=16)
write(s, 0.6, 6.55, 12.1, 0.6, [P(("Each stage is a separate Python file that reads the previous stage's output, "
                                   "so any stage can be rerun on its own.", "mid"), size=15)])

# 5. Collect: calling the API
s = new("Step 1, Collect: calling the API", stage=["Collect"], notes=(
    "Emphasize the caching: it makes the pipeline reproducible and avoids hitting the API on every run."))
paras(s, [
    "First, we request /pokemon?limit=200, which returns the name and URL of each of the first 200 Pokemon.",
    "Then we call each of those 200 URLs to get the full record for that Pokemon: its height, weight, base "
    "experience, six base stats, types, and abilities.",
    "We also request the /type and /ability lists, and we pull each type's and ability's ID number out of its "
    "resource URL.",
    "Every response is saved to a local cache, and requests that aren't cached yet are spaced 0.1 seconds apart. "
    "That keeps us from overloading the API, and it means rerunning the script gives the same data without "
    "calling the API again.",
    "If any request fails, the script stops with an error instead of saving incomplete data.",
], size=19, after=14)

# 6. Collect: nested JSON to rows
s = new("Step 1, Collect: from nested JSON to rows", stage=["Collect"], notes=(
    "Use the Bulbasaur example on the right: one nested list in the JSON becomes two rows in the CSV."))
paras(s, [
    "The API returns nested JSON. A Pokemon's types, abilities, and stats are each stored as a list of objects "
    "inside the main record.",
    "We flatten those lists into rows. The six stats become six columns on the Pokemon's row, and each type and "
    "each ability becomes its own row that pairs the Pokemon with that type or ability.",
    "The result is five raw CSV files: 200 Pokemon, 290 Pokemon-type pairs, 523 Pokemon-ability pairs, 20 types, "
    "and 374 abilities.",
], size=19, after=14, width=6.1)
write(s, 7.0, 1.6, 5.9, 5.4, [
    P(("API response (nested JSON)", "b"), size=17, after=6),
    P(('"types": [', "mono"), size=12, after=0),
    P(('  {"slot": 1, "type": {"name": "grass", ...}},', "mono"), size=12, after=0),
    P(('  {"slot": 2, "type": {"name": "poison", ...}}', "mono"), size=12, after=0),
    P((']', "mono"), size=12, after=24),
    P(("Flattened (raw_pokemon_types.csv)", "b"), size=17, after=6),
    P(("pokemon_id, type_name, slot", "mono"), size=12, after=0),
    P(("1, grass, 1", "mono"), size=12, after=0),
    P(("1, poison, 2", "mono"), size=12, after=24),
    P(("Pokemon #1 (Bulbasaur) is Grass/Poison.", "mid"), size=15),
])
pic(s, 1, 7.0, 4.85, 1.8)  # Bulbasaur, the example above

# 7. Cleanse (1 of 2)
s = new("Step 2, Cleanse: fixing the raw data", stage=["Cleanse"], notes=(
    "Each paragraph is one problem we found in the raw data and what we did about it."))
paras(s, [
    ("Units.", "The API reports height in decimeters and weight in hectograms. We divided both by 10, so "
     "Bulbasaur's height of 7 and weight of 69 became 0.7 m and 6.9 kg."),
    ("Names.", "Names came in lowercase with hyphens, like mr-mime and run-away. We replaced the hyphens with "
     "spaces and used title case, giving Mr Mime and Run Away. This also matters for the next step, because names "
     "have to match exactly before we can swap them for ID numbers."),
    ("Non-battle types.", "The type list had 20 entries, including unknown and stellar, which no Pokemon in our data "
     "has. We removed them, leaving the 18 real types."),
    ("Column names and data types.", "We renamed columns like special-attack to sp_attack so they can be used in SQL "
     "without quoting, and we converted is_hidden from True/False to 1/0 because SQLite has no Boolean type."),
], size=18, after=14)

# 8. Cleanse (2 of 2)
s = new("Step 2, Cleanse: preparing the tables to link", stage=["Cleanse"], notes=(
    "The inner-join point is worth slowing down on: it's how we know no data was lost in the merge."))
paras(s, [
    ("Unused abilities.", "The ability list had 374 entries, but our 200 Pokemon only use 122 of them. We kept "
     "only those 122, so the abilities table matches the data we actually loaded."),
    ("Names to IDs.", "In the pair tables, we replaced each type or ability name with its ID number by merging "
     "against the lookup table. Because that merge is an inner join, any pair whose name didn't match would be "
     "dropped. All 290 type pairs and all 523 ability pairs matched, so nothing was lost."),
    ("Duplicates and missing values.", "We removed duplicate Pokemon and duplicate pairs, so no primary key would "
     "be inserted twice. We also fill any missing base experience with the median. In our 200 Pokemon, none were "
     "missing."),
], size=18, after=14, height=4.6)
write(s, 0.6, 6.3, 12.1, 0.9, [P(("Row counts before and after cleaning: pokemon 200 → 200, types 20 → 18, "
                                  "abilities 374 → 122, and both pair tables unchanged at 290 and 523. The results "
                                  "are saved as clean_*.csv.", "mid"), size=15)])

# 9. Load: schema
s = new("Step 3, Load: the database schema", stage=["Load"], notes=(
    "Walk left to right across the diagram: each junction table sits between pokemon and one lookup table."))
BOXES = [
    ("types", "18 rows", ["type_id  (PK)", "type_name"]),
    ("pokemon_types", "290 rows  ·  junction", ["pokemon_id  (FK)", "type_id  (FK)", "slot"]),
    ("pokemon", "200 rows", ["pokemon_id  (PK)", "name, height_m, weight_kg", "base_experience", "6 stat columns"]),
    ("pokemon_abilities", "523 rows  ·  junction", ["pokemon_id  (FK)", "ability_id  (FK)", "is_hidden"]),
    ("abilities", "122 rows", ["ability_id  (PK)", "ability_name"]),
]
BW, GAP, BX, BY, BH = 2.2, 0.36, 0.5, 1.65, 1.95
for i, (name, rows, cols) in enumerate(BOXES):
    x = BX + i * (BW + GAP)
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(BY), Inches(BW), Inches(BH))
    r.fill.background()
    r.line.color.rgb = DARK
    r.line.width = Pt(1)
    r.shadow.inherit = False
    tf = r.text_frame
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.vertical_anchor = 1  # top
    fill(tf, [P((name, "b"), size=16, after=0), P((rows, "mid"), size=12, after=8)] + [P(c, size=13, after=2) for c in cols])
    if i:
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x - GAP), Inches(BY + BH / 2), Inches(x), Inches(BY + BH / 2))
        c.line.color.rgb = DARK
        c.line.width = Pt(1.5)
paras(s, [
    "The database has three entity tables (pokemon, types, and abilities) and two junction tables that record which "
    "Pokemon has which types and abilities.",
    "Each line in the diagram is a foreign key. Every row in a junction table points to one Pokemon and to one type "
    "or one ability.",
    "data_loading.py builds this schema in SQLite and loads the five clean CSV files into it, producing pokemon.db.",
], top=3.9, size=18, after=12)

# 10. Load: design decisions
s = new("Step 3, Load: design decisions", stage=["Load"], notes=(
    "These are the choices that make the schema correct and the load repeatable."))
paras(s, [
    "The entity tables use PokeAPI's own ID numbers as primary keys, so our IDs match the source data.",
    "Each junction table has a composite primary key, such as (pokemon_id, type_id), which makes it impossible to "
    "store the same pairing twice.",
    "The slot and is_hidden columns describe the pairing rather than the Pokemon, so they're stored on the junction tables "
    "instead of on pokemon.",
    "Foreign keys are enforced with PRAGMA foreign_keys = ON. Because of that, we load the parent tables first and "
    "the junction tables last.",
    "We create the tables with our own CREATE TABLE statements, including NOT NULL and UNIQUE constraints, and "
    "pandas only appends rows. That way the column types and constraints come from our design, not from pandas.",
    "The script drops and recreates every table on each run, so rerunning it always rebuilds the database from "
    "scratch.",
    "The types table has 18 rows because the API only has 18 battle types, which the project requirements allow.",
], size=17, after=9)

# 11. Normalization: the flat-table problem
s = new("Why five tables? The problem with one flat table", stage=["Load"], notes=(
    "Use Bulbasaur to make the anomalies concrete before naming the normal forms on the next slide."))
write(s, 0.6, 1.55, 5.6, 0.5, [P(("One flat table", "b"), size=18)])
table(s, [
    ["name", "hp", "type", "ability"],
    ["Bulbasaur", "45", "Grass", "Overgrow"],
    ["Bulbasaur", "45", "Grass", "Chlorophyll"],
    ["Bulbasaur", "45", "Poison", "Overgrow"],
    ["Bulbasaur", "45", "Poison", "Chlorophyll"],
], 0.6, 2.1, [1.6, 0.8, 1.4, 1.9], size=15)
paras(s, [
    "If we stored everything in one flat table, Bulbasaur would need four rows: two types times two abilities.",
    "Its name and stats would be copied four times. Changing its HP in one row would leave three rows with the old "
    "value. That's an update anomaly.",
    "If we deleted the last Pokemon of a type, we'd also lose the fact that the type exists. That's a deletion "
    "anomaly.",
    "In our design, Bulbasaur is stored once in pokemon, and the junction tables hold two short rows each for its "
    "types and abilities.",
], left=6.8, width=6.1, top=1.55, size=17, after=12)

# 12. Normal forms
s = new("How our schema meets Third Normal Form", stage=["Load"], notes=(
    "Go through the three normal forms in order. Each one builds on the one before it."))
paras(s, [
    ("First Normal Form.", "Every column holds a single value, and there are no repeating groups. We don't have "
     "type1 and type2 columns or ability1 through ability3. Each pairing is its own row in a junction table."),
    ("Second Normal Form.", "Every non-key column depends on the whole primary key. In the junction tables, slot "
     "and is_hidden depend on the full Pokemon-type or Pokemon-ability pair, not on just one part of it."),
    ("Third Normal Form.", "No non-key column depends on another non-key column. A type's name is stored only in "
     "types, not repeated next to every Pokemon. Total stats is calculated in our queries instead of being stored, "
     "because a stored total would depend on the six stat columns."),
], size=19, after=18)

# 13. Query: analysis design
s = new("Step 4, Query: how we designed the analysis", stage=["Query"], notes=(
    "These points explain the results on the next five slides, especially why Q1 adds up to 290."))
paras(s, [
    "Total stats is the sum of hp, attack, defense, sp_attack, sp_defense, and speed. We calculate it inside each "
    "query rather than storing it, so it can never fall out of sync with the six stat columns.",
    "When we count through a junction table, we're counting pairs, not Pokemon. A dual-type Pokemon has two rows in "
    "pokemon_types, so it's counted once for each type. That's why the type counts in Q1 add up to 290 instead of "
    "200, and why a dual-type Pokemon contributes to two averages in Q2.",
    "Q5 uses a derived table, which is a subquery in the FROM clause. It counts each Pokemon's types first, so the "
    "outer query can group Pokemon into single-type and dual-type.",
    "We check how many Pokemon are behind each type average before trusting it, because an average of two or five "
    "Pokemon can be pulled far up or down by just one of them.",
    "All five queries are defined once in data_analysis.py. data_visualization.py imports those same queries, so "
    "every chart comes from exactly the SQL shown on its slide.",
], size=17, after=10)

# 14. Visualize: how the charts are made (details in CHARTS.md)
s = new("Step 5, Visualize: how the charts are made", stage=["Visualize"], notes=(
    "Every chart on the next five slides comes from this one function. Point out that the charts are "
    "generated, not drawn by hand, so rerunning the pipeline updates them."))
paras(s, [
    "data_visualization.py doesn't write any SQL of its own. It calls run_all() from data_analysis.py, which runs "
    "each of the five queries against pokemon.db with pandas and returns each result as a DataFrame.",
    "A single function, bar(), turns each DataFrame into a matplotlib bar chart. Each bar is one row of the query "
    "result, so a chart shows exactly what its query returned, in the same order.",
    "We used bar charts because every question compares one number across categories. Q3 is horizontal so the "
    "Pokemon names are easy to read, with the rows reversed so the strongest Pokemon is at the top. The other "
    "charts are vertical, with their labels rotated 45 degrees so they don't overlap.",
    "All five charts share one color and have no title, because the slide heading already states the question. "
    "The axes show only whole numbers, and the top and right borders are removed to cut clutter.",
    "Each chart is saved as a 150-dpi PNG in the charts folder, and build_documents.py inserts those files into "
    "the report and these slides, so rerunning the pipeline updates every chart automatically.",
], size=18, after=12)

# 15-19. One slide per question
from data_analysis import QUERIES
SQLS = [" ".join(q.split()) for q in QUERIES.values()]
# One Pokemon per question that fits its answer, checked against pokemon.db:
# Squirtle is Water (Q1), Articuno is Ice (Q2), Mewtwo is the strongest (Q3),
# Bulbasaur has Chlorophyll (Q4), Charizard is dual-type Fire/Flying (Q5).
Q_ART = [7, 144, 150, 1, 6]
for (title, img, answer, means, how, notes), sql, pid in zip(SLIDE_QS, SQLS, Q_ART):
    s = new(title, stage=["Query", "Visualize"], notes=notes)
    pic(s, pid, 11.55, 0.2, 1.35)
    s.shapes.add_picture(str(CH / img), Inches(0.3), Inches(1.65), height=Inches(4.1))
    write(s, 7.3, 1.55, 5.65, 4.85, [
        P(("Answer", "b+mid"), size=14, after=2),
        P((answer, "b"), size=18, after=12),
        P(("What it means", "b+mid"), size=14, after=2),
        P(means, size=15, after=12),
        P(("How the query works", "b+mid"), size=14, after=2),
        P(how, size=15),
    ])
    write(s, 0.6, 6.45, 12.1, 0.95, [P((sql, "mono+mid"), size=10, after=0)])

# 20. Findings
s = new("Major findings", notes="Recap the five answers.")
paras(s, [
    "Water is the most common type in our data, with 43 Pokemon, followed by Poison with 36 and Flying with 32.",
    "Ice and Dark have the highest average stats, but with only 5 and 2 Pokemon, those averages aren't reliable. "
    "Psychic, with 18 Pokemon and an average of 456, is the most reliable high score.",
    "Mewtwo is the strongest individual Pokemon at 680 total stats, 80 points ahead of Dragonite and Mew.",
    "Chlorophyll is the most widely shared ability, appearing on 18 Pokemon.",
    "Dual-type Pokemon average 406 total stats and single-type Pokemon average 395, a gap of less than 3%.",
], size=19, after=14)

# 21. Limitations
s = new("Limitations", notes="Close with what the data can't tell us, then thank the audience and take questions.")
paras(s, [
    "We only collected the first 200 Pokemon by ID number, so our results may not hold for Pokemon beyond #200.",
    "Several types have very few Pokemon in our data: Ice has 5, Ghost has 4, Dragon has 3, and Steel and Dark have "
    "2 each. Averages for those types can change a lot because of a single Pokemon.",
    "Total base stats is only a rough measure of strength. Our database doesn't include moves, and it doesn't "
    "capture what abilities do or how types match up against each other.",
    "Type counts are counts of Pokemon-type pairs, so they can't be added up to get the number of Pokemon.",
], size=19, after=14)
prs.save(ROOT / "MIS330_Group2_Presentation.pptx")

# ---------------- Report ----------------
d = Document()
d.styles["Normal"].font.size = DP(11)
d.add_heading("MIS 330-001 Group Project 2: Data Pipeline", 0)
d.add_paragraph("PokeAPI Data Pipeline: Collect, Cleanse, Load, Query, Visualize")
d.add_paragraph("Team members: [add names]")
d.add_paragraph("December 1")
d.add_page_break()

d.add_heading("1. Data Source and Written Summary", 1)
d.add_heading("Executive Summary", 2)
d.add_paragraph(
    "Data source: PokeAPI (https://pokeapi.co/docs/v2), a free public API with no key required. We collected the first "
    "200 Pokemon with their types, abilities and six base stats, plus the full lists of types and abilities.")
d.add_paragraph(
    "Data quality issues: the JSON was deeply nested; height and weight were in non-standard units (decimeters, hectograms); "
    "names used hyphens and lowercase; the type list included non-battle types "
    "(unknown, stellar); and the ability list held 374 entries, many unused by our Pokemon.")
d.add_paragraph("Major findings:")
for f in ["Water (43), Poison (36) and Flying (32) are the most common types.",
          "Ice (514) and Dark (465) have the highest average total stats, but they have only 5 and 2 Pokemon, so the averages are less reliable.",
          "Mewtwo is the strongest Pokemon at 680 total stats.",
          "Chlorophyll is the most shared ability (18 Pokemon).",
          "Dual-type Pokemon average 406 total stats vs. 395 for single-type, a small gap."]:
    d.add_paragraph(f, style="List Bullet")

d.add_heading("2. Data Collection and Cleansing", 1)
d.add_paragraph(
    "Collection (data_collection.py): Python's requests library called /pokemon?limit=200, then /pokemon/{id} for each Pokemon, "
    "and the /type and /ability endpoints. Responses are cached locally and requests are spaced out to be polite to the API. "
    "Output: raw_pokemon.csv (200 rows), raw_pokemon_types.csv (290), raw_pokemon_abilities.csv (523), raw_types.csv (20), raw_abilities.csv (374).")
d.add_paragraph("Cleansing (data_cleansing.py): what was done, and why:")
t = d.add_table(rows=1, cols=3)
t.style = "Table Grid"
for c, h in zip(t.rows[0].cells, ["What", "Why", "How"]):
    c.text = h
for row in [
    ("Flatten nested JSON; pivot six stats into columns", "Tables need flat rows", "Loop over stats/types/abilities lists"),
    ("Convert height and weight units", "dm and hg are not meaningful units", "Divide by 10 to get m and kg"),
    ("Check for missing base_experience", "Avoid nulls in numeric analysis", "Fill with the median (none were missing in the first 200)"),
    ("Standardize names", "Consistent, readable labels", "Replace hyphens, title case"),
    ("Remove unknown, stellar types", "Not real battle types for these Pokemon", "Filter list: 20 → 18 types"),
    ("Keep only used abilities", "Table should match collected data", "Filter to ids in pokemon_abilities: 374 → 122"),
    ("Replace names with IDs in link tables", "Needed for foreign keys / 3NF", "Merge on lookup tables"),
    ("Remove duplicates", "Avoid duplicate keys", "drop_duplicates on key columns"),
]:
    cells = t.add_row().cells
    for c, v in zip(cells, row):
        c.text = v
d.add_paragraph("Row counts before and after: pokemon 200 → 200; pokemon_types 290 → 290; pokemon_abilities 523 → 523; types 20 → 18; abilities 374 → 122. Raw and cleaned CSVs are in the data folder.")

d.add_heading("3. Data Loading", 1)
d.add_paragraph(
    "Database design (SQLite, pokemon.db) has five tables in Third Normal Form. Every non-key column depends only on its table's "
    "key. Types and abilities are stored once in their own tables, and the many-to-many relationships (Pokemon-type and "
    "Pokemon-ability) are resolved with junction tables, so there are no repeating groups or redundant data.")
t = d.add_table(rows=1, cols=3)
t.style = "Table Grid"
for c, h in zip(t.rows[0].cells, ["Table", "Columns", "Rows"]):
    c.text = h
for row in [
    ("pokemon", "pokemon_id (PK), name, height_m, weight_kg, base_experience, hp, attack, defense, sp_attack, sp_defense, speed", "200"),
    ("types", "type_id (PK), type_name", "18"),
    ("abilities", "ability_id (PK), ability_name", "122"),
    ("pokemon_types", "pokemon_id (FK), type_id (FK), slot; PK (pokemon_id, type_id)", "290"),
    ("pokemon_abilities", "pokemon_id (FK), ability_id (FK), is_hidden; PK (pokemon_id, ability_id)", "523"),
]:
    cells = t.add_row().cells
    for c, v in zip(cells, row):
        c.text = v
d.add_paragraph(
    "Note: the types table has 18 rows because PokeAPI provides only 18 unique battle types, which the project requirements allow. "
    "data_loading.py creates the tables with foreign key constraints and loads the cleaned CSVs with pandas.")

d.add_heading("4. Data Analysis", 1)
d.add_paragraph("data_analysis.py answers five business questions with SQL (joins, GROUP BY, aggregates, subquery):")
for i, (q, _, _) in enumerate(QS):
    d.add_paragraph(f"Q{i+1}. {q}", style="List Number")

d.add_heading("5. Data Visualization", 1)
d.add_paragraph("data_visualization.py creates one bar chart per question using matplotlib.")
for i, (q, img, finding) in enumerate(QS):
    d.add_heading(f"Q{i+1}: {q}", 3)
    d.add_picture(str(CH / img), width=DI(5.8))
    d.add_paragraph(finding)
d.save(ROOT / "MIS330_Group2_Report.docx")
print("done")
