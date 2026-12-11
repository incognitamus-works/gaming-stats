"""Extract every table block from Statistike-1.xlsx into site/data.js.

Each sheet is hand-laid-out with several tables side by side. We detect
rectangular "blocks" as connected regions of non-empty cells (merged ranges
count as filled), then split each block into title / header / body rows.

Run:  python tools/extract.py
"""
import datetime as dt
import json
import os
import re
import sys

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "Statistike-1.xlsx")
OUT = os.path.join(ROOT, "site", "data.js")

CATEGORIES = [
    ("Haxball", ["Team Haxball 2014", "Team Haxball 2015", "Team Haxball 2016", "Haxball",
                 "Turniri Haxball", "Team Haxball 2019", "TEAM HAXBALL 20-21"]),
    ("FIFA", ["FIFA 11 LS", "FIFA 11 TS", "FIFA 16", "FIFA 17 OLD", "FIFA 17 LS",
              "FIFA 17 REMAKE", "FIFA 17"]),
    ("PES", ["Pro Evolution Soccer", "PES 16 LS", "PES 16 TS"]),
    ("Shooters", ["COD 2", "CSGO TL", "CSGO 1v1L"]),
    ("Rocket League", ["RL2V2"]),
    ("Survival", ["Infestation"]),
]
SCORE_RE = re.compile(r"^\s*(\d+)\s*-/-\s*(\d+)\s*$")


def clean(v):
    """Normalise a cell value into JSON-friendly form."""
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return {"d": v.strftime("%Y-%m-%d")}
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        if v != v:  # NaN
            return None
        if v.is_integer():
            return int(v)
        return round(v, 3)
    if isinstance(v, int):
        return v
    s = str(v).strip()
    if not s:
        return None
    if s.startswith("#DIV/0") or s in ("#N/A", "#VALUE!", "#REF!"):
        return "—"
    m = SCORE_RE.match(s)
    if m:
        return {"s": [int(m.group(1)), int(m.group(2))]}
    s = s.replace("-/-", " – ")
    return s


def is_text(v):
    return isinstance(v, str) and v != "—"


def find_blocks(ws):
    filled = {}
    for row in ws.iter_rows():
        for c in row:
            v = clean(c.value)
            if v is not None:
                filled[(c.row, c.column)] = v
    occupied = set(filled)
    for rng in ws.merged_cells.ranges:
        if (rng.min_row, rng.min_col) in filled:
            for r in range(rng.min_row, rng.max_row + 1):
                for col in range(rng.min_col, rng.max_col + 1):
                    occupied.add((r, col))
    seen, blocks = set(), []
    for start in sorted(occupied):
        if start in seen:
            continue
        stack, comp = [start], []
        seen.add(start)
        while stack:
            r, c = stack.pop()
            comp.append((r, c))
            for nb in ((r + 1, c), (r - 1, c), (r, c + 1), (r, c - 1)):
                if nb in occupied and nb not in seen:
                    seen.add(nb)
                    stack.append(nb)
        rows = [p[0] for p in comp]
        cols = [p[1] for p in comp]
        blocks.append((min(rows), min(cols), max(rows), max(cols)))
    return filled, blocks


def build_table(filled, box):
    r0, c0, r1, c1 = box
    grid = [[filled.get((r, c)) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]
    # drop columns that are empty in every row (merged-span padding)
    keep = [j for j in range(c1 - c0 + 1) if any(row[j] is not None for row in grid)]
    grid = [[row[j] for j in keep] for row in grid]
    grid = [row for row in grid if any(v is not None for v in row)]
    width = len(keep)
    if not grid:
        return None

    titles = []
    # leading rows with a single text cell (in a wider block) are titles
    while grid and width > 1:
        vals = [v for v in grid[0] if v is not None]
        if len(vals) == 1 and is_text(vals[0]) and len(grid) > 1:
            titles.append(vals[0])
            grid.pop(0)
        else:
            break

    def header_like(row):
        vals = [v for v in row if v is not None]
        if not vals or len(vals) < max(2, width * 0.5):
            return False
        nontext = [i for i, v in enumerate(row) if v is not None and not is_text(v)]
        # allow a leading year / label number ("2015 | GS | GT ...")
        return not nontext or (nontext == [next(i for i, v in enumerate(row) if v is not None)] and len(vals) >= 3)

    def to_header(row):
        return [fmt(v) if v is not None else "" for v in row]

    header, group = None, None
    if len(grid) > 2 and all(v is None or is_text(v) for v in grid[0]) and not header_like(grid[0])             and header_like(grid[1]):
        group = to_header(grid[0])
        grid.pop(0)
    if grid and header_like(grid[0]):
        if len(grid) == 1:
            return None  # empty template: header without data
        header = to_header(grid[0])
        grid.pop(0)

    rows = []
    for row in grid:
        vals = [v for v in row if v is not None]
        if header and to_header(row) == header:
            continue  # repeated header inside a log
        if width >= 3 and len(vals) == 1 and is_text(vals[0]):
            rows.append({"section": vals[0]})
            continue
        rows.append(row)

    # a lone value with no header: keep as a note
    if width == 1 and not header:
        flat = [r[0] for r in rows if isinstance(r, list)]
        note = " · ".join(str(v) if not isinstance(v, dict) else fmt(v) for v in titles + flat)
        return {"note": note}

    if header is None:
        header = [""] * width

    # fill-down blank date cells in date columns (logs list the date once)
    for j in range(width):
        data = [r[j] for r in rows if isinstance(r, list) and r[j] is not None]
        if data and sum(isinstance(v, dict) and "d" in v for v in data) >= 0.6 * len(data) and len(data) >= 3:
            last = None
            for r in rows:
                if not isinstance(r, list):
                    continue
                if r[j] is None and last is not None and any(v is not None for k, v in enumerate(r) if k != j):
                    r[j] = dict(last, f=1)
                elif isinstance(r[j], dict) and "d" in r[j]:
                    last = {"d": r[j]["d"]}
    body = [r for r in rows if isinstance(r, list)]
    if not any(v not in (None, 0, "—") for r in body for v in r):
        return None  # template with no recorded data
    return {"title": " · ".join(fmt(t) for t in titles) or None, "group": group, "columns": header, "rows": rows}


def fmt(v):
    if isinstance(v, dict) and "d" in v:
        return v["d"]
    if isinstance(v, dict) and "s" in v:
        return f"{v['s'][0]} – {v['s'][1]}"
    return str(v)


# Infestation legend (from the sheet): • ubijen, △ ubio nas, □ vidjeli ga, x netačan nik, v snaga
STRENGTH = {"L": "Weak", "S": "Medium", "J": "Strong", "OP": "Overpowered"}


def decode_infestation(tables):
    """Replace the symbol columns of the encounter log with plain-language columns."""
    out = []
    for t in tables:
        if t.get("title") == "LEGEND":
            continue  # its meaning is now built into the log columns
        cols = t["columns"]
        if t.get("group") and t["group"][:2] == ["CLAN", "PLAYERS"]:
            # the first clan row was mistaken for a header: put it back as data
            first = [int(c) if c.isdigit() else (c or None) for c in cols]
            n = len(cols)
            out.append(dict(t, group=None, title="Clans",
                            columns=["CLAN"] + [f"MEMBER {i}" for i in range(1, n)], rows=[first] + t["rows"]))
            continue
        if cols == ["x", "RANKS"]:
            out.append(dict(t, title="Encounters by rank", columns=["COUNT", "RANK"]))
            continue
        if cols[:2] != ["DATE", "PLAYER"] or "•" not in cols:
            out.append(t)
            continue
        ix = {c: i for i, c in enumerate(cols)}
        new_rows = []
        for r in t["rows"]:
            if not isinstance(r, list):
                new_rows.append(r)
                continue
            g = lambda c: r[ix[c]] if c in ix else None
            killed, killed_us, spotted = g("•") is not None, g("△") is not None, g("□") is not None
            if killed and killed_us:
                outcome = "Traded kills"
            elif killed:
                outcome = "Killed by us"
            elif killed_us:
                outcome = "Killed us"
            elif spotted:
                outcome = "Spotted"
            else:
                outcome = None
            s = g("v")
            strength = STRENGTH.get(str(s).strip().upper(), s) if s is not None else None
            nick = "Uncertain" if g("x") is not None else None
            new_rows.append([g("DATE"), g("PLAYER"), outcome, strength, g("LKP"), g("LKR"), nick])
        t = dict(t, columns=["DATE", "PLAYER", "OUTCOME", "STRENGTH", "LAST KNOWN POSITION", "LAST KNOWN RANK", "NICKNAME"],
                 rows=new_rows, title="Encounter log")
        out.append(t)
    return out


SOCCER = {"Haxball", "FIFA", "PES"}
SEASON_TITLE = re.compile(r"#\s*(\d+)\s*(LIGA|SEZONA)", re.I)
SEASON_PICKS = re.compile(r"^(?:(\d+)\s*#\s*(?:LIGA|SEZ)|#\s*(\d+)\s*SEZ)", re.I)
SEASON_MARK = re.compile(r"#\s*(\d+)\s*SEZ", re.I)


def is_zeroish(v):
    return v is None or v == 0 or v in ("x", "—", "")


def soccer_postprocess(tables, notes):
    """Clean-ups and grouping hints for the soccer sheets (Haxball, FIFA, PES)."""
    out = []
    for t in tables:
        g = t.get("group") or []
        labels = [(i, x.strip().lower()) for i, x in enumerate(g) if x]
        # "Utakmice | Tabela" blocks hold two tables side by side: split them
        if len(labels) == 2 and labels[0][1] == "utakmice" and labels[1][1] == "tabela":
            k = labels[1][0]
            for part, lo, hi in (("Matches", 0, k), ("Standings", k, len(t["columns"]))):
                rows = []
                for r in t["rows"]:
                    if isinstance(r, list):
                        rr = r[lo:hi]
                        if any(v is not None for v in rr):
                            rows.append(rr)
                    else:
                        rows.append(r)
                b = t["box"]
                out.append(dict(t, group=None, columns=t["columns"][lo:hi], rows=rows, title=f"{t['title']} — {part}",
                                tournament=t["title"], part=part, box=[b[0], b[1] + lo, b[2], b[1] + hi - 1]))
            continue
        # a sparse "#1 SEZONA" marker column becomes season headings inside the log
        for j, col in enumerate(t["columns"]):
            vals = [r[j] for r in t["rows"] if isinstance(r, list) and r[j] is not None]
            if col in ("", "SEZ") and vals and all(isinstance(v, str) and (SEASON_MARK.search(v) or v == "SEZ") for v in vals)                     and len(t["rows"]) > 10:
                rows = []
                for r in t["rows"]:
                    if isinstance(r, list) and isinstance(r[j], str) and SEASON_MARK.search(r[j]):
                        rows.append({"section": f"Season {SEASON_MARK.search(r[j]).group(1)}"})
                    if isinstance(r, list) and r[j] == "SEZ" and all(v is None for k, v in enumerate(r) if k != j):
                        continue
                    rows.append(r[:j] + r[j + 1:] if isinstance(r, list) else r)
                t = dict(t, columns=t["columns"][:j] + t["columns"][j + 1:], rows=rows,
                         group=(g[:j] + g[j + 1:]) if g else g, seasons=True)
                break
        if t["columns"] and t["columns"][0] == "GAME":
            # "#9 SEZONA" headings -> "Season 9"; a lone "A v B" line is an unplayed game, not a heading
            fixed = []
            for r in t["rows"]:
                if isinstance(r, dict) and SEASON_MARK.search(r["section"]):
                    fixed.append({"section": f"Season {SEASON_MARK.search(r['section']).group(1)}"})
                elif isinstance(r, dict) and " v " in r["section"]:
                    fixed.append([r["section"]] + [None] * (len(t["columns"]) - 1))
                else:
                    fixed.append(r)
            t = dict(t, rows=fixed)
        out.append(t)

    # --- classify every table into a section of the page ---
    for t in out:
        cols = [c.strip().upper() for c in t["columns"]]
        first = cols[0] if cols else ""
        title = (t.get("title") or "").upper()
        body = [r for r in t["rows"] if isinstance(r, list)]
        keep = [j for j, c in enumerate(cols) if j > 0 and c not in ("POSITION", "POS", "POZICIJA")]
        t["empty"] = bool(keep) and all(is_zeroish(r[j]) for r in body for j in keep) and not t.get("tournament")
        m = SEASON_TITLE.search(title)
        mp = SEASON_PICKS.search(first)
        if t.get("tournament"):
            t["section"] = "tournament"
        elif m:
            t["section"], t["season"], t["role"] = "season", int(m.group(1)), "table"
        elif mp:
            t["section"], t["season"], t["role"] = "season", int(mp.group(1) or mp.group(2)), "picks"
        elif first in ("DATE", "DATUM", "GT", "GAME") or "WINNER" in cols and len(body) > 12 and first not in ("TIM #1", "KUP"):
            t["section"] = "results"
        elif first == "KUP" and "ZLATO" in cols:
            t["section"] = "medals"
        elif first == "KUP" or title == "KUP":
            t["section"] = "cup"
        elif first == "TIM #1":
            t["section"] = "fixtures"
        elif "W" in cols and "L" in cols and ("GS" in cols or "ELO" in cols):
            # per-season tables are spelled "Name"; the overall table "NAME"
            t["section"] = "league" if t["columns"][0].strip() == "Name" else "standings"
        elif any(c in cols for c in ("ZLATO", "POENI")) or any((x or "").upper() == "ZLATO" for x in (t.get("group") or [])) \
                or "POZICIJA" in cols or "RAZLIKA" in cols:
            t["section"] = "medals"
        elif title.startswith("MAN OF THE") or any(c in cols for c in ("GOALS", "GOL", "G", "IGRAČ", "PLAYER", "ASSISTS")) \
                or first in ("NAME", "IGRAČ", "TIM") or title == "OSTALI IGRAČI" or "SEZONA" == first:
            t["section"] = "players"
        else:
            t["section"] = "other"

    # fixtures / cups sitting under a "#n LIGA" table belong to that season
    anchors = [t for t in out if t.get("section") == "season" and t.get("role") == "table"]
    for t in out:
        if t["section"] not in ("fixtures", "cup") or not anchors:
            continue
        r0, c0, r1, c1 = t["box"]
        best = None
        for a in anchors:
            ar0, ac0, ar1, ac1 = a["box"]
            if ar0 < r0 and min(c1, ac1) >= max(c0, ac0) and (best is None or a["box"][0] > best["box"][0]):
                best = a
        if best:
            t["season"], t["role"] = best["season"], "cup" if t["section"] == "cup" else "fixtures"
            t["section"] = "season"

    # small untitled tables right under a tournament's match list are its final
    parts = [t for t in out if t.get("part") == "Matches"]
    for t in out:
        if t["section"] == "other" and parts and len(t["columns"]) == 3:
            r0, c0 = t["box"][0], t["box"][1]
            above = [p for p in parts if p["box"][1] == c0 and p["box"][0] < r0]
            if above:
                p = max(above, key=lambda x: x["box"][0])
                t.update(section="tournament", tournament=p["tournament"], part="Final",
                         title=f"{p['tournament']} — Final", columns=["Igrač #1", "Igrač #2", "Rezultat"])
    # a players table continued after a blank row: merge the continuation back in
    merged = []
    for t in out:
        prev = merged[-1] if merged else None
        cand = [m for m in merged if m["section"] == "players" and m["box"][1] == t["box"][1]
                and m["box"][3] == t["box"][3] and len(m["columns"]) == len(t["columns"])]
        if t["section"] == "other" and not any(t["columns"]) and cand and 0 < t["box"][0] - cand[-1]["box"][2] <= 3:
            cand[-1]["rows"] = cand[-1]["rows"] + t["rows"]
            cand[-1]["box"][2] = t["box"][2]
            continue
        merged.append(t)
    out = merged

    clean = []
    for n in notes:
        if "•••" in n or re.fullmatch(r"[A-ZČĆŽŠĐ ]{2,12}", n.strip()):
            continue
        if n.startswith("LNS · "):
            n = "Top scorers (LNS): " + n[len("LNS · "):]
        clean.append(n)
    return out, clean


RL_PLAYERS = {"DŽ": "Džano", "A": "Ajdin", "B": "Benjo", "M": "Mirza"}
RL_TEAMS = {"NGO": ["Džano", "Ajdin"], "ABIH": ["Benjo", "Mirza"]}


def rl_extract(ws):
    """Rocket League 2v2: sessions (#n, MVP), every match with overtime flag and per-player goals/assists/saves."""
    def score(v):
        m = re.match(r"^\s*(\d+)\s*(\((\d+)\))?\s*$", str(v))
        return (int(m.group(1)), bool(m.group(2))) if m else (None, False)
    sessions, cur = [], None
    for r in range(3, ws.max_row + 1):
        h, d, j, k, w, m = (ws[f"{c}{r}"].value for c in "HIJKLM")
        if isinstance(h, str) and h.strip().startswith("#"):
            cur = {"n": int(re.sub(r"\D", "", h)), "mvp": str(ws[f"O{r}"].value or "").strip().title(), "matches": []}
            sessions.append(cur)
        if cur is None or not hasattr(d, "year"):
            continue
        if isinstance(w, str) and re.match(r"^B[RO]U:", w):
            gr = re.search(r"GR:\s*(\w+)?\+?(\d+)?", str(m or ""))
            cur["sheet_summary"] = {"ngo": j, "abih": k, "matches": int(re.sub(r"\D", "", w) or 0), "text": m}
            continue
        if not (isinstance(m, str) and m.startswith("DŽ")):
            continue
        (a, ota), (b, otb) = score(j), score(k)
        if a is None or b is None:
            continue
        pl = {RL_PLAYERS[c]: [int(g), int(x), int(y)] for c, g, x, y in re.findall(r"(DŽ|A|B|M)\s*:\s*(\d+)\D(\d+)\D(\d+)", m)}
        cur["matches"].append({"d": d.date().isoformat(), "s": [a + ota, b + otb], "ot": bool(ota or otb),
                               "w": str(w).strip().upper(), "p": pl, "ref": f"I{r}:M{r}"})
    def block(r0, r1):
        return [[ws.cell(r, c).value for c in range(2, 7)] for r in range(r0, r1 + 1)]
    return {
        "teams": RL_TEAMS,
        "sessions": sessions,
        "sheet": {"teams": block(2, 4), "players": block(7, 11), "team_totals": block(13, 16), "goal_dist": block(19, 23),
                  "total_matches": ws["E24"].value},
    }


def main():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    cat_of = {s: c for c, names in CATEGORIES for s in names}
    sheets = []
    for idx, ws in enumerate(wb.worksheets):
        filled, boxes = find_blocks(ws)
        boxes.sort(key=lambda b: (b[0], b[1]))
        tables, notes, seen = [], [], set()
        for b in boxes:
            t = build_table(filled, b)
            if not t:
                continue
            if "note" in t:
                notes.append(t["note"])
                continue
            body = [r for r in t["rows"] if isinstance(r, list)]
            if not body:
                if t.get("title"):
                    notes.append(t["title"] + (": " + " · ".join(c for c in t["columns"] if c) if any(t["columns"]) else ""))
                elif any(t["columns"]):
                    notes.append(" · ".join(c for c in t["columns"] if c))
                continue
            # tiny 1-2 cell blocks become notes
            cells = sum(v is not None for r in body for v in r)
            if cells <= 2 and len(t["columns"]) <= 2 and not any(t["columns"]):
                notes.append(" · ".join(fmt(v) for r in body for v in r if v is not None))
                continue
            key = json.dumps([t["title"], t["columns"], t["rows"]], ensure_ascii=False)
            if key in seen:
                continue  # identical copy (e.g. repeated legend boxes)
            seen.add(key)
            t["box"] = list(b)
            t["ref"] = f"{openpyxl.utils.get_column_letter(b[1])}{b[0]}:{openpyxl.utils.get_column_letter(b[3])}{b[2]}"
            tables.append(t)
        if ws.title == "Infestation":
            tables = decode_infestation(tables)
        if cat_of.get(ws.title) in SOCCER:
            tables, notes = soccer_postprocess(tables, notes)
        extra = {}
        if ws.title.strip().upper() == "RL2V2":
            extra["rl"] = rl_extract(ws)
        sheets.append({
            **extra,
            "id": re.sub(r"[^a-z0-9]+", "-", ws.title.lower()).strip("-"),
            "name": ws.title,
            "category": cat_of.get(ws.title, "Other"),
            "order": idx,
            "tables": tables,
            "notes": list(dict.fromkeys(n for n in notes if len(n) > 2)),
        })
        print(f"{ws.title:24s} tables={len(tables):3d} notes={len(notes)}", file=sys.stderr)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    payload = {"generated": dt.date.today().isoformat(), "source": os.path.basename(SRC),
               "categories": [c for c, _ in CATEGORIES], "sheets": sheets}
    with open(OUT, "w", encoding="utf-8") as f:
        f.write("window.STATS = ")
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
        f.write(";\n")
    print("wrote", OUT, os.path.getsize(OUT), "bytes", file=sys.stderr)


if __name__ == "__main__":
    main()
