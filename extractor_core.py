import re
from datetime import datetime
from io import BytesIO

import openpyxl
import pandas as pd

# ==========================
# CONFIG
# ==========================
# How much each measure counts in the overall ranking score (they are relative, any numbers work;
# you can also change them later inside the Excel sheet "Operator_Ranking").
RANK_WEIGHTS = {"Attendance": 25, "Weight": 30, "Rollers": 15, "Multi_Machine": 15, "Day_And_Night": 15}
MIN_DAYS_FOR_RELIABLE_RANK = 10

SKIP_SUNDAYS = True   # set to False if you ever want Sunday data included (can also be passed per call)

# Fallback column layout, relative to the block's "Sr.No" column (offset 0).
# Only used if a block's header row can't be read.
FALLBACK = {
    "Day":   dict(operator=2, roller=4,  weight=5,  quantity=6,  roller100=7,    remarks=8),
    "Night": dict(operator=10, roller=14, weight=15, quantity=16, roller100=None, remarks=17),
}


# ==========================
# HELPERS
# ==========================
def split_operators(op_value):
    if op_value is None:
        return ["NO NAME"]
    ops = [o.strip() for o in str(op_value).replace("+", ",").split(",") if o.strip()]
    return ops or ["NO NAME"]


def extract_date(value):
    """Reads 'DATE :17.11.2026' and also typos like 'DATE :28..11.2026' or '28-11-2026'."""
    try:
        if isinstance(value, datetime):
            return value.date()
        text = str(value).split(":", 1)[-1]
        m = re.search(r"(\d{1,2})\D+(\d{1,2})\D+(\d{4})", text)
        if not m:
            return None
        return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))).date()
    except Exception:
        return None


def norm(value):
    """Upper-case, collapse spaces - used to compare header texts."""
    return re.sub(r"\s+", " ", str(value)).strip().upper() if value is not None else ""


def normalise_machine(value, machines):
    """'sg 1', 'SG1', ' SG-1 ' -> 'SG-1'. None if it is not one of the wanted machines."""
    if value is None:
        return None
    m = re.match(r"^([A-Z]+)[\s\-_.]*(\d+)$", str(value).strip().upper())
    if not m:
        return None
    name = f"{m.group(1)}-{m.group(2)}"
    return name if name in machines else None


def clean_text(value):
    """None -> '' ; 32217.0 -> '32217' ; everything else -> stripped string."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def to_num(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def cell(sheet, row, col):
    return sheet.cell(row=row, column=col).value if col else None


# ==========================
# BLOCK DETECTION
# ==========================
def find_blocks(sheet):
    """
    A 'block' is one day's report. Blocks can sit one under another (main column)
    AND side by side (Sundays are placed to the right), and the column layout
    can differ from month to month. So for every 'DATE :dd.mm.yyyy' cell we read
    that block's own header rows to find its columns.
    """
    blocks = []
    for row in sheet.iter_rows():
        for c in row:
            v = c.value
            if not (isinstance(v, str) and re.match(r"^\s*DATE\s*:", v, re.I)):
                continue
            block_date = extract_date(v)
            r, col = c.row, c.column

            # "Sr.No" header cell: row below the date, nearest one to the left of the date
            sr_cols = [cc for cc in range(1, col + 1)
                       if norm(sheet.cell(row=r + 1, column=cc).value).startswith("SR")]
            if not sr_cols:
                continue
            base = max(sr_cols)

            # header row containing OPERATOR NAME / ROLLER SIZE / WEIGHT ...
            colmap, header_row = None, r + 2
            for hr in range(r + 1, r + 5):
                labels = {}
                for cc in range(base, col + 1):
                    t = norm(sheet.cell(row=hr, column=cc).value)
                    if t:
                        labels.setdefault(t, []).append(cc)
                if "OPERATOR NAME" in labels and "ROLLER SIZE" in labels:
                    header_row = hr
                    r100 = [cc for t, cs in labels.items() if "100 ROLLER" in t for cc in cs]

                    def pick(label, idx):
                        cs = labels.get(label, [])
                        return cs[idx] if len(cs) > idx else None

                    colmap = {
                        "Day": dict(operator=pick("OPERATOR NAME", 0), roller=pick("ROLLER SIZE", 0),
                                    weight=pick("WEIGHT", 0), quantity=pick("QUANTITY", 0),
                                    roller100=r100[0] if r100 else None, remarks=pick("REMARKS", 0)),
                        "Night": dict(operator=pick("OPERATOR NAME", 1), roller=pick("ROLLER SIZE", 1),
                                      weight=pick("WEIGHT", 1), quantity=pick("QUANTITY", 1),
                                      roller100=None, remarks=pick("REMARKS", 1)),
                    }
                    break

            if colmap is None or any(
                colmap[s][k] is None for s in colmap for k in ("operator", "roller", "weight", "quantity")
            ):
                print(f"  ! {sheet.title} row {r}: header not readable, using fallback layout")
                colmap = {s: {k: (base + o if o is not None else None) for k, o in d.items()}
                          for s, d in FALLBACK.items()}

            blocks.append(dict(date=block_date, row=r, base=base,
                               machine_col=base + 1, header_row=header_row, cols=colmap))

    # a block ends where the next block *in the same column group* starts
    for b in blocks:
        below = [x["row"] for x in blocks if x["base"] == b["base"] and x["row"] > b["row"]]
        b["end"] = (min(below) - 1) if below else sheet.max_row
    return blocks


# ==========================
# ONE MACHINE, ONE DATE
# ==========================
def build_records(sheet, sheet_name, block, machine, row_list):
    """
    Each grinding machine uses 2 rows (main row + second roller-size row).
    Operator names are only on the main row, so the second row inherits them.
    """
    records = []
    main_row = row_list[0]

    for shift in ("Day", "Night"):
        cols = block["cols"][shift]
        operators = split_operators(cell(sheet, main_row, cols["operator"]))

        for row in row_list:
            is_main = row == main_row
            weight = to_num(cell(sheet, row, cols["weight"]))
            quantity = to_num(cell(sheet, row, cols["quantity"]))

            # always keep the main row; keep the second row only if it produced something
            if not is_main and weight == 0 and quantity == 0:
                continue

            roller100 = cell(sheet, row, cols["roller100"])
            if isinstance(roller100, str) and not roller100.strip():
                roller100 = None

            for op in operators:
                records.append({
                    "Sheet": sheet_name,
                    "Date": block["date"],
                    "Machine": machine,
                    "Shift": shift,
                    "Operator": op,
                    "RollerSize": clean_text(cell(sheet, row, cols["roller"])),
                    "Weight": weight,
                    "Quantity": quantity,
                    "Roller100_Actual/Std_Weight": roller100 if roller100 is not None else "",
                    "Remarks": clean_text(cell(sheet, row, cols["remarks"])),
                    "Row_Type": "Main" if is_main else "Second",
                    "Operator_Count": len(operators),
                })
    return records


# ==========================
# OPERATOR NAME CLEAN-UP + SUMMARIES
# ==========================
from collections import Counter, defaultdict
from difflib import SequenceMatcher

# Optional manual overrides. Put a spelling (any case) on the left and the name
# you want it to be counted under on the right, e.g.
#   ALIASES = {"manmohan singh": "M.M Singh"}
ALIASES = {}

IGNORED_OPERATORS = {"NO NAME"}      # entries that are not a real person
SIMILARITY = 0.85                    # how alike two names must be to count as one person


def _phonetic(token):
    """Light spelling normaliser so Kishan/Kisan, Deepak/Dipak, Gaukaran/Gokaran look alike."""
    t = token.lower().replace("w", "v")
    for a, b in (("kh", "k"), ("gh", "g"), ("au", "o"), ("ou", "o"), ("aa", "a"),
                 ("ee", "i"), ("oo", "u"), ("ph", "f")):
        t = t.replace(a, b)
    return re.sub(r"(.)\1+", r"\1", t)          # collapse doubled letters


def _tokens(name):
    name = re.sub(r"\(.*?\)", " ", str(name))    # drop notes like "(Tuntun)"
    name = re.sub(r"[^a-zA-Z\s]", " ", name)      # drop dots, digits, punctuation
    return [_phonetic(t) for t in name.split()]


def _raw_letters(name):
    return re.sub(r"[^a-z]", "", re.sub(r"\(.*?\)", " ", str(name).lower()))


def _swapped_letters(a, b):
    """Same letters in a different order (Bbau/Babu, Kmaeshvar/Kameshvar)."""
    return len(a) >= 5 and a != b and a[0] == b[0] and sorted(a) == sorted(b)


def _missing_first_letter(a, b):
    """One spelling is the other without its first letter (Nil Kansara / Anil Kansara)."""
    if min(len(a), len(b)) < 5 or abs(len(a) - len(b)) != 1:
        return False
    short, long_ = (a, b) if len(a) < len(b) else (b, a)
    return long_[1:] == short


def _ratio(a, b):
    return SequenceMatcher(None, a, b).ratio()


def _same_person(a_tokens, b_tokens):
    """Spelling-level similarity of two full names (spaces ignored)."""
    a, b = "".join(a_tokens), "".join(b_tokens)
    if not a or not b or a[0] != b[0]:
        return False
    return _ratio(a, b) >= SIMILARITY


def _short_name_of(full_tokens, short_tokens):
    """True if a one-word name (Rajendra, Suresh) is the first name of a longer name."""
    return (len(short_tokens) == 1 and len(full_tokens) > 1
            and short_tokens[0][0] == full_tokens[0][0]
            and _ratio(short_tokens[0], full_tokens[0]) >= 0.8)


def _display(raw):
    s = re.sub(r"\s+", " ", str(raw)).strip(" .,-")
    return s.title() if (s.isupper() or s.islower()) else s


def build_operator_map(names_with_counts, aliases=None):
    """
    names_with_counts: {raw_name: rows}.
    Returns {raw_name: (clean_name, type, match_note)}.
    Names containing '/' are two operators on one machine -> kept as separate 'Joint' entries.
    """
    alias = {re.sub(r"\s+", " ", k).strip().lower(): v for k, v in {**ALIASES, **(aliases or {})}.items()}
    singles = {n: c for n, c in names_with_counts.items() if "/" not in n}
    joint = {n: c for n, c in names_with_counts.items() if "/" in n}

    # ---- single operators: cluster similar spellings
    names = list(singles)
    toks = {n: _tokens(n) for n in names}
    raws = {n: _raw_letters(n) for n in names}
    parent = {n: n for n in names}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        parent[find(a)] = find(b)

    for i, a in enumerate(names):
        for b in names[i + 1:]:
            if toks[a] and toks[b] and (_same_person(toks[a], toks[b])
                                        or _swapped_letters(raws[a], raws[b])
                                        or _missing_first_letter(raws[a], raws[b])):
                union(a, b)

    def clusters():
        out = defaultdict(list)
        for n in names:
            out[find(n)].append(n)
        return out

    def size(members):
        return sum(singles[m] for m in members)

    # short names ("Rajendra", "Suresh") join the most frequent matching full name
    short_join = {}
    cl = clusters()
    for root, members in list(cl.items()):
        if any(len(toks[m]) > 1 for m in members):
            continue                                   # already contains a full name
        best, best_size = None, -1
        for root2, members2 in cl.items():
            if root2 == root:
                continue
            if any(_short_name_of(toks[m2], toks[m]) for m in members for m2 in members2 if len(toks[m2]) > 1):
                if size(members2) > best_size:
                    best, best_size = root2, size(members2)
        if best is not None:
            short_join[root] = best
    for root, best in short_join.items():
        union(root, best)

    cl = clusters()
    canonical = {}
    for root, members in cl.items():
        top = max(members, key=lambda m: (singles[m], len(m)))
        canonical[root] = _display(top)

    result = {}
    for n in names:
        key = re.sub(r"\s+", " ", n).strip().lower()
        root = find(n)
        clean = alias.get(key, canonical[root])
        if n.strip() in (clean,) or _display(n) == clean:
            note = "Exact"
        elif any(len(toks[n]) == 1 and len(toks[m]) > 1 for m in cl[root]) and len(toks[n]) == 1:
            note = "Short name"
        else:
            note = "Spelling variant"
        if key in alias:
            note = "Alias"
        result[n] = (clean, "Single", note)

    # ---- joint entries: "A / B" -> own entries, parts resolved to the names above
    def resolve(part):
        t = _tokens(part)
        if not t:
            return _display(part)
        best, best_c = None, -1
        for n in names:
            if toks[n] and (_same_person(t, toks[n]) or _short_name_of(toks[n], t) or _short_name_of(t, toks[n])):
                c = size(cl[find(n)])
                if c > best_c:
                    best, best_c = n, c
        return result[best][0] if best else _display(part)

    joint_names = {}
    for n in joint:
        parts = sorted({resolve(p) for p in n.split("/") if p.strip(" .")}, key=str.lower)
        joint_names[n] = " / ".join(parts) if parts else _display(n)
    for n, clean in joint_names.items():
        # a "/" entry that resolves to one person only is treated as a single entry
        kind = "Joint" if " / " in clean else "Single"
        result[n] = (clean, kind, "Joint entry" if kind == "Joint" else "Spelling variant")
    return result


def build_operator_summaries(df, aliases=None):
    work = df.copy()
    work["Operator"] = work["Operator"].astype(str)
    work = work[~work["Operator"].str.upper().isin(IGNORED_OPERATORS)]
    work = work[work["Operator"].str.contains("[A-Za-z]", regex=True)]          # drops '.' etc.

    counts = work["Operator"].value_counts().to_dict()
    mapping = build_operator_map(counts, aliases)
    work["Operator_Clean"] = work["Operator"].map(lambda n: mapping[n][0])
    work["Operator_Type"] = work["Operator"].map(lambda n: mapping[n][1])

    # if one row names several operators with + or , the output is shared between them
    share = work["Operator_Count"].clip(lower=1)
    work["_w"] = work["Weight"] / share
    work["_q"] = work["Quantity"] / share
    work["RollerSize_Clean"] = (work["RollerSize"].astype(str).str.upper()
                                .str.replace(r"\s+", "", regex=True).replace("", "(blank)"))

    produced = work[(work["_w"] != 0) | (work["_q"] != 0)]
    type_order = {"Single": 0, "Joint": 1}

    totals = (produced.groupby(["Operator_Clean", "Operator_Type"], as_index=False)
              .agg(Total_Weight=("_w", "sum"), Total_Quantity=("_q", "sum")))
    totals["_o"] = totals["Operator_Type"].map(type_order)
    totals = totals.sort_values(["_o", "Operator_Clean"], key=lambda c: c.str.lower() if c.dtype == object else c)
    totals = totals.drop(columns="_o").rename(columns={"Operator_Clean": "Operator", "Operator_Type": "Type"})

    by_roller = (produced.groupby(["Operator_Clean", "Operator_Type", "RollerSize_Clean"], as_index=False)
                 .agg(Total_Weight=("_w", "sum"), Total_Quantity=("_q", "sum")))
    by_roller["_o"] = by_roller["Operator_Type"].map(type_order)
    by_roller = by_roller.sort_values(["_o", "Operator_Clean", "Total_Quantity"],
                                      key=lambda c: c.str.lower() if c.dtype == object else c,
                                      ascending=[True, True, False])
    by_roller = by_roller.drop(columns="_o").rename(
        columns={"Operator_Clean": "Operator", "Operator_Type": "Type", "RollerSize_Clean": "RollerSize"})

    mp = pd.DataFrame([(v[0], v[1], k, counts[k], v[2]) for k, v in mapping.items()],
                      columns=["Operator", "Type", "Spelling_In_Sheet", "Rows", "Match"])
    mp["_o"] = mp["Type"].map(type_order)
    mp = mp.sort_values(["_o", "Operator", "Rows"], key=lambda c: c.str.lower() if c.dtype == object else c,
                        ascending=[True, True, False]).drop(columns="_o")

    for t in (totals, by_roller):
        t["Total_Weight"] = t["Total_Weight"].round(2)
        t["Total_Quantity"] = t["Total_Quantity"].round(2)
    return (totals.reset_index(drop=True), by_roller.reset_index(drop=True),
            mp.reset_index(drop=True), mapping, work)


def _tidy_sheet(ws):
    from openpyxl.styles import Font
    ws.freeze_panes = "A2"
    for c in ws[1]:
        c.font = Font(bold=True)
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 45)


# ==========================
# DATE-WISE VIEW (bonus check) + ONE SHEET PER OPERATOR
# ==========================
HIGHLIGHT_FILL = "FFF2CC"      # light yellow  - operator ran 2+ machines on that date


def _join_unique(values):
    seen, out = set(), []
    for v in values:
        if v not in seen:
            seen.add(v)
            out.append(v)
    return ", ".join(out)


FILL_MULTI = "FFF2CC"        # yellow  - 2+ machines on the date
FILL_DAYNIGHT = "E2EFDA"     # green   - present in Day and Night shift
FILL_BOTH = "F8CBAD"         # orange  - both of the above
_NUM_WORDS = {2: "two", 3: "three", 4: "four", 5: "five", 6: "six"}


def _date_info(g):
    """g = all rows of ONE operator on ONE date. Returns (machines_run, shifts_present, remark, fill)."""
    produced = g[(g["_w"] != 0) | (g["_q"] != 0)]
    n_machines = produced["Machine"].nunique()
    shifts = set(g["Shift"])
    both = {"Day", "Night"} <= shifts
    shifts_txt = "Day + Night" if both else (next(iter(shifts)) if shifts else "")
    notes = []
    if n_machines >= 2:
        notes.append(f"Ran {_NUM_WORDS.get(n_machines, n_machines)} machines")
    if both:
        notes.append("Did Day and Night in the factory")
    fill = FILL_BOTH if (n_machines >= 2 and both) else FILL_MULTI if n_machines >= 2 else FILL_DAYNIGHT if both else None
    return n_machines, shifts_txt, " | ".join(notes), fill


def build_daily_summary(work, machines):
    """One row per operator per date (dates with some output)."""
    MACHINE_ORDER = {m: i for i, m in enumerate(machines)}
    named = work.copy()
    named["_m"] = named["Machine"].map(MACHINE_ORDER)
    named["_s"] = named["Shift"].map({"Day": 0, "Night": 1})
    named = named.sort_values(["Operator_Clean", "Date", "_s", "_m"])

    rows = []
    for (op, typ, date), g in named.groupby(["Operator_Clean", "Operator_Type", "Date"], sort=False):
        produced = g[(g["_w"] != 0) | (g["_q"] != 0)]
        if produced.empty:
            continue
        n_mach, shifts_txt, remark, _ = _date_info(g)
        rows.append({
            "Operator": op,
            "Type": typ,
            "Date": date,
            "Machine_Count": n_mach,
            "Machines": _join_unique(produced["Machine"]),
            "Machine_Shift_Details": _join_unique(f"{m} ({sh})" for m, sh in zip(produced["Machine"], produced["Shift"])),
            "Shifts_Present": shifts_txt,
            "RollerSizes": _join_unique(produced["RollerSize_Clean"]),
            "Total_Weight": round(produced["_w"].sum(), 2),
            "Total_Quantity": round(produced["_q"].sum(), 2),
            "Bonus_Remark": remark if typ == "Single" else "",
        })
    daily = pd.DataFrame(rows)
    daily["_o"] = daily["Type"].map({"Single": 0, "Joint": 1})
    daily["_n"] = daily["Operator"].str.lower()
    daily = daily.sort_values(["_o", "_n", "Date"]).drop(columns=["_o", "_n"])
    return daily.reset_index(drop=True)


def _row_fill(machine_count, shifts_present):
    both = shifts_present == "Day + Night"
    if machine_count >= 2 and both:
        return FILL_BOTH
    if machine_count >= 2:
        return FILL_MULTI
    if both:
        return FILL_DAYNIGHT
    return None


def _write_legend(ws, row, col):
    from openpyxl.styles import Font, PatternFill
    items = [(FILL_MULTI, "Ran 2 or more machines on that date"),
             (FILL_DAYNIGHT, "Did Day and Night in the factory"),
             (FILL_BOTH, "Both: 2+ machines and Day + Night")]
    for i, (color, text) in enumerate(items):
        c = ws.cell(row=row + i, column=col, value=text)
        c.fill = PatternFill("solid", start_color=color, end_color=color)
        c.font = Font(bold=True)


def _fill_row(ws, row, ncols, bold=True, fill=HIGHLIGHT_FILL):
    from openpyxl.styles import Font, PatternFill
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        if bold:
            c.font = Font(bold=True)
        if fill:
            c.fill = PatternFill("solid", start_color=fill, end_color=fill)


def _safe_sheet_name(name, used):
    base = re.sub(r"[\\/*?:\[\]]", "", name).strip()[:31] or "Operator"
    candidate, i = base, 2
    while candidate.lower() in used:
        suffix = f" {i}"
        candidate = base[:31 - len(suffix)] + suffix
        i += 1
    used.add(candidate.lower())
    return candidate


def write_operator_sheets(book, work, used_names, machines):
    """One sheet per single operator: all their rows date-wise + totals at the end."""
    from openpyxl.styles import Font

    MACHINE_ORDER = {m: i for i, m in enumerate(machines)}
    work = work[work["Operator_Type"] == "Single"].copy()
    work["_m"] = work["Machine"].map(MACHINE_ORDER)
    work["_s"] = work["Shift"].map({"Day": 0, "Night": 1})
    work = work.rename(columns={"_w": "W", "_q": "Q"})
    headers = ["Date", "Machine", "Shift", "RollerSize", "Weight", "Quantity",
               "Machines_That_Date", "Shifts_That_Date", "Bonus_Remark", "Remarks", "Spelling_In_Sheet"]
    n = len(headers)

    for op in sorted(work["Operator_Clean"].unique(), key=str.lower):
        g = work[work["Operator_Clean"] == op].sort_values(["Date", "_s", "_m"])
        ws = book.create_sheet(_safe_sheet_name(op, used_names))
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True)

        # per-date info (same rule as the date-wise sheet)
        info = {}
        for date, gd in g.groupby("Date"):
            info[date] = _date_info(gd.rename(columns={"W": "_w", "Q": "_q"}))

        for r in g.itertuples():
            n_mach, shifts_txt, remark, fill = info[r.Date]
            ws.append([r.Date, r.Machine, r.Shift, r.RollerSize_Clean, round(r.W, 2), round(r.Q, 2),
                       n_mach, shifts_txt, remark, r.Remarks, r.Operator])
            ws.cell(row=ws.max_row, column=1).number_format = "DD-MMM-YYYY"
            if fill:
                _fill_row(ws, ws.max_row, n, fill=fill)

        first, last = 2, ws.max_row
        ws.append([])
        ws.append(["", "", "", "TOTAL", f"=SUM(E{first}:E{last})", f"=SUM(F{first}:F{last})"])
        _fill_row(ws, ws.max_row, 6, bold=True, fill="D9E1F2")

        ws.append([])
        ws.append(["", "", "", "ROLLER-WISE TOTAL", "Weight", "Quantity"])
        _fill_row(ws, ws.max_row, 6, bold=True, fill="D9E1F2")
        by = (g[(g["W"] != 0) | (g["Q"] != 0)].groupby("RollerSize_Clean")
              [["W", "Q"]].sum().sort_values("Q", ascending=False))
        for size, row in by.iterrows():
            ws.append(["", "", "", size, round(row["W"], 2), round(row["Q"], 2)])
        ws.append(["", "", "", "GRAND TOTAL", round(by["W"].sum(), 2), round(by["Q"].sum(), 2)])
        _fill_row(ws, ws.max_row, 6, bold=True, fill="D9E1F2")

        ws.append([])
        _write_legend(ws, ws.max_row + 1, 1)
        _tidy_sheet(ws)


# ==========================
# DROP-DOWN LOOKUP SHEET
# ==========================
def write_lookup_sheet(book, work, totals, machines):
    """
    'Operator_Lookup': pick an operator in cell B1 (drop-down) and the sheet shows that
    operator's date-wise data, roller-wise totals and bonus remarks. Everything is
    formula-driven from the helper sheet 'Lookup_Data', so no macros are needed.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation

    MACHINE_ORDER = {m: i for i, m in enumerate(machines)}
    singles = work[work["Operator_Type"] == "Single"].copy()
    singles["_m"] = singles["Machine"].map(MACHINE_ORDER)
    singles["_s"] = singles["Shift"].map({"Day": 0, "Night": 1})
    singles = singles.rename(columns={"_w": "W", "_q": "Q"})
    operators = sorted(singles["Operator_Clean"].unique(), key=str.lower)

    # ---------- helper sheet with the raw rows ----------
    ld = book.create_sheet("Lookup_Data")
    ld.append(["Operator", "Date", "Machine", "Shift", "RollerSize", "Weight", "Quantity",
               "Machines_That_Date", "Shifts_That_Date", "Bonus_Remark", "Remarks", "Key", "",
               "Operator", "RollerSize", "Weight", "Quantity", "Key", "", "Operator list"])
    max_rows = 0
    for op in operators:
        g = singles[singles["Operator_Clean"] == op].sort_values(["Date", "_s", "_m"])
        info = {d: _date_info(gd.rename(columns={"W": "_w", "Q": "_q"})) for d, gd in g.groupby("Date")}
        for i, r in enumerate(g.itertuples(), start=1):
            n_mach, shifts_txt, remark, _ = info[r.Date]
            ld.append([op, r.Date, r.Machine, r.Shift, r.RollerSize_Clean, round(r.W, 2), round(r.Q, 2),
                       n_mach, shifts_txt, remark, r.Remarks or None, f"{op}|{i}"])
            ld.cell(row=ld.max_row, column=2).number_format = "DD-MMM-YYYY"
        max_rows = max(max_rows, len(g))
    last_data = ld.max_row

    max_rollers, row = 0, 2
    for op in operators:
        g = singles[singles["Operator_Clean"] == op]
        by = (g[(g["W"] != 0) | (g["Q"] != 0)].groupby("RollerSize_Clean")[["W", "Q"]].sum()
              .sort_values("Q", ascending=False))
        for i, (size, vals) in enumerate(by.iterrows(), start=1):
            ld.cell(row=row, column=14, value=op)
            ld.cell(row=row, column=15, value=size)
            ld.cell(row=row, column=16, value=round(vals["W"], 2))
            ld.cell(row=row, column=17, value=round(vals["Q"], 2))
            ld.cell(row=row, column=18, value=f"{op}|{i}")
            row += 1
        max_rollers = max(max_rollers, len(by))
    last_roll = row - 1
    for i, op in enumerate(operators, start=2):
        ld.cell(row=i, column=20, value=op)
    last_op = len(operators) + 1
    _tidy_sheet(ld)

    # ---------- the lookup sheet ----------
    ws = book.create_sheet("Operator_Lookup")
    thin = Side(style="thin", color="999999")
    ws["A1"] = "Select operator  >"
    ws["A1"].font = Font(bold=True, size=12)
    ws["B1"] = operators[0]
    ws["B1"].font = Font(bold=True, size=12)
    ws["B1"].fill = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
    ws["B1"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("B1:C1")
    ws["D1"] = "(click the cell and use the drop-down arrow to pick a name)"
    ws["D1"].font = Font(italic=True, color="666666")
    dv = DataValidation(type="list", formula1=f"=Lookup_Data!$T$2:$T${last_op}", allow_blank=False,
                        showErrorMessage=True, errorTitle="Operator", error="Please pick a name from the list.")
    ws.add_data_validation(dv)
    dv.add("B1")

    labels = [("Total Weight", "C"), ("Total Quantity", "D"), ("Days Worked", "E"),
              ("Days with 2+ machines", "F"), ("Days Day + Night", "G")]
    # summary block (labels in row 3, values in row 4)
    for i, (label, col) in enumerate(labels, start=1):
        ws.cell(row=3, column=i, value=label).font = Font(bold=True)
        ws.cell(row=3, column=i).fill = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
        ws.cell(row=3, column=i).alignment = Alignment(horizontal="center", wrap_text=True)
        v = ws.cell(row=4, column=i,
                    value=f'=IFERROR(INDEX(Operator_Totals!${col}:${col},MATCH($B$1,Operator_Totals!$A:$A,0)),0)')
        v.font = Font(bold=True, size=12)
        v.alignment = Alignment(horizontal="center")
        v.number_format = "#,##0"

    header_row = 7
    heads = ["Date", "Machine", "Shift", "RollerSize", "Weight", "Quantity",
             "Machines_That_Date", "Shifts_That_Date", "Bonus_Remark", "Remarks"]
    src_cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
    text_cols = {"C", "D", "E", "I", "J", "K"}
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=header_row, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
    first = header_row + 1
    last = header_row + max_rows + 5
    for r in range(first, last + 1):
        seq = f"ROWS($A${first}:$A{r})"
        match = f'MATCH($B$1&"|"&{seq},Lookup_Data!$L$2:$L${last_data},0)'
        for i, sc in enumerate(src_cols, start=1):
            rng = f"Lookup_Data!${sc}$2:${sc}${last_data}"
            if sc in text_cols:
                f = f'=IFERROR(INDEX({rng},{match})&"","")'
            else:
                f = f'=IFERROR(INDEX({rng},{match}),"")'
            ws.cell(row=r, column=i, value=f)
        ws.cell(row=r, column=1).number_format = "DD-MMM-YYYY"

    # roller-wise totals block (columns L:N)
    for i, h in enumerate(["RollerSize", "Weight", "Quantity"], start=12):
        c = ws.cell(row=header_row, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
    ws.cell(row=header_row - 1, column=12, value="ROLLER-WISE TOTAL").font = Font(bold=True)
    for r in range(first, header_row + max_rollers + 5):
        seq = f"ROWS($L${first}:$L{r})"
        match = f'MATCH($B$1&"|"&{seq},Lookup_Data!$R$2:$R${last_roll},0)'
        ws.cell(row=r, column=12, value=f'=IFERROR(INDEX(Lookup_Data!$O$2:$O${last_roll},{match})&"","")')
        ws.cell(row=r, column=13, value=f'=IFERROR(INDEX(Lookup_Data!$P$2:$P${last_roll},{match}),"")')
        ws.cell(row=r, column=14, value=f'=IFERROR(INDEX(Lookup_Data!$Q$2:$Q${last_roll},{match}),"")')

    # colours (same meaning as the other sheets)
    rng = f"A{first}:J{last}"
    both = f'AND(ISNUMBER(SEARCH("machines",$I{first})),ISNUMBER(SEARCH("Day and Night",$I{first})))'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[both], stopIfTrue=True, font=Font(bold=True),
                                  fill=PatternFill("solid", start_color=FILL_BOTH, end_color=FILL_BOTH)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("machines",$I{first}))'], stopIfTrue=True,
                                  font=Font(bold=True),
                                  fill=PatternFill("solid", start_color=FILL_MULTI, end_color=FILL_MULTI)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("Day and Night",$I{first}))'], stopIfTrue=True,
                                  font=Font(bold=True),
                                  fill=PatternFill("solid", start_color=FILL_DAYNIGHT, end_color=FILL_DAYNIGHT)))
    _write_legend(ws, 3, 12)
    ws.cell(row=2, column=12, value="Colour key").font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJKLMN", [20, 12, 10, 16, 14, 14, 20, 18, 44, 28, 3, 36, 12, 14]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[3].height = 32
    ws.freeze_panes = ws.cell(row=first, column=1)

    book.move_sheet("Operator_Lookup", offset=-(len(book.sheetnames) - 1))
    book.active = 0
    book.calculation.fullCalcOnLoad = True


# ==========================
# OPERATOR RANKING
# ==========================
def build_ranking_inputs(work, totals, all_dates):
    singles = work[work["Operator_Type"] == "Single"]
    present = singles.groupby("Operator_Clean").agg(
        Days_Present=("Date", "nunique"), First_Seen=("Date", "min"), Last_Seen=("Date", "max")).reset_index()
    present = present.rename(columns={"Operator_Clean": "Operator"})
    t = totals[totals["Type"] == "Single"][["Operator", "Total_Weight", "Total_Quantity",
                                            "Multi_Machine_Days", "Day_And_Night_Days"]]
    r = present.merge(t, on="Operator", how="left").fillna(0)
    all_dates = sorted(all_dates)
    r["Attendance_Pct"] = r["Days_Present"] / len(all_dates)
    r["Active_Days"] = [sum(1 for d in all_dates if a <= d <= b) for a, b in zip(r["First_Seen"], r["Last_Seen"])]
    r["Attendance_Active_Pct"] = r["Days_Present"] / r["Active_Days"].clip(lower=1)

    w = RANK_WEIGHTS
    parts = {"Days_Present": w["Attendance"], "Total_Weight": w["Weight"], "Total_Quantity": w["Rollers"],
             "Multi_Machine_Days": w["Multi_Machine"], "Day_And_Night_Days": w["Day_And_Night"]}
    score = 0
    for col, wt in parts.items():
        mx = r[col].max() or 1
        score = score + wt * r[col] / mx
    r["Score"] = 100 * score / sum(parts.values())
    return r.sort_values("Score", ascending=False).reset_index(drop=True), len(all_dates)


def write_ranking_sheet(book, ranking, total_days, all_dates):
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill

    ws = book.create_sheet("Operator_Ranking")
    first_row = 7
    last_row = first_row + len(ranking) - 1
    dates = sorted(all_dates)

    ws["A1"] = "Operator Ranking"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"Based on {total_days} working days ({dates[0]:%d-%b-%Y} to {dates[-1]:%d-%b-%Y}), Sundays excluded. "
                f"Rank 1 = best. Weight shows how much work was processed (heavy rollers are fewer in number).")
    ws["A3"] = "Score weights (edit the yellow cells - Score and ranks update automatically):"
    ws["A3"].font = Font(bold=True)
    ws["B4"] = "Weight given to ->"
    ws["B4"].alignment = Alignment(horizontal="right")
    weight_cells = {"C": RANK_WEIGHTS["Attendance"], "E": RANK_WEIGHTS["Multi_Machine"],
                    "F": RANK_WEIGHTS["Day_And_Night"], "G": RANK_WEIGHTS["Rollers"], "H": RANK_WEIGHTS["Weight"]}
    for col, val in weight_cells.items():
        c = ws[f"{col}4"]
        c.value = val
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")
        c.alignment = Alignment(horizontal="center")

    heads = ["Overall_Rank", "Operator", "Days_Present", "Attendance_%", "Multi_Machine_Days", "Day_And_Night_Days",
             "Total_Rollers", "Total_Weight", "Avg_Weight_Per_Day", "Avg_Rollers_Per_Day", "Score",
             "Rank_Attendance", "Rank_Multi_Machine", "Rank_Day_And_Night", "Rank_Rollers", "Rank_Weight",
             "First_Seen", "Last_Seen", "Attendance_%_Active_Period", "Note"]
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=6, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[6].height = 36

    L = lambda col: f"{col}${first_row}:{col}${last_row}"
    for i, r in enumerate(ranking.itertuples(), start=first_row):
        score = ("=IFERROR(100*(" + "+".join(f"{c}$4*{c}{i}/MAX({L(c)})" for c in "CEFGH")
                 + ")/SUM(C$4,E$4,F$4,G$4,H$4),0)")
        note = "" if r.Days_Present >= MIN_DAYS_FOR_RELIABLE_RANK else f"Only {int(r.Days_Present)} day(s) of data - rank not reliable"
        row = [f"=RANK(K{i},{L('K')})", r.Operator, int(r.Days_Present), r.Attendance_Pct,
               int(r.Multi_Machine_Days), int(r.Day_And_Night_Days), r.Total_Quantity, r.Total_Weight,
               f"=IFERROR(H{i}/C{i},0)", f"=IFERROR(G{i}/C{i},0)", score,
               f"=RANK(C{i},{L('C')})", f"=RANK(E{i},{L('E')})", f"=RANK(F{i},{L('F')})",
               f"=RANK(G{i},{L('G')})", f"=RANK(H{i},{L('H')})",
               r.First_Seen, r.Last_Seen, r.Attendance_Active_Pct, note]
        for j, v in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=v)
        ws.cell(row=i, column=4).number_format = "0.0%"
        ws.cell(row=i, column=19).number_format = "0.0%"
        for j in (7, 8, 9, 10):
            ws.cell(row=i, column=j).number_format = "#,##0"
        ws.cell(row=i, column=11).number_format = "0.0"
        for j in (17, 18):
            ws.cell(row=i, column=j).number_format = "DD-MMM-YYYY"
        ws.cell(row=i, column=1).font = Font(bold=True)
        ws.cell(row=i, column=2).font = Font(bold=True)
        for j in range(1, 17):
            if j not in (2,):
                ws.cell(row=i, column=j).alignment = Alignment(horizontal="center")

    top = f"A{first_row}:T{last_row}"
    for limit, color in ((1, "FFD966"), (2, "D9D9D9"), (3, "F4B183")):
        ws.conditional_formatting.add(top, FormulaRule(formula=[f"$A{first_row}={limit}"], fill=PatternFill(
            "solid", start_color=color, end_color=color)))

    ws.cell(row=last_row + 2, column=1,
            value="Score = weighted average of each measure divided by the best operator's value (best = 100%). "
                  "Attendance_% = days present / all working days; the last '%' column only counts days between the "
                  "operator's first and last appearance.").font = Font(italic=True)
    for col, w in zip("ABCDEFGHIJKLMNOPQRST", [10, 20, 13, 13, 17, 18, 14, 14, 18, 18, 9, 16, 19, 19, 14, 13, 13, 13, 17, 48]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = ws.cell(row=first_row, column=3)
    book.move_sheet("Operator_Ranking", offset=-(len(book.sheetnames) - 2))


# ==========================
# EXTRACTION (any group of machines)
# ==========================
def extract_rows(file, machines, skip_sundays=SKIP_SUNDAYS):
    """
    Reads every sheet / every day-block of the production workbook and returns one row per
    machine, shift, operator (and roller-size row).  `machines` = e.g. ["SG-1", ..., "CLG-2"].
    """
    all_data = []
    wb = openpyxl.load_workbook(file, data_only=True)

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        if sheet.max_row < 10:
            continue

        blocks = find_blocks(sheet)
        dates = sorted({b["date"] for b in blocks if b["date"]})
        print(f"{sheet_name}: {len(blocks)} day-blocks found"
              + (f" ({dates[0]:%d-%b} to {dates[-1]:%d-%b})" if dates else ""))

        for block in blocks:
            if block["date"] is None:
                print(f"  ! {sheet_name} row {block['row']}: date could not be read - check the date cell")
            if skip_sundays and block["date"] and block["date"].weekday() == 6:
                continue
            row = block["header_row"] + 1
            while row <= block["end"]:
                machine = normalise_machine(sheet.cell(row=row, column=block["machine_col"]).value, machines)
                if machine is None:
                    row += 1
                    continue

                rows = [row]
                nxt = row + 1
                if nxt <= block["end"] and not sheet.cell(row=nxt, column=block["machine_col"]).value:
                    # second row only if it has a roller size (avoids picking up the TOTAL row)
                    d, n = block["cols"]["Day"]["roller"], block["cols"]["Night"]["roller"]
                    if clean_text(cell(sheet, nxt, d)) != "" or clean_text(cell(sheet, nxt, n)) != "":
                        rows.append(nxt)

                all_data.extend(build_records(sheet, sheet_name, block, machine, rows))
                row += len(rows)

    if not all_data:
        raise ValueError("No data extracted")

    df = pd.DataFrame(all_data)
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date

    # tidy ordering: date -> machine (in your list order) -> Day before Night
    df["Machine"] = pd.Categorical(df["Machine"], categories=list(machines), ordered=True)
    df["Shift"] = pd.Categorical(df["Shift"], categories=["Day", "Night"], ordered=True)
    df = df.sort_values(["Date", "Machine", "Shift", "Row_Type"], kind="stable").reset_index(drop=True)
    df["Machine"] = df["Machine"].astype(str)
    df["Shift"] = df["Shift"].astype(str)
    return df


# ==========================
# OPERATOR ANALYSIS (names, totals, date-wise, lookup, ranking, one sheet each)
# ==========================
def analyse_operators(df, machines, aliases=None):
    """Works out clean operator names and all the summary tables. Does not write anything."""
    totals, roller_totals, name_map, mapping, work = build_operator_summaries(df, aliases)
    daily = build_daily_summary(work, machines)
    days = daily.groupby(["Operator", "Type"]).agg(
        Days_Worked=("Date", "nunique"),
        Multi_Machine_Days=("Machine_Count", lambda c: int((c >= 2).sum())),
        Day_And_Night_Days=("Shifts_Present", lambda c: int((c == "Day + Night").sum())),
    ).reset_index()
    totals = totals.merge(days, on=["Operator", "Type"], how="left")
    return dict(totals=totals, roller_totals=roller_totals, name_map=name_map, mapping=mapping,
                work=work, daily=daily)


def clean_name_for(analysis, raw_name):
    m = analysis["mapping"]
    return m[raw_name][0] if raw_name in m else ""


def format_date_column(ws, header="Date"):
    cols = {c.value: c.column for c in ws[1]}
    if header in cols:
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=cols[header]).number_format = "DD-MMM-YYYY"


def write_analysis_sheets(writer, df, analysis, machines):
    """
    Adds the operator sheets to a workbook that already holds the caller's own data sheets:
    Operator_Totals, Operator_Roller_Summary (date-wise), Operator_Roller_Totals, Name_Mapping,
    then Operator_Lookup (drop-down), Operator_Ranking and one sheet per operator.
    """
    totals, daily = analysis["totals"], analysis["daily"]
    work = analysis["work"]

    totals.to_excel(writer, sheet_name="Operator_Totals", index=False)
    daily.to_excel(writer, sheet_name="Operator_Roller_Summary", index=False)             # date-wise, 1 row per date
    analysis["roller_totals"].to_excel(writer, sheet_name="Operator_Roller_Totals", index=False)  # all dates together
    analysis["name_map"].to_excel(writer, sheet_name="Name_Mapping", index=False)

    book = writer.book
    for ws in book.worksheets:
        _tidy_sheet(ws)
        format_date_column(ws)

    # date-wise sheet: colour the rows
    ws = book["Operator_Roller_Summary"]
    hdr = {c.value: c.column for c in ws[1]}
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=hdr["Type"]).value == "Single":
            fill = _row_fill(ws.cell(row=r, column=hdr["Machine_Count"]).value,
                             ws.cell(row=r, column=hdr["Shifts_Present"]).value)
            if fill:
                _fill_row(ws, r, ws.max_column, fill=fill)
    _write_legend(ws, 1, ws.max_column + 2)

    write_lookup_sheet(book, work, totals, machines)
    all_dates = [d for d in df["Date"].dropna().unique()]
    ranking, total_days = build_ranking_inputs(work, totals, all_dates)
    write_ranking_sheet(book, ranking, total_days, all_dates)
    write_operator_sheets(book, work, {w.title.lower() for w in book.worksheets}, machines)
