import calendar
import re
from datetime import date, datetime, timedelta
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
    # "No wire" typed in the operator box is a machine note, not a person.
    ops = ["NO NAME" if re.search(r"\bno\s*wire\b", o, re.I) else o for o in ops]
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


def write_operator_sheets(book, work, used_names, machines, monthly=None):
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

        if monthly is not None:
            mm = monthly[(monthly["Operator"] == op) & (monthly["Type"] == "Single")]
            ws.append([])
            ws.append(["", "", "", "MONTH-WISE TOTAL", "Weight", "Quantity", "Days_Present",
                       "Multi_Machine_Days", "Day_And_Night_Days"])
            _fill_row(ws, ws.max_row, 9, bold=True, fill="D9E1F2")
            for r in mm.itertuples():
                ws.append(["", "", "", r.Month, r.Total_Weight, r.Total_Rollers, r.Days_Present,
                           r.Multi_Machine_Days, r.Day_And_Night_Days])

        ws.append([])
        _write_legend(ws, ws.max_row + 1, 1)
        _tidy_sheet(ws)


# ==========================
# MONTHS (the bonus is paid month by month)
# ==========================
ALL_MONTHS = "All months"


def month_of(d):
    return f"{d.year}-{d.month:02d}" if d is not None and not pd.isna(d) else ""


def build_month_info(all_dates):
    """One row per month (plus an 'All months' row first): working days, first/last date, status."""
    dates = [d for d in all_dates if d is not None and not pd.isna(d)]
    rows = []
    for m in sorted({month_of(d) for d in dates}):
        ds = sorted(d for d in dates if month_of(d) == m)
        y, mo = int(m[:4]), int(m[5:])
        last_cal = date(y, mo, calendar.monthrange(y, mo)[1])
        while last_cal.weekday() == 6:                       # last non-Sunday day of the month
            last_cal -= timedelta(days=1)
        complete = (last_cal - ds[-1]).days <= 2
        rows.append({"Month": m, "Working_Days": len(ds), "First_Date": ds[0], "Last_Date": ds[-1],
                     "Status": "Complete" if complete else f"Part month (data up to {ds[-1]:%d-%b})"})
    info = pd.DataFrame(rows)
    if info.empty:
        return info
    all_row = {"Month": ALL_MONTHS, "Working_Days": int(info["Working_Days"].sum()),
               "First_Date": info["First_Date"].min(), "Last_Date": info["Last_Date"].max(),
               "Status": "Complete" if (info["Status"] == "Complete").all() else "Includes a part month"}
    return pd.concat([pd.DataFrame([all_row]), info], ignore_index=True)


def build_monthly(work, daily, month_info):
    """One row per operator per month: attendance, bonus days, rollers, weight."""
    w = work.copy()
    w["Month"] = w["Date"].map(month_of)
    w = w[w["Month"] != ""]
    keys = ["Operator_Clean", "Operator_Type", "Month"]
    present = w.groupby(keys)["Date"].nunique().rename("Days_Present")
    prod = w[(w["_w"] != 0) | (w["_q"] != 0)]
    sums = prod.groupby(keys).agg(Total_Rollers=("_q", "sum"), Total_Weight=("_w", "sum"))
    d = daily.copy()
    d["Month"] = d["Date"].map(month_of)
    flags = d.groupby(["Operator", "Type", "Month"]).agg(
        Days_Worked=("Date", "nunique"),
        Multi_Machine_Days=("Machine_Count", lambda c: int((c >= 2).sum())),
        Day_And_Night_Days=("Shifts_Present", lambda c: int((c == "Day + Night").sum())),
    )
    flags.index.names = keys
    m = pd.concat([present, sums, flags], axis=1).reset_index().fillna(0)
    working = month_info.set_index("Month")["Working_Days"]
    m["Working_Days"] = m["Month"].map(working)
    m["Attendance_Pct"] = m["Days_Present"] / m["Working_Days"]
    m = m.rename(columns={"Operator_Clean": "Operator", "Operator_Type": "Type"})
    m["_o"] = m["Type"].map({"Single": 0, "Joint": 1})
    m["_n"] = m["Operator"].str.lower()
    m = m.sort_values(["Month", "_o", "_n"]).drop(columns=["_o", "_n"])
    m["Total_Rollers"] = m["Total_Rollers"].round(2)
    m["Total_Weight"] = m["Total_Weight"].round(2)
    for c in ("Days_Present", "Days_Worked", "Multi_Machine_Days", "Day_And_Night_Days", "Working_Days"):
        m[c] = m[c].astype(int)
    cols = ["Month", "Operator", "Type", "Days_Present", "Working_Days", "Attendance_Pct", "Days_Worked",
            "Multi_Machine_Days", "Day_And_Night_Days", "Total_Rollers", "Total_Weight"]
    return m[cols].reset_index(drop=True)


# ==========================
# DROP-DOWN LOOKUP SHEET (operator + month)
# ==========================
def write_lookup_sheet(book, work, totals, machines, month_info):
    """
    'Operator_Lookup': pick an operator (B1) and a month (B2) from the drop-downs and the sheet shows that
    operator's date-wise data, roller-wise totals and bonus remarks for that month (or all months).
    Everything is formula-driven from the helper sheet 'Lookup_Data', so no macros are needed.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation

    MACHINE_ORDER = {m: i for i, m in enumerate(machines)}
    singles = work[work["Operator_Type"] == "Single"].copy()
    singles["Month"] = singles["Date"].map(month_of)
    singles = singles[singles["Month"] != ""]
    singles["_m"] = singles["Machine"].map(MACHINE_ORDER)
    singles["_s"] = singles["Shift"].map({"Day": 0, "Night": 1})
    singles = singles.rename(columns={"_w": "W", "_q": "Q"})
    operators = sorted(singles["Operator_Clean"].unique(), key=str.lower)

    # ---------- helper sheet with the raw rows ----------
    ld = book.create_sheet("Lookup_Data")
    ld.append(["Operator", "Date", "Machine", "Shift", "RollerSize", "Weight", "Quantity",
               "Machines_That_Date", "Shifts_That_Date", "Bonus_Remark", "Remarks", "Key_All", "Key_Month", "",
               "Operator", "RollerSize", "Weight", "Quantity", "Key_All", "Key_Month", "", "Operator list"])
    max_rows = 0
    for op in operators:
        g = singles[singles["Operator_Clean"] == op].sort_values(["Date", "_s", "_m"])
        info = {d: _date_info(gd.rename(columns={"W": "_w", "Q": "_q"})) for d, gd in g.groupby("Date")}
        month_counter = {}
        for i, r in enumerate(g.itertuples(), start=1):
            n_mach, shifts_txt, remark, _ = info[r.Date]
            month_counter[r.Month] = month_counter.get(r.Month, 0) + 1
            ld.append([op, r.Date, r.Machine, r.Shift, r.RollerSize_Clean, round(r.W, 2), round(r.Q, 2),
                       n_mach, shifts_txt, remark, r.Remarks or None,
                       f"{op}|{i}", f"{op}|{r.Month}|{month_counter[r.Month]}"])
            ld.cell(row=ld.max_row, column=2).number_format = "DD-MMM-YYYY"
        max_rows = max(max_rows, len(g))
    last_data = ld.max_row

    max_rollers, row = 0, 2

    def put_rollers(op, frame, key_col, key_prefix):
        nonlocal row, max_rollers
        by = (frame[(frame["W"] != 0) | (frame["Q"] != 0)].groupby("RollerSize_Clean")[["W", "Q"]].sum()
              .sort_values("Q", ascending=False))
        for i, (size, vals) in enumerate(by.iterrows(), start=1):
            ld.cell(row=row, column=15, value=op)
            ld.cell(row=row, column=16, value=size)
            ld.cell(row=row, column=17, value=round(vals["W"], 2))
            ld.cell(row=row, column=18, value=round(vals["Q"], 2))
            ld.cell(row=row, column=key_col, value=f"{key_prefix}|{i}")
            row += 1
        max_rollers = max(max_rollers, len(by))

    for op in operators:
        g = singles[singles["Operator_Clean"] == op]
        put_rollers(op, g, 19, op)
        for m, gm in g.groupby("Month"):
            put_rollers(op, gm, 20, f"{op}|{m}")
    last_roll = row - 1
    for i, op in enumerate(operators, start=2):
        ld.cell(row=i, column=22, value=op)
    last_op = len(operators) + 1
    _tidy_sheet(ld)

    # ---------- the lookup sheet ----------
    ws = book.create_sheet("Operator_Lookup")
    thin = Side(style="thin", color="999999")
    blue = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
    head = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
    n_months = len(month_info)

    def selector(row_no, label, value, hint, list_ref):
        ws.cell(row=row_no, column=1, value=label).font = Font(bold=True, size=12)
        c = ws.cell(row=row_no, column=2, value=value)
        c.font = Font(bold=True, size=12)
        c.fill = blue
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.merge_cells(start_row=row_no, start_column=2, end_row=row_no, end_column=3)
        h = ws.cell(row=row_no, column=4, value=hint)
        h.font = Font(italic=True, color="666666")
        dv = DataValidation(type="list", formula1=list_ref, allow_blank=False, showErrorMessage=True,
                            errorTitle="Please pick from the list", error="Please pick a value from the drop-down.")
        ws.add_data_validation(dv)
        dv.add(f"B{row_no}")

    selector(1, "Select operator  >", operators[0], "(click the cell and use the drop-down arrow)",
             f"=Lookup_Data!$V$2:$V${last_op}")
    selector(2, "Select month  >", ALL_MONTHS, "('All months' = the whole period)",
             f"=Months!$A$2:$A${n_months + 1}")
    ws["A5"] = '=IFERROR(INDEX(Months!$E:$E,MATCH($B$2,Months!$A:$A,0)),"")'
    ws["A5"].font = Font(italic=True, bold=True, color="C00000")

    labels = [("Total Weight", "K"), ("Total Quantity", "J"), ("Days Present", "D"),
              ("Days with 2+ machines", "H"), ("Days Day + Night", "I")]
    for i, (label, col) in enumerate(labels, start=1):
        c = ws.cell(row=3, column=i, value=label)
        c.font = Font(bold=True)
        c.fill = head
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        v = ws.cell(row=4, column=i, value=(
            f'=SUMIFS(Operator_Monthly!${col}:${col},Operator_Monthly!$B:$B,$B$1,'
            f'Operator_Monthly!$A:$A,IF($B$2="{ALL_MONTHS}","*",$B$2))'))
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
        c.fill = head
    first = header_row + 1
    last = header_row + max_rows + 5
    for r in range(first, last + 1):
        seq = f"ROWS($A${first}:$A{r})"
        ws.cell(row=r, column=16, value=(
            f'=IFERROR(IF($B$2="{ALL_MONTHS}",MATCH($B$1&"|"&{seq},Lookup_Data!$L$2:$L${last_data},0),'
            f'MATCH($B$1&"|"&$B$2&"|"&{seq},Lookup_Data!$M$2:$M${last_data},0)),"")'))
        for i, sc in enumerate(src_cols, start=1):
            rng = f"Lookup_Data!${sc}$2:${sc}${last_data}"
            inner = f"INDEX({rng},$P{r})" + ('&""' if sc in text_cols else "")
            ws.cell(row=r, column=i, value=f'=IF($P{r}="","",{inner})')
        ws.cell(row=r, column=1).number_format = "DD-MMM-YYYY"

    # roller-wise totals block (columns L:N)
    for i, h in enumerate(["RollerSize", "Weight", "Quantity"], start=12):
        c = ws.cell(row=header_row, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = head
    ws.cell(row=header_row - 1, column=12, value="ROLLER-WISE TOTAL").font = Font(bold=True)
    for r in range(first, header_row + max_rollers + 6):
        seq = f"ROWS($L${first}:$L{r})"
        ws.cell(row=r, column=17, value=(
            f'=IFERROR(IF($B$2="{ALL_MONTHS}",MATCH($B$1&"|"&{seq},Lookup_Data!$S$2:$S${last_roll},0),'
            f'MATCH($B$1&"|"&$B$2&"|"&{seq},Lookup_Data!$T$2:$T${last_roll},0)),"")'))
        ws.cell(row=r, column=12, value=f'=IF($Q{r}="","",INDEX(Lookup_Data!$P$2:$P${last_roll},$Q{r})&"")')
        ws.cell(row=r, column=13, value=f'=IF($Q{r}="","",INDEX(Lookup_Data!$Q$2:$Q${last_roll},$Q{r}))')
        ws.cell(row=r, column=14, value=f'=IF($Q{r}="","",INDEX(Lookup_Data!$R$2:$R${last_roll},$Q{r}))')

    # colours (same meaning as the other sheets)
    rng = f"A{first}:J{last}"
    both = f'AND(ISNUMBER(SEARCH("machines",$I{first})),ISNUMBER(SEARCH("Day and Night",$I{first})))'
    for formula, color in ((both, FILL_BOTH),
                           (f'ISNUMBER(SEARCH("machines",$I{first}))', FILL_MULTI),
                           (f'ISNUMBER(SEARCH("Day and Night",$I{first}))', FILL_DAYNIGHT)):
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[formula], stopIfTrue=True, font=Font(bold=True),
            fill=PatternFill("solid", start_color=color, end_color=color)))
    _write_legend(ws, 3, 12)
    ws.cell(row=2, column=12, value="Colour key").font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJKLMN", [20, 12, 10, 16, 14, 14, 20, 18, 44, 28, 3, 36, 12, 14]):
        ws.column_dimensions[col].width = w
    for col in ("P", "Q"):
        ws.column_dimensions[col].hidden = True
    ws.row_dimensions[3].height = 32
    ws.freeze_panes = ws.cell(row=first, column=1)

    book.move_sheet("Operator_Lookup", offset=-(len(book.sheetnames) - 1))
    book.active = 0
    book.calculation.fullCalcOnLoad = True


# ==========================
# OPERATOR RANKING (live: pick a month, the table re-ranks itself)
# ==========================
def write_ranking_sheets(book, monthly, month_info, extra=None, extra_weights=None):
    """extra = optional DataFrame (Month, Operator, Rs100_Shifts, Rs100_Amount, Util_Sum, Util_Shifts,
    Roller_Sizes) with more ranking factors (used by the heading machines).  extra_weights = its default weights."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.datavalidation import DataValidation

    has_x = extra is not None
    ew = extra_weights or {}
    ops = sorted(monthly.loc[monthly["Type"] == "Single", "Operator"].unique(), key=str.lower)
    n = len(ops)
    last = n + 1                       # last row on Ranking_Calc
    W = "Operator_Ranking!"

    # ---------- ranking sheet layout ----------
    heads = ["Overall_Rank", "Operator", "Days_Present", "Attendance_%", "Multi_Machine_Days", "Day_And_Night_Days",
             "Total_Rollers", "Total_Weight", "Avg_Weight_Per_Day", "Avg_Rollers_Per_Day"]
    if has_x:
        heads += ["Rs100_Bonus_Shifts", "Rs100_Bonus_Amount", "Avg_Machine_Utilization_%", "Roller_Sizes_Run"]
    score_col = len(heads) + 1
    heads += ["Score", "Rank_Attendance", "Rank_Multi_Machine", "Rank_Day_And_Night", "Rank_Rollers", "Rank_Weight"]
    if has_x:
        heads += ["Rank_Rs100_Bonus", "Rank_Utilization", "Rank_Roller_Sizes"]
    note_col = len(heads) + 1
    heads.append("Note")
    helper = L(note_col + 3)
    NOTE = L(note_col)
    SC = L(score_col)
    wcols = {"att": "C", "multi": "E", "dn": "F", "roll": "G", "wt": "H"}
    if has_x:
        wcols.update({"rs": "L", "util": "M", "size": "N"})
    wref = {k: f"{W}${c}$4" for k, c in wcols.items()}

    # ---------- calculation sheet ----------
    calc = book.create_sheet("Ranking_Calc")
    calc.append(["Operator", "Days_Present", "Multi_Machine_Days", "Day_And_Night_Days", "Total_Rollers",
                 "Total_Weight", "Attendance_%", "Score", "Sort_Key", "Overall_Rank", "Rank_Attendance",
                 "Rank_Multi_Machine", "Rank_Day_And_Night", "Rank_Rollers", "Rank_Weight"])
    if has_x:
        for col, h in zip(("T", "U", "V", "W", "X", "Y", "Z", "AA", "AB"),
                          ("Rs100_Bonus_Shifts", "Rs100_Bonus_Amount", "Util_Sum", "Util_Shifts", "Avg_Utilization_%",
                           "Roller_Sizes", "Rank_Rs100_Bonus", "Rank_Utilization", "Rank_Roller_Sizes")):
            calc[f"{col}1"] = h
    sel = f"{W}$B$3"
    cols = {"B": "D", "C": "H", "D": "I", "E": "J", "F": "K"}          # calc col -> Operator_Monthly col
    xcols = {"T": "C", "U": "D", "V": "E", "W": "F", "Y": "G"}          # calc col -> Operator_Extra col
    for i, op in enumerate(ops, start=2):
        calc.cell(row=i, column=1, value=op)
        for cc, mc in cols.items():
            calc[f"{cc}{i}"] = (f"=SUMIFS(Operator_Monthly!${mc}:${mc},Operator_Monthly!$B:$B,$A{i},"
                                f"Operator_Monthly!$A:$A,$R$1)")
        calc[f"G{i}"] = f"=IFERROR(B{i}/$R$2,0)"
        terms = [("att", "B"), ("multi", "C"), ("dn", "D"), ("roll", "E"), ("wt", "F")]
        if has_x:
            for cc, mc in xcols.items():
                calc[f"{cc}{i}"] = (f"=SUMIFS(Operator_Extra!${mc}:${mc},Operator_Extra!$B:$B,$A{i},"
                                    f"Operator_Extra!$A:$A,{sel})")
            calc[f"X{i}"] = f"=IFERROR(V{i}/W{i},0)"
            terms += [("rs", "U"), ("util", "X"), ("size", "Y")]
        score = "+".join(f"IFERROR({wref[k]}*{c}{i}/MAX({c}$2:{c}${last}),0)" for k, c in terms)
        calc[f"H{i}"] = (f"=IF(B{i}=0,0,IFERROR(100*({score})/SUM({','.join(wref.values())}),0))")
        calc[f"I{i}"] = f"=IF(B{i}=0,-1,H{i})"
        calc[f"J{i}"] = f"=RANK(I{i},$I$2:$I${last})+COUNTIF($I$2:I{i},I{i})-1"
        for rc, sc in zip("KLMNO", "BCDEF"):
            calc[f"{rc}{i}"] = f"=RANK({sc}{i},{sc}$2:{sc}${last})"
        if has_x:
            for rc, sc in (("Z", "U"), ("AA", "X"), ("AB", "Y")):
                calc[f"{rc}{i}"] = f"=RANK({sc}{i},{sc}$2:{sc}${last})"
    params = [("Month filter", f'=IF({sel}="{ALL_MONTHS}","*",{sel})'),
              ("Working days", f"=INDEX(Months!$B:$B,MATCH({sel},Months!$A:$A,0))"),
              ("First date", f"=INDEX(Months!$C:$C,MATCH({sel},Months!$A:$A,0))"),
              ("Last date", f"=INDEX(Months!$D:$D,MATCH({sel},Months!$A:$A,0))"),
              ("Status", f"=INDEX(Months!$E:$E,MATCH({sel},Months!$A:$A,0))"),
              ("Operators with data", f'=COUNTIF($B$2:$B${last},">0")')]
    for i, (label, formula) in enumerate(params, start=1):
        calc.cell(row=i, column=17, value=label)
        calc.cell(row=i, column=18, value=formula)
    calc["R3"].number_format = "DD-MMM-YYYY"
    calc["R4"].number_format = "DD-MMM-YYYY"
    _tidy_sheet(calc)

    # ---------- extra data sheet ----------
    if has_x:
        xs = book.create_sheet("Operator_Extra")
        xs.append(["Month", "Operator", "Rs100_Bonus_Shifts", "Rs100_Bonus_Amount", "Util_Sum", "Util_Shifts",
                   "Roller_Sizes", "Avg_Utilization_%"])
        for r, row in enumerate(extra[["Month", "Operator", "Rs100_Shifts", "Rs100_Amount", "Util_Sum",
                                        "Util_Shifts", "Roller_Sizes"]].itertuples(index=False), start=2):
            xs.append(list(row) + [f"=IFERROR(E{r}/F{r},0)"])
        _tidy_sheet(xs)

    # ---------- the ranking sheet ----------
    ws = book.create_sheet("Operator_Ranking")
    first_row = 7
    ws["A1"] = "Operator Ranking"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ('="Period: "&$B$3&" - "&Ranking_Calc!$R$2&" working days ("&TEXT(Ranking_Calc!$R$3,"dd-mmm-yyyy")'
                '&" to "&TEXT(Ranking_Calc!$R$4,"dd-mmm-yyyy")&") - "&Ranking_Calc!$R$5'
                '&".  Rank 1 = best. Weight shows how much work was processed (heavy rollers are fewer in number)."')
    ws["A2"].font = Font(bold=True, color="C00000")
    ws["A3"] = "Select month  >"
    ws["A3"].font = Font(bold=True, size=12)
    ws["B3"] = ALL_MONTHS
    ws["B3"].font = Font(bold=True, size=12)
    ws["B3"].fill = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
    thin = Side(style="thin", color="999999")
    ws["B3"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("B3:C3")
    ws["D3"] = "(pick a month - the ranking below re-ranks itself)"
    ws["D3"].font = Font(italic=True, color="666666")
    dv = DataValidation(type="list", formula1=f"=Months!$A$2:$A${len(month_info) + 1}", allow_blank=False,
                        showErrorMessage=True, errorTitle="Month", error="Please pick a value from the list.")
    ws.add_data_validation(dv)
    dv.add("B3")

    ws["B4"] = "Score weights (edit yellow cells) ->"
    ws["B4"].alignment = Alignment(horizontal="right")
    ws["B4"].font = Font(bold=True)
    defaults = {"att": RANK_WEIGHTS["Attendance"], "multi": RANK_WEIGHTS["Multi_Machine"],
                "dn": RANK_WEIGHTS["Day_And_Night"], "roll": RANK_WEIGHTS["Rollers"], "wt": RANK_WEIGHTS["Weight"]}
    if has_x:
        defaults = {**defaults, **ew}
    for key, col in wcols.items():
        c = ws[f"{col}4"]
        c.value = defaults[key]
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")
        c.alignment = Alignment(horizontal="center")

    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=6, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[6].height = 36

    pick = {"C": "B", "D": "G", "E": "C", "F": "D", "G": "E", "H": "F", SC: "H"}      # ranking col -> Ranking_Calc col
    rank_start = score_col + 1
    for k, cc in enumerate("KLMNO"):
        pick[L(rank_start + k)] = cc
    if has_x:
        pick.update({"K": "T", "L": "U", "M": "X", "N": "Y"})
        for k, cc in enumerate(("Z", "AA", "AB")):
            pick[L(rank_start + 5 + k)] = cc
    centre = [c for c in [L(i) for i in range(1, note_col)] if c != "B"]
    for k in range(1, n + 1):
        r = first_row + k - 1
        ws[f"{helper}{r}"] = (f'=IF(ROWS($A${first_row}:$A{r})<=Ranking_Calc!$R$6,'
                              f'MATCH(ROWS($A${first_row}:$A{r}),Ranking_Calc!$J$2:$J${last},0),"")')
        ws[f"A{r}"] = f'=IF(${helper}{r}="","",ROWS($A${first_row}:$A{r}))'
        ws[f"B{r}"] = f'=IF(${helper}{r}="","",INDEX(Ranking_Calc!$A$2:$A${last},${helper}{r}))'
        for col, cc in pick.items():
            ws[f"{col}{r}"] = f'=IF(${helper}{r}="","",INDEX(Ranking_Calc!${cc}$2:${cc}${last},${helper}{r}))'
        ws[f"I{r}"] = f'=IF(${helper}{r}="","",IFERROR(H{r}/C{r},0))'
        ws[f"J{r}"] = f'=IF(${helper}{r}="","",IFERROR(G{r}/C{r},0))'
        ws[f"{NOTE}{r}"] = (f'=IF(${helper}{r}="","",IF(C{r}<MIN({MIN_DAYS_FOR_RELIABLE_RANK},ROUNDUP(0.25*Ranking_Calc!$R$2,0)),'
                            f'"Only "&C{r}&" day(s) of data - rank not reliable",""))')
        ws[f"D{r}"].number_format = "0.0%"
        for col in "GHIJ":
            ws[f"{col}{r}"].number_format = "#,##0"
        if has_x:
            ws[f"L{r}"].number_format = "#,##0"
            ws[f"M{r}"].number_format = "0.0"
        ws[f"{SC}{r}"].number_format = "0.0"
        ws[f"A{r}"].font = Font(bold=True)
        ws[f"B{r}"].font = Font(bold=True)
        for col in centre:
            ws[f"{col}{r}"].alignment = Alignment(horizontal="center")
    last_row = first_row + n - 1

    for limit, color in ((1, "FFD966"), (2, "D9D9D9"), (3, "F4B183")):
        ws.conditional_formatting.add(f"A{first_row}:{NOTE}{last_row}", FormulaRule(
            formula=[f"AND(ISNUMBER($A{first_row}),$A{first_row}={limit})"],
            fill=PatternFill("solid", start_color=color, end_color=color)))

    text = ("Score = weighted average of each measure divided by the best operator's value (best = 100%). "
            "Attendance_% = days present / working days in the selected period.")
    if has_x:
        text += (" Rs100_Bonus_Amount = Rs 100 for every machine-shift above the Rs 100 target (shared shifts split). "
                 "Avg_Machine_Utilization_% = average output / shift capacity over the shifts run. "
                 "Roller_Sizes_Run = number of different roller sizes ground.")
    ws.cell(row=last_row + 2, column=1, value=text).font = Font(italic=True)
    widths = [11, 22, 13, 13, 17, 18, 14, 14, 18, 18]
    if has_x:
        widths += [16, 16, 18, 14]
    widths += [9, 16, 19, 19, 14, 13]
    if has_x:
        widths += [16, 16, 16]
    widths += [48]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[L(i)].width = w
    ws.column_dimensions[helper].hidden = True
    ws.freeze_panes = ws.cell(row=first_row, column=3)
    book.move_sheet("Operator_Ranking", offset=-(len(book.sheetnames) - 2))


# ==========================
# EXTRACTION (any group of machines)
# ==========================
def scan_months(file, skip_sundays=SKIP_SUNDAYS):
    """Quick look at the workbook: which months (YYYY-MM) have day-reports. Used by the website's month picker."""
    wb = openpyxl.load_workbook(file, data_only=True)
    months = set()
    for sheet in wb.worksheets:
        if sheet.max_row < 10:
            continue
        for b in find_blocks(sheet):
            d = b["date"]
            if d and not (skip_sundays and d.weekday() == 6):
                months.add(month_of(d))
    return sorted(months)


def extract_rows(file, machines, skip_sundays=SKIP_SUNDAYS, months=None):
    """
    Reads every sheet / every day-block of the production workbook and returns one row per
    machine, shift, operator (and roller-size row).  `machines` = e.g. ["SG-1", ..., "CLG-2"].
    `months` = optional list like ["2026-10", "2026-11"] to keep only those months.
    Warnings (unreadable dates, the same date on two sheets) are returned in df.attrs["warnings"].
    """
    all_data, warnings, seen = [], [], {}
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
                msg = f"Sheet '{sheet_name}' row {block['row']}: the date could not be read - check that date cell."
                warnings.append(msg)
                print("  ! " + msg)
            if skip_sundays and block["date"] and block["date"].weekday() == 6:
                continue
            if block["date"] is not None:
                first_sheet = seen.get(block["date"])
                if first_sheet is None:
                    seen[block["date"]] = sheet_name
                elif first_sheet != sheet_name:
                    msg = (f"{block['date']:%d-%b-%Y} appears on both '{first_sheet}' and '{sheet_name}' - "
                           f"the copy on '{sheet_name}' was ignored so it is not counted twice.")
                    warnings.append(msg)
                    print("  ! " + msg)
                    continue
                else:
                    msg = (f"{block['date']:%d-%b-%Y} appears twice on sheet '{sheet_name}' "
                           f"(row {block['row']}) - both were read, please check the date cells.")
                    if msg not in warnings:
                        warnings.append(msg)
                        print("  ! " + msg)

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
    df["Month"] = df["Date"].map(month_of)
    if months:
        df = df[df["Month"].isin(list(months))]
        if df.empty:
            raise ValueError("No data found for the selected months")

    # tidy ordering: date -> machine (in your list order) -> Day before Night
    df["Machine"] = pd.Categorical(df["Machine"], categories=list(machines), ordered=True)
    df["Shift"] = pd.Categorical(df["Shift"], categories=["Day", "Night"], ordered=True)
    df = df.sort_values(["Date", "Machine", "Shift", "Row_Type"], kind="stable").reset_index(drop=True)
    df["Machine"] = df["Machine"].astype(str)
    df["Shift"] = df["Shift"].astype(str)
    df.attrs["warnings"] = warnings
    return df


# ==========================
# OPERATOR ANALYSIS (names, totals, date-wise, monthly, lookup, ranking, one sheet each)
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
    month_info = build_month_info(df["Date"].dropna().unique())
    monthly = build_monthly(work, daily, month_info)
    return dict(totals=totals, roller_totals=roller_totals, name_map=name_map, mapping=mapping,
                work=work, daily=daily, month_info=month_info, monthly=monthly)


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
    Operator_Monthly, Months, then Operator_Lookup (drop-downs), Operator_Ranking (month picker)
    and one sheet per operator.
    """
    totals, daily, monthly = analysis["totals"], analysis["daily"], analysis["monthly"]
    month_info, work = analysis["month_info"], analysis["work"]

    totals.to_excel(writer, sheet_name="Operator_Totals", index=False)
    daily.to_excel(writer, sheet_name="Operator_Roller_Summary", index=False)             # date-wise, 1 row per date
    analysis["roller_totals"].to_excel(writer, sheet_name="Operator_Roller_Totals", index=False)  # all dates together
    analysis["name_map"].to_excel(writer, sheet_name="Name_Mapping", index=False)
    monthly.rename(columns={"Attendance_Pct": "Attendance_%"}).to_excel(
        writer, sheet_name="Operator_Monthly", index=False)
    month_info.to_excel(writer, sheet_name="Months", index=False)

    book = writer.book
    for ws in book.worksheets:
        _tidy_sheet(ws)
        format_date_column(ws)
    for r in range(2, book["Operator_Monthly"].max_row + 1):
        book["Operator_Monthly"].cell(row=r, column=6).number_format = "0.0%"
    for r in range(2, book["Months"].max_row + 1):
        book["Months"].cell(row=r, column=3).number_format = "DD-MMM-YYYY"
        book["Months"].cell(row=r, column=4).number_format = "DD-MMM-YYYY"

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

    write_lookup_sheet(book, work, totals, machines, month_info)
    write_ranking_sheets(book, monthly, month_info, analysis.get("extra"), analysis.get("extra_weights"))
    write_operator_sheets(book, work, {w.title.lower() for w in book.worksheets}, machines, monthly)
