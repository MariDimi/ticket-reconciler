"""
Reconcile file A (one row per ticket) with file B (one row per person).

1. Both files are turned into the same shape: one row per ticket with
       person, type (entry / exit), ticket number, status.
   File B gives up to two tickets per person (an entry and an exit ticket).
2. Tickets are matched once, on the ticket number. For each pair the person,
   the type and the status must be the same (value_equivalents in the config
   lets you say that two different spellings of a status are the same).
   Matching order: same number + same type; then same number only
   ("Entry/exit mixed up"); then same person + same type with another
   number ("Wrong ticket number").
3. Tickets left without a pair are "missing" / "person not in".
   When B has the same number as both entry and exit ticket, a note says so.
4. One result table, one row per problem, with the whole row of both files.

Rows of file A whose status is in ignore_values_a are never reported as problems.

Usage:
    python check_tickets.py --file-a A.xlsx --file-b B.xlsx
    python check_tickets.py --file-a A.xlsx --file-b B.xlsx --report out.xlsx
    python check_tickets.py --config my_config.json --file-a A.xlsx --file-b B.xlsx

File names are given on the command line (or in the environment variables
TICKET_FILE_A / TICKET_FILE_B / TICKET_REPORT), so they never have to be
written in a file that is shared. The config file only describes the layout
of the two spreadsheets (columns, header rows, value rules).

Config lookup: --config, else ./config.json, else config.json next to this
script, else the built-in defaults. See config.example.json.

Requires: pip install -r requirements.txt
"""

import argparse
import copy
import json
import os
import sys
import unicodedata
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------- defaults
# Generic defaults. Override anything of this in config.json.
DEFAULTS = {
    "sheet_a": 0,                 # sheet index (0 = first) or sheet name
    "header_row_a": 1,            # Excel row number that holds the column titles
    "sheet_b": 0,
    "header_row_b": 1,
    "columns_a": {
        "person": "Person ID",
        "ticket": "Ticket No",
        "type": "Ticket Type",
        "status": "Ticket Status",
    },
    "columns_b": {
        "person": "Person ID",
        "entry_ticket": "Entry Ticket",
        "entry_status": "Entry Status",
        "exit_ticket": "Exit Ticket",
        "exit_status": "Exit Status",
    },
    "type_values": {"entry": "ENTRY", "exit": "EXIT"},   # how file A names the two types
    "value_equivalents": {},      # e.g. {"Submitted": "Was submitted"}
    "ignore_values_a": [],        # A statuses that are never a problem, e.g. ["Void"]
    "report_file": "ticket_check_report.xlsx",
}

# problem names (one row per problem in the report)
P_STATUS = "Status different"
P_PERSON = "Ticket belongs to another person"
P_TYPE = "Entry/exit mixed up"
P_WRONG_NO = "Wrong ticket number"
P_MISSING_B = "Ticket missing in B"
P_MISSING_A = "Ticket missing in A"
P_PERSON_NOT_B = "Person not in B"
P_PERSON_NOT_A = "Person not in A"
P_ONLY_IGNORED_A = "In A only with an ignored status"
P_DUP_A = "Duplicate ticket in A"
P_DUP_B = "Duplicate ticket in B"


# ---------------------------------------------------------------- helpers
def norm_text(value) -> str:
    """Trim, collapse spaces, drop accents (also Greek), upper-case."""
    if pd.isna(value):
        return ""
    s = unicodedata.normalize("NFD", str(value))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return " ".join(s.split()).upper()


def norm_id(value) -> str:
    """123, 123.0 and ' 123 ' all become '123'."""
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    s = str(value).strip()
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
    except ValueError:
        pass
    return s


def find_column(df, wanted, label):
    target = norm_text(wanted)
    for col in df.columns:
        if norm_text(col) == target:
            return col
    sys.exit(f"[{label}] Column '{wanted}' not found.\n"
             f"Columns found: {', '.join(str(c) for c in df.columns)}\n"
             f"Check the column names and the header row number in the config.")


def load(path, sheet, header_row, label):
    if not Path(path).exists():
        sys.exit(f"[{label}] File not found: {path}")
    df = pd.read_excel(path, sheet_name=sheet, header=header_row - 1, dtype=object)
    df = df.dropna(how="all")
    df.insert(0, "EXCEL_ROW", df.index + header_row + 1)
    return df


def deep_merge(base, override):
    """Return base updated with override; nested dicts are merged, not replaced."""
    out = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


# ------------------------------------------------- 1. same shape: tickets
def tickets_from_a(a, cfg):
    c = {k: find_column(a, v, "A") for k, v in cfg["columns_a"].items()}
    tv = cfg["type_values"]
    type_map = {norm_text(tv["entry"]): tv["entry"], norm_text(tv["exit"]): tv["exit"]}
    ignore = {norm_text(v) for v in cfg["ignore_values_a"]}

    t = pd.DataFrame({
        "ROW": a.index,
        "EXCEL_ROW": a["EXCEL_ROW"],
        "PERSON": a[c["person"]].map(norm_id),
        "TYPE": a[c["type"]].map(norm_text).map(type_map),
        "TICKET": a[c["ticket"]].map(norm_id),
        "STATUS": a[c["status"]],
    })
    t = t[t["TYPE"].notna()]                         # only entry / exit rows
    t["IGNORED"] = t["STATUS"].map(norm_text).isin(ignore)
    return t


def tickets_from_b(b, cfg):
    c = {k: find_column(b, v, "B") for k, v in cfg["columns_b"].items()}
    tv = cfg["type_values"]
    parts = []
    for kind in ("entry", "exit"):
        parts.append(pd.DataFrame({
            "ROW": b.index,
            "EXCEL_ROW": b["EXCEL_ROW"],
            "PERSON": b[c["person"]].map(norm_id),
            "TYPE": tv[kind],
            "TICKET": b[c[f"{kind}_ticket"]].map(norm_id),
            "STATUS": b[c[f"{kind}_status"]],
        }))
    t = pd.concat(parts, ignore_index=True)
    return t[t["TICKET"] != ""]                      # no exit ticket yet -> nothing


# ------------------------------------------------------------- matching
def reconcile(ta, tb, cfg):
    equiv = {norm_text(k): norm_text(v) for k, v in cfg["value_equivalents"].items()}
    entry, exit_ = cfg["type_values"]["entry"], cfg["type_values"]["exit"]

    def canon(v):
        x = norm_text(v)
        return equiv.get(x, x)

    problems = []          # dicts: Problem, a (row of ta or None), b (row of tb or None), note

    # B rows where the same number is both the entry and the exit ticket
    same_in_row = set(tb.loc[tb.duplicated(["ROW", "TICKET"], keep=False), "ROW"])

    def note_for(rb):
        if rb is not None and rb["ROW"] in same_in_row:
            return (f"In B the same number {rb['TICKET']} is both "
                    f"the {entry} and the {exit_} ticket")
        return ""

    def add(problem, ra=None, rb=None):
        problems.append({"Problem": problem, "a": ra, "b": rb, "note": note_for(rb)})

    # ---- duplicates (same ticket number twice in the same file)
    ta_valid = ta[ta["TICKET"] != ""]
    dup_a = ta_valid[ta_valid["TICKET"].duplicated(keep=False) & ~ta_valid["IGNORED"]]
    for _, r in dup_a.iterrows():
        add(P_DUP_A, ra=r)
    # in B: the same number in two DIFFERENT rows (same row entry = exit is a note, not a duplicate)
    tb_rows = tb.drop_duplicates(["ROW", "TICKET"])
    dup_b = tb_rows[tb_rows["TICKET"].duplicated(keep=False)]
    for _, r in dup_b.iterrows():
        add(P_DUP_B, rb=r)

    # one row per ticket for the matching (A: prefer non ignored rows)
    ua = ta_valid.sort_values("IGNORED").drop_duplicates("TICKET")
    ub = tb.drop_duplicates(["TICKET", "TYPE"])
    rem_a, rem_b = set(ua.index), set(ub.index)

    matched = ok = 0

    def check_pair(ra, rb):
        """Person and status of a matched pair. Returns True when all is fine."""
        if ra["IGNORED"]:
            return True                                  # ignored status: never a problem
        fine = True
        if ra["PERSON"] != rb["PERSON"]:
            add(P_PERSON, ra, rb); fine = False
        if canon(ra["STATUS"]) != canon(rb["STATUS"]):
            add(P_STATUS, ra, rb); fine = False
        return fine

    # ---- 2a. same ticket number AND same type
    for ia, ra in ua.iterrows():
        cand = [ib for ib in ub.index[(ub["TICKET"] == ra["TICKET"]) & (ub["TYPE"] == ra["TYPE"])]
                if ib in rem_b]
        if cand:
            rb = ub.loc[cand[0]]
            rem_a.discard(ia); rem_b.discard(cand[0])
            matched += 1
            if check_pair(ra, rb):
                ok += 1

    # ---- 2b. same ticket number, different type -> entry/exit mixed up
    for ia in sorted(rem_a):
        ra = ua.loc[ia]
        cand = [ib for ib in ub.index[ub["TICKET"] == ra["TICKET"]] if ib in rem_b]
        if cand:
            rb = ub.loc[cand[0]]
            rem_a.discard(ia); rem_b.discard(cand[0])
            matched += 1
            if not ra["IGNORED"]:
                add(P_TYPE, ra, rb)
                if ra["PERSON"] != rb["PERSON"]:
                    add(P_PERSON, ra, rb)

    # ---- 3. same person + same type, different number -> wrong ticket number
    persons_a = set(ta["PERSON"]) - {""}
    persons_b = set(tb["PERSON"]) - {""}
    for ia in sorted(rem_a):
        ra = ua.loc[ia]
        if ra["IGNORED"] or ra["PERSON"] == "":
            continue
        cand = [ib for ib in ub.index[(ub["PERSON"] == ra["PERSON"]) & (ub["TYPE"] == ra["TYPE"])]
                if ib in rem_b]
        if cand:
            rem_a.discard(ia); rem_b.discard(cand[0])
            add(P_WRONG_NO, ra, ub.loc[cand[0]])

    # ---- 4. A tickets still alone
    for ia in sorted(rem_a):
        ra = ua.loc[ia]
        if ra["IGNORED"]:
            continue                                     # ignored status: never a problem
        add(P_PERSON_NOT_B if ra["PERSON"] not in persons_b else P_MISSING_B, ra=ra)

    # ---- 5. B tickets still alone
    left_a_ignored = ua.loc[[i for i in rem_a if ua.loc[i, "IGNORED"]]]
    for ib in sorted(rem_b):
        rb = ub.loc[ib]
        ign = left_a_ignored[(left_a_ignored["PERSON"] == rb["PERSON"])
                             & (left_a_ignored["TYPE"] == rb["TYPE"])]
        if len(ign):
            add(P_ONLY_IGNORED_A, ign.iloc[0], rb)
        elif rb["PERSON"] not in persons_a:
            add(P_PERSON_NOT_A, rb=rb)
        else:
            add(P_MISSING_A, rb=rb)

    return problems, matched, ok


# ------------------------------------------------------------- report
def build_table(problems, a, b):
    out = []
    for p in problems:
        ra, rb = p["a"], p["b"]
        rec = {
            "Problem": p["Problem"],
            "Person A": ra["PERSON"] if ra is not None else "",
            "Person B": rb["PERSON"] if rb is not None else "",
            "Type A": ra["TYPE"] if ra is not None else "",
            "Type B": rb["TYPE"] if rb is not None else "",
            "Ticket A": ra["TICKET"] if ra is not None else "",
            "Ticket B": rb["TICKET"] if rb is not None else "",
            "Status A": ra["STATUS"] if ra is not None else "",
            "Status B": rb["STATUS"] if rb is not None else "",
            "Excel row A": ra["EXCEL_ROW"] if ra is not None else "",
            "Excel row B": rb["EXCEL_ROW"] if rb is not None else "",
            "Note": p["note"],
        }
        if ra is not None:                                    # whole row of A
            for col, val in a.loc[ra["ROW"]].drop("EXCEL_ROW").items():
                rec[f"A: {col}"] = val
        if rb is not None:                                    # whole row of B
            for col, val in b.loc[rb["ROW"]].drop("EXCEL_ROW").items():
                rec[f"B: {col}"] = val
        out.append(rec)
    df = pd.DataFrame(out)
    if len(df):
        df = df.sort_values(["Problem", "Person A", "Person B"], kind="stable")
    return df


def unique_values(a, b, cfg):
    """Every different value (and how many times) of the type/status columns."""
    wanted = [("A", a, cfg["columns_a"]["type"]),
              ("A", a, cfg["columns_a"]["status"]),
              ("B", b, cfg["columns_b"]["entry_status"]),
              ("B", b, cfg["columns_b"]["exit_status"])]
    rows = []
    for label, df, name in wanted:
        col = find_column(df, name, label)
        counts = df[col].fillna("").astype(str).str.strip().replace("", "(empty)").value_counts()
        for value, n in counts.items():
            rows.append({"File": label, "Column": col, "Value": value, "Count": int(n)})
    return pd.DataFrame(rows, columns=["File", "Column", "Value", "Count"])


def save_report(path, summary, table, ignored_a, values):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="Summary", index=False)
        values.to_excel(w, sheet_name="Values", index=False)
        table.to_excel(w, sheet_name="Problems", index=False)
        ignored_a.to_excel(w, sheet_name="Ignored rows A", index=False)
        for ws in w.book.worksheets:                         # filters + widths
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 8), 45)


# ------------------------------------------------------------------- config / cli
def parse_args(argv=None):
    p = argparse.ArgumentParser(
        description="Reconcile a ticket-per-row spreadsheet (A) with a person-per-row spreadsheet (B).")
    p.add_argument("--file-a", help="Excel file A (one row per ticket). Env: TICKET_FILE_A")
    p.add_argument("--file-b", help="Excel file B (one row per person). Env: TICKET_FILE_B")
    p.add_argument("--report", help="Output .xlsx report. Env: TICKET_REPORT")
    p.add_argument("--config", help="Config JSON (default: ./config.json, then next to the script)")
    p.add_argument("legacy_config", nargs="?", help=argparse.SUPPRESS)  # old: python x.py my_config.json
    return p.parse_args(argv)


def load_config(args):
    cfg_path = args.config or args.legacy_config
    if cfg_path:
        cfg_path = Path(cfg_path)
        if not cfg_path.exists():
            sys.exit(f"Config not found: {cfg_path}")
    else:
        for cand in (Path.cwd() / "config.json", Path(__file__).with_name("config.json")):
            if cand.exists():
                cfg_path = cand
                break

    cfg = copy.deepcopy(DEFAULTS)
    if cfg_path:
        user = json.loads(cfg_path.read_text(encoding="utf-8"))
        user = {k: v for k, v in user.items() if not k.startswith("_")}   # "_comment" keys
        cfg = deep_merge(cfg, user)
        print(f"Config: {cfg_path.resolve()}")
    else:
        print("Config: none found, using built-in defaults")

    # file names: command line > environment > config (config is the last resort,
    # kept only so old config files keep working; do not commit real names)
    cfg["file_a"] = args.file_a or os.environ.get("TICKET_FILE_A") or cfg.get("file_a")
    cfg["file_b"] = args.file_b or os.environ.get("TICKET_FILE_B") or cfg.get("file_b")
    cfg["report_file"] = args.report or os.environ.get("TICKET_REPORT") or cfg["report_file"]
    if not cfg["file_a"] or not cfg["file_b"]:
        sys.exit("Give both files: --file-a A.xlsx --file-b B.xlsx "
                 "(or set TICKET_FILE_A / TICKET_FILE_B)")
    for key in ("file_a", "file_b", "report_file"):
        cfg[key] = os.path.expanduser(str(cfg[key]))
    return cfg


# ------------------------------------------------------------------- main
def main(argv=None):
    cfg = load_config(parse_args(argv))

    a = load(cfg["file_a"], cfg["sheet_a"], cfg["header_row_a"], "A")
    b = load(cfg["file_b"], cfg["sheet_b"], cfg["header_row_b"], "B")

    ta = tickets_from_a(a, cfg)
    tb = tickets_from_b(b, cfg)
    problems, matched, ok = reconcile(ta, tb, cfg)
    table = build_table(problems, a, b)

    entry, exit_ = cfg["type_values"]["entry"], cfg["type_values"]["exit"]
    persons_a = set(ta["PERSON"]) - {""}
    persons_b = set(tb["PERSON"]) - {""}
    counts = table["Problem"].value_counts() if len(table) else pd.Series(dtype=int)

    rows = [
        ("File A", f"Tickets ({entry} + {exit_} rows)", len(ta)),
        ("File A", f"Tickets {entry}", int((ta["TYPE"] == entry).sum())),
        ("File A", f"Tickets {exit_}", int((ta["TYPE"] == exit_).sum())),
        ("File A", f"Rows with ignored status {cfg['ignore_values_a']}", int(ta["IGNORED"].sum())),
        ("File A", "Unique persons", len(persons_a)),
        ("File B", "Rows (persons)", len(b)),
        ("File B", f"Tickets {entry}", int((tb["TYPE"] == entry).sum())),
        ("File B", f"Tickets {exit_}", int((tb["TYPE"] == exit_).sum())),
        ("File B", "Unique persons", len(persons_b)),
        ("Both", "Persons in both files", len(persons_a & persons_b)),
        ("Both", "Tickets matched by number", matched),
        ("Both", "Tickets fully OK", ok),
    ]
    for p in [P_STATUS, P_WRONG_NO, P_PERSON, P_TYPE, P_MISSING_B, P_MISSING_A,
              P_PERSON_NOT_B, P_PERSON_NOT_A, P_ONLY_IGNORED_A, P_DUP_A, P_DUP_B]:
        rows.append(("Problems", p, int(counts.get(p, 0))))
    summary = pd.DataFrame(rows, columns=["Section", "Item", "Count"])

    # ---- print
    print("=" * 70)
    section = None
    for s, item, n in rows:
        if s != section:
            print(f"\n{s}")
            section = s
        print(f"   {item:<45}: {n}")
    print("\n" + "=" * 70)
    if len(table):
        print(f"PROBLEMS: {len(table)}")
        for _, r in table.head(50).iterrows():
            print(f"   {r['Problem']:<34} person {r['Person A'] or r['Person B']:<10}"
                  f" ticket A {str(r['Ticket A']):<10} B {str(r['Ticket B']):<10}"
                  f" ({r['Status A']} | {r['Status B']})")
            if r["Note"]:
                print(f"      note: {r['Note']}")
        if len(table) > 50:
            print(f"   ... and {len(table) - 50} more, see the report")
    else:
        print("NO PROBLEMS - everything matches")

    values = unique_values(a, b, cfg)
    print("\nVALUES (type / status columns):")
    for (f, col), grp in values.groupby(["File", "Column"], sort=False):
        print(f"   {f}: {col}")
        for _, r in grp.iterrows():
            print(f"        {r['Value']:<30} {r['Count']}")

    ignored_a = a.loc[ta.loc[ta["IGNORED"], "ROW"]]
    save_report(cfg["report_file"], summary, table, ignored_a, values)
    print(f"\nReport saved to: {Path(cfg['report_file']).resolve()}")


if __name__ == "__main__":
    main()
