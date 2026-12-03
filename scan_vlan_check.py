"""
scan_vlan_check.py - restricted tool: special VLANs in a site scan vs Notes.

Reads a site analysis scan file (the switch scan) and counts the ACTIVE ports
(status up / connected) on the special VLANs, then compares each count with
the number of ports the workbook's Notes (latest Design Notes, Section 1)
lists for that system.  Also lists active ports on any VLAN that isn't
expected at a site.

Two scan formats:
    Original  the older scan files (Hostname, Interface, Status, ..., VLAN in E)
    New       Switch Crawler / Network Scanner's Interfaces Report
              (Hostname, X#, Interface, Status in D, ..., VLAN in F)
Columns are found by their header names (Hostname, Interface, Status, VLAN)
when the file has them; otherwise the fixed columns above are used.

Used by the hidden button in pab_checker_gui.py (only for core.SPECIAL_USERS).
"""
import csv
import os
import re
from collections import OrderedDict

import design_workbook_check as core

# ---- VLANs checked against Notes ---------------------------------------------
# (VLANs, name shown, Notes Section 1 titles whose ports are counted)
VLAN_GROUPS = [
    ((410,),     "LONWorks",             ["LONWorks"]),
    ((420,),     "CAASS",                ["CAASS"]),
    ((430,),     "POS",                  ["POS"]),
    ((460,),     "EUM",                  ["EUM"]),
    ((470,),     "IPDVS / Safer Access", ["IPDVS", "Safer Access"]),
    ((480,),     "Time Clocks",          ["CyberShift Clocks"]),
    ((990, 991), "District Office",      ["District Office"]),
]

# ---- Other VLANs that are expected on active ports ---------------------------
# Anything else that is active is listed so it can be looked at.
ALLOWED_VLANS = {2, 21, 100} | set(range(10, 91))     # 10-90 = every VLAN from 10 to 90
ALLOWED_TEXT = {"trunk"}                               # "-" in the older scans = trunk

# ---- Scan file columns ---------------------------------------------------------
# Fixed columns (1-based) used only when the file has no matching header row.
FORMATS = OrderedDict([
    ("original", {"title": "Original", "hostname": 1, "interface": 2, "status": 3, "description": 4, "vlan": 5,
                  "cdp": 7}),
    ("new",      {"title": "New",      "hostname": 1, "interface": 3, "status": 4, "description": 5, "vlan": 6,
                  "cdp": 8, "lldp": 11}),
])
HEADER_NAMES = {"hostname": ["hostname", "device", "switch"], "interface": ["interface", "port"],
                "status": ["status"], "vlan": ["vlan"], "description": ["description"],
                "x": ["x"], "trace": ["porttracing"],          # norm('X#') = 'x'
                "macs": ["macs", "mac", "macaddress", "macaddresses"],
                "cdp": ["cdpneighbor"], "lldp": ["lldpneighbor"]}
COLUMN_NAMES = {"hostname": "Hostname", "interface": "Interface", "status": "Status", "vlan": "VLAN",
                "description": "Description", "x": "X#", "trace": "Port Tracing", "macs": "MACs",
                "cdp": "CDP Neighbor", "lldp": "LLDP Neighbor"}
HEADER_SEARCH_ROWS = 10

ACTIVE_RE = re.compile(r"\b(?:up|connected)\b", re.I)          # 'notconnect' doesn't match
# Not physical access ports: SVIs, port-channels (members are counted), loopbacks ...
SKIP_INTERFACE_RE = re.compile(r"^\s*(vl|vlan|po|port-channel|lo|loopback|tu|tunnel|nu|null|mgmt|"
                               r"ap\d|appgigabitethernet|bdi|bvi)", re.I)


# =============================================================================
# Scan file
# =============================================================================

def _text(v):
    return core.clean(v)


def read_rows(path):
    """All rows of the scan file as lists of cell values (.csv or Excel)."""
    if path.lower().endswith(".csv"):
        with open(path, "r", newline="", encoding="utf-8-sig", errors="replace") as fh:
            return [list(r) for r in csv.reader(fh)]
    if path.lower().endswith(".xls"):
        raise ValueError("Old .xls files can't be read - open it in Excel and save it as .xlsx first.")
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ValueError("Reading Excel scan files needs openpyxl:  py -m pip install openpyxl")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        best = None
        for ws in wb.worksheets:                # the sheet with the scan headers, else the first
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if find_header(rows):
                return rows
            if best is None:
                best = rows
        return best or []
    finally:
        wb.close()


def find_header(rows):
    """-> (header row index, {key: 1-based column}) when Status and VLAN headers are on one row."""
    for i, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        cols = {}
        for c, v in enumerate(row, 1):
            n = core.norm(v)
            for key, names in HEADER_NAMES.items():
                if key not in cols and n in names:
                    cols[key] = c
        if "status" in cols and "vlan" in cols:
            return i, cols
    return None


def norm_vlan(v):
    """10.0 -> 10, '10' -> 10, '-' / 'Trunk' -> 'trunk', other text as-is (lower case)."""
    t = _text(v)
    if not t:
        return ""
    if t in ("-", "--"):
        return "trunk"
    m = re.fullmatch(r"(?:vlan\s*)?(\d+)", t, re.I)
    if m:
        return int(m.group(1))
    return t.lower()


def read_scan(path, fmt):
    """-> (active ports [dict], info lines, every port [dict]).
    Each port: host, interface, status, active, vlan, row, x, port, description ..."""
    rows = read_rows(path)
    found = find_header(rows)
    info = []
    if found:
        hdr_i, cols = found
        fixed = FORMATS[fmt]
        for key in ("hostname", "interface", "description"):
            cols.setdefault(key, fixed[key])
        if "cdp" not in cols and "lldp" not in cols:
            for key in ("cdp", "lldp"):
                if key in fixed:
                    cols[key] = fixed[key]
        info.append("Columns found by their headers: %s." % ", ".join(
            "%s %s" % (COLUMN_NAMES.get(k, k), core.col_letter(c)) for k, c in cols.items()))
    else:
        hdr_i, cols = -1, dict((k, v) for k, v in FORMATS[fmt].items() if k != "title")
        info.append("No header row with Status and VLAN found - using the %s columns: %s." % (
            FORMATS[fmt]["title"], ", ".join("%s %s" % (COLUMN_NAMES.get(k, k),
                                                        core.col_letter(c)) for k, c in cols.items())))

    def cell(row, key):
        c = cols.get(key)
        return row[c - 1] if c and c - 1 < len(row) else None

    every, seen, total = [], set(), 0
    for i, row in enumerate(rows[hdr_i + 1:], start=hdr_i + 2):
        host, intf = _text(cell(row, "hostname")), _text(cell(row, "interface"))
        if not intf or SKIP_INTERFACE_RE.match(intf):
            continue
        total += 1
        if (host, intf) in seen:
            continue
        seen.add((host, intf))
        status = _text(cell(row, "status"))
        active = bool(ACTIVE_RE.search(status)) and not re.search(r"\bdown\b", status, re.I)
        x, port = scan_x_port(host, intf, _text(cell(row, "x")), _text(cell(row, "trace")))
        every.append({"host": host, "interface": intf, "status": status, "row": i, "active": active,
                      "vlan": norm_vlan(cell(row, "vlan")), "vlan_raw": _text(cell(row, "vlan")),
                      "description": _text(cell(row, "description")), "x": x, "port": port,
                      "macs": {norm_description(m) for m in re.split(r"[,;\s]+", _text(cell(row, "macs")))
                               if re.fullmatch(r"[0-9a-f]{12}", norm_description(m))},
                      "neighbors": [n.strip() for key in ("cdp", "lldp")
                                    for n in re.split(r"[,;\n]+", _text(cell(row, key))) if n.strip()]})
    ports = [p for p in every if p["active"]]
    info.append("%d interfaces read, %d active." % (total, len(ports)))
    return ports, info, every


def scan_x_port(host, interface, x_cell="", trace=""):
    """(X#, port) of a scan row: from Port Tracing ('X12/12') when the report has
    it, otherwise the X# column / hostname and the interface's last number.
    Module ports (Gi1/1/1, Te1/1/4) -> port None: they aren't drop ports."""
    m = re.fullmatch(r"\s*X\s*(\d+)[A-Za-z]?\s*/\s*(\d+)\s*", trace or "", re.I)
    if m:
        return int(m.group(1)), int(m.group(2))
    x = core.parse_x(x_cell) if x_cell else None
    if x is None and host:
        x = core.host_x(host)
    nums = [int(n) for n in re.findall(r"\d+", interface.split(".")[0])]
    if not nums:
        return x, None
    if len(nums) >= 3 and nums[-2] != 0:
        return x, None                                     # uplink module port
    return x, nums[-1]


# =============================================================================
# Design file - Drop List Draft
# =============================================================================

DLD_SHEET = "Drop List Draft"
DLD_HEADER_ROW = 4                  # data starts on the row below
DLD_COLS = {"x": "A", "port": "B", "new_x": "C", "new_port": "D", "vlan": "E", "jack": "F",
            "description": "J", "patched": "U"}
DLD_PATCHED = "P"
DLD_MAX_ROWS = 30000                # never read further down than this


def _open_in_excel(path):
    """The workbook if this file is open in Excel right now (its unsaved values
    win over the file on disk), else None.  Windows + Excel only."""
    if core.pythoncom is None:
        return None
    try:
        core.pythoncom.CoInitialize()
        xl = core._excel_com()
        if xl is None:
            return None
        target = os.path.normcase(os.path.abspath(path))
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks(i)
            if os.path.normcase(str(wb.FullName)) == target:
                return wb
    except Exception:
        return None
    return None


# The design file's copy of the Notes (a tab whose name starts "Network Summary",
# e.g. "Network Summary (DOE)") - compared with the PAB workbook's Notes.
SUMMARY_TAB_PREFIX = "networksummary"


def _com_rows(ws, max_rows, min_cols=1):
    """Every row of a worksheet open in Excel, hidden rows included."""
    # Excel's search for the last cell skips rows that are hidden (grouped / filtered
    # sections such as the abandoned ports) on a protected tab, so the used
    # area decides how far down to read
    last_r, last_c = core._last_cell(ws)
    try:
        ur = ws.UsedRange
        last_r = max(last_r, min(ur.Row + ur.Rows.Count - 1, max_rows))
        last_c = max(last_c, min(ur.Column + ur.Columns.Count - 1, 100))
    except Exception:
        pass
    last_r, last_c = max(last_r, 1), max(last_c, min_cols)
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(last_r, last_c)).Value
    if not isinstance(vals, tuple):
        vals = ((vals,),)
    return [list(r) for r in vals]


# =============================================================================
# Design file - Rack Elevations (the "Proposed Rack" side)
# =============================================================================

RACK_TAB_PREFIX = "rackelevation"           # "Rack Elevations"
RACK_MAX_ROWS = 20000
RACK_FIRST_ROW = 4                          # first block starts here ...
RACK_BLOCK_ROWS = 69                        # ... and every block is this many rows
RACK_INFO_OFFSET = 11                       # closet info row = block start + 11 (row 15, 84, ...)
RACK_UNITS = (12, 56)                       # equipment rows = block start + 12 .. + 56 (rows 16-60)
RACK_COLS = {                               # Proposed Rack side (BP onward)
    "room": "BR",                           # Y:Z on the existing side
    "type": "BV",                           # room type - MDF, IDF5, Server ...
    "rack": "BZ",                           # R1 = rack 1, C1 = cabinet 1
    "item": "BQ",                           # equipment, merged BQ:BZ
    "name": "CE",                           # switch name (X1, X2 ...), merged CE:CF
}

# What each switch should be called in BQ:BZ, from the model in its hostname and
# its role.  role: "X0", "X1", "X66" for those switches, "access" for the rest.
# First match wins; add a line for a new model.
RACK_SWITCH_LABELS = [
    ("C9500",  "X1",     "Cisco C9500 (X1)"),
    ("C9500",  None,     "Cisco C9500 (X1)"),
    ("C9300X", "X0",     "Cisco 9300X (X0) - Meraki OS"),
    ("C9300X", "access", "Cisco 9300X (Access) - Meraki OS"),
    ("MS390",  "X0",     "Meraki MS390 (X0)"),
    ("MS390",  "access", "Meraki MS390 (Access)"),
    ("C9300L", None,     "Cisco C9300L 48 port"),
    ("9300L",  None,     "Cisco C9300L 48 port"),
    ("C9300",  "X66",    "Cisco C9300 48 port (X66)"),
]

# Equipment the site needs in the MDF or Server room (any rack there):
# (name in messages, regular expression matched against BQ:BZ, how many)
RACK_REQUIRED = [
    ("Firewall",              r"firewall|\bFPR\s*-?\d|\bASA\b", 1),
    ("Terminal server (TS)",  r"\(TS\)|terminal\s*server|C1100TG", 1),
    ("Router",                r"router|\bC8300\b|\bISR\b", 1),
]
RACK_REQUIRED_ROOMS = ["MDF", "Server"]     # room types (BV) where they may be; counted across all of
                                            # them together, so MDF-only sites and MDF + Server room both work
RACK_PDU_RE = r"AP9571A"                    # PDUs counted per closet (as on Wired_Equipment_List)

# Home runs (Drop List Draft rows with DIRECT in column F): block start + 60..67
# (rows 64-71, 133-140, ...), in two sections of (Existing SW/Prt, New SW/Port,
# Notes).  'X3/29' or 'X3 / 29'.  Existing must be a Drop List Draft A / B, New its
# C / D; Notes isn't checked.
RACK_HOME_RUN_ROWS = (60, 67)
RACK_HOME_RUN_SECTIONS = [("BH", "BL", "BP"), ("BU", "BY", "CC")]


def read_rack(rows):
    """Proposed Rack blocks -> [dict(row, room, type, rack, items=[(row, item, name)])]."""
    c = {k: core.col(v) for k, v in RACK_COLS.items()}

    def cell(r, key):
        row = rows[r - 1] if r - 1 < len(rows) else []
        return core.clean(row[c[key] - 1]) if c[key] - 1 < len(row) else ""

    blocks = []
    for b in range(RACK_FIRST_ROW, len(rows) + 1, RACK_BLOCK_ROWS):
        info = b + RACK_INFO_OFFSET
        items = []
        for r in range(b + RACK_UNITS[0], min(b + RACK_UNITS[1], len(rows)) + 1):
            item, name = cell(r, "item"), cell(r, "name")
            if item or name:
                items.append((r, item, name))
        home = []
        for r in range(b + RACK_HOME_RUN_ROWS[0], min(b + RACK_HOME_RUN_ROWS[1], len(rows)) + 1):
            row = rows[r - 1]
            for old_c, new_c, _ in RACK_HOME_RUN_SECTIONS:
                get = lambda L: core.clean(row[core.col(L) - 1]) if core.col(L) - 1 < len(row) else ""
                old, new = get(old_c), get(new_c)
                if old or new:
                    home.append({"row": r, "cell": "%s%d" % (old_c, r), "old": old, "new": new})
        room, typ, rack = cell(info, "room"), cell(info, "type"), cell(info, "rack")
        if room or typ or items or home:
            blocks.append({"row": b, "room": room, "type": typ, "rack": rack, "items": items,
                           "home_runs": home})
    return blocks


def _sw_port(text):
    """'X3/29', 'X3 / 29', a hostname / port -> (X#, port) or (None, None)."""
    sp = core.parse_switch_port(text)
    return sp["x"], sp["port"]


def check_home_runs(blocks, dld_rows, rack_tab="Rack Elevations"):
    """Proposed Rack home runs vs the Drop List Draft rows with DIRECT in column F.
    -> [(level, message)]"""
    issues = []
    index = design_index(dld_rows or [])
    jc = core.col(DLD_COLS["jack"]) - 1
    direct = OrderedDict()                       # (X#, port) -> first DIRECT row
    for (x, port), rows in index.items():
        for d in rows:
            if "DIRECT" in d["jack"].upper():
                direct.setdefault((x, port), d)
    has_new = lambda d: core.norm(d["new_x"]) not in ("", "0") and core.norm(d["new_port"]) not in ("", "0")
    seen = set()
    for b in blocks:
        for h in b.get("home_runs", []):
            where = "%s %s (%s)" % (b["type"] or b["room"] or "?", h["cell"], h["old"] or "blank")
            ox, op = _sw_port(h["old"])
            if ox is None or op is None:
                issues.append(("ERROR", "Home run %s: can't read an existing switch / port (e.g. X3/29)." % where))
                continue
            seen.add((ox, op))
            rows = index.get((ox, op))
            if not rows:
                issues.append(("ERROR", "Home run %s isn't in %s columns %s / %s."
                               % (where, DLD_SHEET, DLD_COLS["x"], DLD_COLS["port"])))
                continue
            d = next((d for d in rows if has_new(d)), rows[0])
            if not any("DIRECT" in x["jack"].upper() for x in rows):
                issues.append(("WARN", "Home run %s: %s row %d column %s is '%s', not DIRECT."
                               % (where, DLD_SHEET, d["row"], DLD_COLS["jack"], d["jack"] or "blank")))
            nx, np_ = _sw_port(h["new"])
            want = (core.parse_x(d["new_x"]), core.parse_port(d["new_port"]))
            if (nx, np_) != want:
                issues.append(("ERROR", "Home run %s: New SW/Port is '%s', %s row %d has %s / %s in %s / %s."
                               % (where, h["new"] or "blank", DLD_SHEET, d["row"], d["new_x"] or "blank",
                                  d["new_port"] or "blank", DLD_COLS["new_x"], DLD_COLS["new_port"])))
    missing = [(k, d) for k, d in direct.items() if k not in seen]
    if missing:
        issues.append(("ERROR", "%d DIRECT port(s) in %s aren't listed under Home Runs in the Proposed Rack:\n%s"
                       % (len(missing), DLD_SHEET, "\n".join(
                           "          X%s/%s -> %s/%s (%s row %d)" % (k[0], k[1], d["new_x"] or "?",
                                                                     d["new_port"] or "?", DLD_SHEET, d["row"])
                           for k, d in missing))))
    return issues


def rack_label(host):
    """What BQ:BZ should say for this hostname, or None when no rule covers it."""
    model, x = core.host_model(host), core.host_x(host)
    role = {0: "X0", 1: "X1", 66: "X66"}.get(x, "access")
    for prefix, want_role, label in RACK_SWITCH_LABELS:
        if model.upper().startswith(prefix.upper()) and want_role in (None, role):
            return label
    return None


def _rooms_text(places):
    """'MDF' or 'MDF or Server room' - only the rooms this site actually has."""
    have = []
    for t in RACK_REQUIRED_ROOMS:
        if any(core.norm(t) in core.norm(b["type"]) for b in places):
            have.append(t)
    have = have or RACK_REQUIRED_ROOMS
    return " or ".join(h if h.upper() == "MDF" else h + " room" for h in have)


def check_rack(blocks, parsed, rack_tab="Rack Elevations", dld_rows=None):
    """Proposed Rack vs the PAB workbook: every switch (Notes, Network_Diagram,
    Drop_List) in CE:CF with the right model in BQ:BZ; firewall / TS / router in
    the MDF or Server room; AP9571A PDUs per closet.  -> [(level, message)]"""
    issues = []
    where = lambda b: "%s %s %s" % (b["type"] or "?", b["room"] or "?", b["rack"] or "?")

    # ---- switches -------------------------------------------------------------
    hosts = OrderedDict()
    for h in (parsed.get("notes") or {}).get("new_hosts", {}):
        hosts.setdefault(h, []).append("Notes")
    for h in (parsed.get("diagram") or {}).get("hosts", {}):
        hosts.setdefault(h, []).append("Network_Diagram")
    for h in (parsed.get("drop") or {}).get("devices", {}):
        hosts.setdefault(h, []).append("Drop_List")
    in_rack = OrderedDict()                       # 'X5' -> [(block, row, item)]
    for b in blocks:
        for r, item, name in b["items"]:
            m = re.fullmatch(r"X\s*(\d+[A-Za-z]?(?:\s*-\s*[A-Za-z])?)", name, re.I)
            if m:
                in_rack.setdefault("X" + re.sub(r"\s+", "", m.group(1)).upper(), []).append((b, r, item))
    wanted = set()
    for h, src in hosts.items():
        xid = core.host_xid(h)
        if xid is None:
            continue
        key = "X" + xid
        wanted.add(key)
        found = in_rack.get(key)
        if not found:
            issues.append(("ERROR", "%s (%s, from %s) isn't in the Proposed Rack (column %s)."
                           % (key, h, " + ".join(src), RACK_COLS["name"])))
            continue
        if len(found) > 1:
            issues.append(("ERROR", "%s is in the Proposed Rack %d times: %s."
                           % (key, len(found), "; ".join("%s, row %d" % (where(b), r) for b, r, _ in found))))
        label = rack_label(h)
        b, r, item = found[0]
        if label and core.norm(item) != core.norm(label):
            issues.append(("ERROR", "%s (%s) - %s row %d says '%s', should be '%s'."
                           % (key, h, where(b), r, item or "blank", label)))
    for key, found in in_rack.items():
        if key not in wanted:
            b, r, item = found[0]
            issues.append(("ERROR", "%s ('%s', %s row %d) is in the Proposed Rack but not in Notes, "
                                    "Network_Diagram or Drop_List." % (key, item, where(b), r)))

    # ---- firewall / terminal server / router ----------------------------------
    rooms = {core.norm(t) for t in RACK_REQUIRED_ROOMS}
    places = [b for b in blocks if any(t in core.norm(b["type"]) for t in rooms)]
    for name, pattern, count in RACK_REQUIRED:
        rx = re.compile(pattern, re.I)
        hits = [(b, r, item) for b in places for r, item, _ in b["items"] if rx.search(item)]
        if len(hits) < count:
            issues.append(("ERROR", "%s: %d found in the %s racks, %d needed."
                           % (name, len(hits), _rooms_text(places), count)))
        elif len(hits) > count:
            issues.append(("WARN", "%s: %d found (%s), %d expected."
                           % (name, len(hits), "; ".join("%s row %d: %s" % (where(b), r, i) for b, r, i in hits),
                              count)))

    # ---- PDUs per closet (same rule as Wired_Equipment_List) -------------------
    locs = (parsed.get("notes") or {}).get("locs") or {}
    pdu = re.compile(RACK_PDU_RE, re.I)
    for name, L in locs.items():
        if L["type"] == "OTHER":
            continue
        mine = [b for b in blocks if core.norm(b["type"]) == core.norm(name)
                or (not b["type"] and b["room"].upper() in L["rooms"])]
        n_acc = sum(1 for s in L["switches"] if core.is_access(s))
        exp = core.expected_pdus(L["type"], n_acc)
        got = sum(1 for b in mine for _, item, _ in b["items"] if pdu.search(item))
        if not mine:
            issues.append(("ERROR", "%s has no rack in the Proposed Rack (no block with %s in column %s)."
                           % (name, name, RACK_COLS["type"])))
        elif got != exp:
            issues.append(("ERROR", "PDUs in %s: expected **%d** (%d access switches), found **%d** (%s)."
                           % (name, exp, n_acc, got, "; ".join("%s: %d" % (where(b), sum(
                               1 for _, item, _ in b["items"] if pdu.search(item))) for b in mine))))

    # ---- home runs vs Drop List Draft DIRECT rows ------------------------------
    if dld_rows is not None:
        issues += check_home_runs(blocks, dld_rows, rack_tab)
    return issues


def read_design_file(path):
    """The design file's Drop List Draft and Network Summary tabs.
    -> ({"dld": rows, "summary": rows or None, "summary_name": tab name}, where it was read).
    'Very hidden' tabs are read as they are - nothing is unhidden and no macro runs."""
    def pick(names):
        dld = next((n for n in names if core.norm(n) == core.norm(DLD_SHEET)), None)
        summ = next((n for n in names if core.norm(n).startswith(SUMMARY_TAB_PREFIX)), None)
        rack = next((n for n in names if core.norm(n).startswith(RACK_TAB_PREFIX)), None)
        if dld is None:
            raise ValueError("No '%s' tab in %s." % (DLD_SHEET, os.path.basename(path)))
        return dld, summ, rack

    wb = _open_in_excel(path)
    if wb is not None:
        sheets = {w.Name: w for w in wb.Worksheets}
        dld, summ, rack = pick(list(sheets))
        out = {"dld": _com_rows(sheets[dld], DLD_MAX_ROWS, core.col(DLD_COLS["patched"])),
               "summary": _com_rows(sheets[summ], 5000) if summ else None, "summary_name": summ,
               "rack": _com_rows(sheets[rack], RACK_MAX_ROWS, core.col(RACK_COLS["name"]) + 1) if rack else None,
               "rack_name": rack}
        return out, "the copy open in Excel"
    if path.lower().endswith(".xls"):
        raise ValueError("Old .xls files can't be read - save it as .xlsx / .xlsm first.")
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        dld, summ, rack = pick(wb.sheetnames)
        out = {"dld": [list(r) for r in wb[dld].iter_rows(values_only=True)],
               "summary": [list(r) for r in wb[summ].iter_rows(values_only=True)] if summ else None,
               "summary_name": summ,
               "rack": [list(r) for r in wb[rack].iter_rows(max_row=RACK_MAX_ROWS, max_col=core.col(RACK_COLS["name"]) + 1,
                                                          values_only=True)] if rack else None,
               "rack_name": rack}
        return out, "the saved file"
    finally:
        wb.close()


def read_design(path):
    """Drop List Draft rows -> (rows, where it was read)."""
    tabs, source = read_design_file(path)
    return tabs["dld"], source


# Only rows with switch information (a hostname or X#) in these columns are
# compared - headings, hidden template rows ('Server 1 | 211', 'Component | Old
# Switch / Port | ...') and rows like 'Not found / 20' are left out.
SUMMARY_SWITCH_COLS = ("B", "C")


def _has_switch_info(row):
    for letter in SUMMARY_SWITCH_COLS:
        i = core.col(letter) - 1
        t = core.clean(row[i]) if i < len(row) else ""
        if t and (core.HOST_RE.search(t) or re.search(r"(?<![A-Za-z0-9])X\s*\d+", t, re.I)):
            return True
    return False


def _note_rows(rows, start, end):
    """[(row number, [cell texts])] for rows start..end with switch information
    in column B or C (see SUMMARY_SWITCH_COLS)."""
    out = []
    for r in range(start, min(end, len(rows)) + 1):
        row = rows[r - 1]
        cells = [c for c in (core.clean(v) for v in row) if c]
        if len(cells) >= 2 and _has_switch_info(row):
            out.append((r, cells))
    return out


def compare_summary(notes_rows, notes_start, notes_end, summary_rows, summary_name="Network Summary"):
    """The PAB workbook's latest Design Notes vs the design file's Network Summary,
    line by line.  -> [(level, message)]"""
    import difflib
    g = core.Grid(summary_name, summary_rows)
    s_start, s_end, _ = core.find_latest_design_notes(g, core.Report())
    a = _note_rows(notes_rows, notes_start, notes_end)
    b = _note_rows(g.rows, s_start, s_end)
    key = lambda cells: "|".join(core.norm(c) for c in cells)
    show = lambda cells: " | ".join(cells)
    sm = difflib.SequenceMatcher(None, [key(c) for _, c in a], [key(c) for _, c in b], autojunk=False)
    issues = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        pairs = min(i2 - i1, j2 - j1) if op == "replace" else 0
        for k in range(pairs):
            (ra, ca), (rb, cb) = a[i1 + k], b[j1 + k]
            issues.append(("ERROR", "Notes row %d: %s\n          %s row %d: %s"
                           % (ra, show(ca), summary_name, rb, show(cb))))
        for ra, ca in a[i1 + pairs:i2]:
            issues.append(("ERROR", "Only in Notes (row %d): %s" % (ra, show(ca))))
        for rb, cb in b[j1 + pairs:j2]:
            issues.append(("ERROR", "Only in %s (row %d): %s" % (summary_name, rb, show(cb))))
    return issues


def design_index(rows):
    """{(X#, port): [row dict]} for every Drop List Draft row with an existing switch / port."""
    def cell(row, key):
        c = core.col(DLD_COLS[key])
        return row[c - 1] if c - 1 < len(row) else None
    index = {}
    for r, row in enumerate(rows[DLD_HEADER_ROW:], start=DLD_HEADER_ROW + 1):
        a = cell(row, "x")
        if core.norm(a) in ("", "0"):                  # empty rows show 0 from a formula
            continue
        x, port = core.parse_x(a), core.parse_port(cell(row, "port"))
        if x is None or port is None:
            continue
        index.setdefault((x, port), []).append({
            "row": r, "a": _text(a), "b": _text(cell(row, "port")),
            "new_x": _text(cell(row, "new_x")), "new_port": _text(cell(row, "new_port")),
            "vlan": norm_vlan(cell(row, "vlan")), "vlan_raw": _text(cell(row, "vlan")),
            "jack": _text(cell(row, "jack")),
            "description": _text(cell(row, "description")), "patched": _text(cell(row, "patched")),
        })
    return index


# Descriptions that mean the same device (old name -> the name used now).
# Each group: the first name is the current one; the others match it.
DESCRIPTION_ALIASES = [
    ["CyberShift Clocks", "CyberShift Clock", "Cybershift Time Clock", "Cybershift Time Clocks"],
]


def norm_description(t):
    """Case and spaces ignored; a MAC address in any format -> its 12 hex digits;
    an old name in DESCRIPTION_ALIASES -> the current one."""
    t = re.sub(r"\s+", " ", t or "").strip().lower()
    hexes = re.sub(r"[.:\-\s]", "", t)
    if re.fullmatch(r"[0-9a-f]{12}", hexes):
        return hexes
    for group in DESCRIPTION_ALIASES:
        if t in {re.sub(r"\s+", " ", g).strip().lower() for g in group}:
            return group[0].lower()
    return t


# Switches whose ports aren't looked up in Drop List Draft (QA'd separately)
DESIGN_SKIP_X = {0, 1, 66}
# VLANs that count as the same one (2 and 21 are now a shared VLAN)
SAME_VLANS = [{2, 21}]
# Dietician: a port on VLAN 2 / 21 today that the design moves to the POS VLAN is
# entered in Drop List Draft with E = 430 and J = Dietician - not an issue.
DIETICIAN_RE = re.compile(r"^\s*dieti[ct]ian", re.I)
DIETICIAN_DESIGN_VLANS = {430, 411}
DIETICIAN_SCAN_VLANS = {2, 21}
# Column J text that means "no description given" (normal data ports)
DLD_NO_DESCRIPTION = ["Non-Access Point"]
# Scan descriptions that mark an AP port
AP_DESCRIPTION_RE = re.compile(r"wireless\s*access\s*point|^\s*ap\b", re.I)
# VLANs an AP port can show in the scan for VLAN 100 in Drop List Draft
AP_SCAN_VLANS = {100, "trunk", ""}
AP_NAME_RE = re.compile(r"^\d{2}[A-Za-z]\d{3}_")             # RACKID_... without an X# = an AP name


def is_switch_name(name):
    return bool(core.HOST_RE.search(name or ""))


def is_ap_name(name):
    return bool(AP_NAME_RE.match(name or "")) and not is_switch_name(name)


def check_design(ports, index):
    """Every connected scan port must be in Drop List Draft A / B with the same
    existing VLAN (E; trunk = 100) and description (J).  Non-AP ports must also
    be patched (U = P) with a new switch / port (C / D); AP ports may have been
    shifted, so those two aren't required for them (AP = an AP name in J, a jack
    label in F ending -W1, or an AP as the port's CDP / LLDP neighbor).
    Left out: links to other switches (a neighbor with an X#), module ports,
    the switches in DESIGN_SKIP_X (X0, X1, X66).  VLAN 2 and 21 count as one.  -> [(level, message, scan port)]"""
    issues, no_x = [], OrderedDict()
    skip_desc = {norm_description(t) for t in DLD_NO_DESCRIPTION}
    for p in ports:
        if p["x"] in DESIGN_SKIP_X or p["port"] is None:
            continue
        if any(is_switch_name(n) for n in p["neighbors"]):
            continue                                       # switch-to-switch link
        if p["x"] is None:
            no_x[p["host"] or "(no hostname)"] = no_x.get(p["host"] or "(no hostname)", 0) + 1
            continue
        where = "X%s port %s (%s %s, VLAN %s)" % (p["x"], p["port"], p["host"] or "(no hostname)",
                                                  p["interface"], p["vlan_raw"] or "blank")
        rows = index.get((p["x"], p["port"]))
        if not rows:
            issues.append(("ERROR", "%s is connected in the scan but isn't in %s columns %s / %s."
                           % (where, DLD_SHEET, DLD_COLS["x"], DLD_COLS["port"]), p))
            continue
        scan_texts = {norm_description(p["description"])} | p["macs"] | \
            {norm_description(n) for n in p["neighbors"]}
        scan_texts.discard("")
        vlan_ok = lambda d: d["vlan"] == p["vlan"] or (p["vlan"] == "trunk" and d["vlan"] in (100, "trunk")) \
            or any(d["vlan"] in same and p["vlan"] in same for same in SAME_VLANS) \
            or not isinstance(p["vlan"], int) and p["vlan"] != "trunk"
        desc_ok = lambda d: (not scan_texts or norm_description(d["description"]) in skip_desc
                             or norm_description(d["description"]) in scan_texts)
        dietician = lambda d: (DIETICIAN_RE.match(d["description"]) and d["vlan"] in DIETICIAN_DESIGN_VLANS
                               and p["vlan"] in DIETICIAN_SCAN_VLANS)
        has_new = lambda d: core.norm(d["new_x"]) not in ("", "0") and core.norm(d["new_port"]) not in ("", "0")
        # an A / B pair can be on several rows: check the one that is most complete
        d = max(rows, key=lambda d: (d["patched"].upper() == DLD_PATCHED, has_new(d), vlan_ok(d), desc_ok(d),
                                     -d["row"]))
        also = [x["row"] for x in rows if x is not d]
        ref = "%s - %s row %d%s" % (where, DLD_SHEET, d["row"],
                                     " (also on row%s %s)" % ("s" if len(also) > 1 else "",
                                                               ", ".join(map(str, also))) if also else "")
        # AP port: an AP name in J, a wireless jack (F ends -W1), an AP as the scan's neighbor
        # or 'Wireless Access Points' as the scan's description
        ap = (is_ap_name(d["description"]) or re.search(r"-\s*W\d+\s*$", d["jack"], re.I)
              or any(is_ap_name(n) for n in p["neighbors"]) or AP_DESCRIPTION_RE.search(p["description"]))
        # a DIRECT connection (column F) with a new switch / port doesn't need a P
        direct = "DIRECT" in d["jack"].upper() and has_new(d)
        if not ap and not direct and d["patched"].upper() != DLD_PATCHED:
            issues.append(("ERROR", "%s: column %s is '%s', should be %s."
                           % (ref, DLD_COLS["patched"], d["patched"] or "blank", DLD_PATCHED), p))
        if not ap and not has_new(d):
            issues.append(("ERROR", "%s: no new switch / port in columns %s / %s (%s / %s)."
                           % (ref, DLD_COLS["new_x"], DLD_COLS["new_port"],
                              d["new_x"] or "blank", d["new_port"] or "blank"), p))
        if not vlan_ok(d) and not dietician(d) and not (ap and d["vlan"] == 100 and p["vlan"] in AP_SCAN_VLANS):
            issues.append(("ERROR", "%s: column %s (Existing VLAN) is %s, the scan has VLAN %s."
                           % (ref, DLD_COLS["vlan"], d["vlan_raw"] or "blank", p["vlan_raw"] or "blank"), p))
        if not ap and not desc_ok(d) and not dietician(d):   # AP ports are verified separately
            scan_has = ["description '%s'" % p["description"]] if p["description"] else []
            if p["neighbors"]:
                scan_has.append("neighbor %s" % ", ".join(p["neighbors"]))
            if p["macs"]:
                scan_has.append("MAC %s" % ", ".join(":".join(m[i:i + 2] for i in range(0, 12, 2)).upper()
                                                       for m in sorted(p["macs"])))
            issues.append(("WARN", "%s: column %s is '%s', the scan has %s."
                           % (ref, DLD_COLS["description"], d["description"] or "blank",
                              " and ".join(scan_has)), p))
    # an A / B pair listed on several rows: exactly one of them should carry the new switch / port
    has_new = lambda d: core.norm(d["new_x"]) not in ("", "0") and core.norm(d["new_port"]) not in ("", "0")
    for (x, port), rows in sorted(index.items()):
        if len(rows) < 2 or x in DESIGN_SKIP_X:
            continue
        filled = [d for d in rows if has_new(d)]
        where = "X%s port %s is on %s rows %s" % (x, port, DLD_SHEET, ", ".join(str(d["row"]) for d in rows))
        if len(filled) > 1:
            issues.append(("ERROR", "%s, and %d of them have a new switch / port (%s) - only one should."
                           % (where, len(filled), "; ".join("row %d: %s / %s" % (d["row"], d["new_x"], d["new_port"])
                                                             for d in filled)), None))
        elif not filled:
            issues.append(("WARN", "%s, but none of them has a new switch / port in columns %s / %s."
                           % (where, DLD_COLS["new_x"], DLD_COLS["new_port"]), None))
    for host, n in no_x.items():
        issues.append(("WARN", "%s: no X# could be read for its %d connected port(s), so they weren't looked up "
                               "in %s." % (host, n, DLD_SHEET), None))
    return issues


# =============================================================================
# Notes
# =============================================================================

def notes_ports(notes, sections):
    """Notes Section 1 rows for these titles that have a port today (the
    'Old Switch / Port' column filled in; the New column when there is no Old),
    one per switch port."""
    out, seen = [], set()
    for e in notes.get("entries", []):
        if e["section"] not in sections:
            continue
        where = e.get("old_raw") if e.get("old_raw") is not None else e.get("raw")
        if core.norm(where) in core.NOTES_SKIP_VALUES:
            continue
        # two components on the same switch port are one port in the scan
        sp = core.parse_switch_port(where)
        key = ((sp["host"] or sp["x"]), sp["port"]) if sp["port"] is not None else core.norm(where)
        if key in seen:
            continue
        seen.add(key)
        out.append(e)
    return out


def design_note(p, index):
    """' - Drop List Draft row 47: VLAN 20, column U 'P-ABDN'' for a scan port that
    is in Drop List Draft ('' when there's no design file or it isn't there)."""
    if not index or p["x"] is None or p["port"] is None:
        return ""
    rows = index.get((p["x"], p["port"]))
    if not rows:
        return " - not in %s" % DLD_SHEET
    return " - %s %s" % (DLD_SHEET, "; ".join(
        "row %d: VLAN %s, column %s '%s'" % (d["row"], d["vlan_raw"] or "blank", DLD_COLS["patched"],
                                             d["patched"] or "blank") for d in rows))


def not_a_drop(p):
    """Uplink module ports, links to other switches and the X0 / X1 / X66 switches."""
    return (p["port"] is None or p["x"] in DESIGN_SKIP_X
            or any(is_switch_name(n) for n in p["neighbors"]))


def scan_lookup(every):
    """{(X#, port): scan port} - active ports win over a down one on the same X# / port."""
    out = {}
    for p in every:
        if p["x"] is None or p["port"] is None:
            continue
        key = (p["x"], p["port"])
        if key not in out or (p["active"] and not out[key]["active"]):
            out[key] = p
    return out


def notes_key(e):
    """(X#, port) of a Notes row's existing (Old) switch / port, or None."""
    where = e.get("old_raw") if e.get("old_raw") is not None else e.get("raw")
    if core.norm(where) in core.NOTES_SKIP_VALUES:
        return None
    sp = core.parse_switch_port(where)
    return (sp["x"], sp["port"]) if sp["x"] is not None and sp["port"] is not None else None


def notes_status(e, lookup, vlans):
    """How a Notes row's existing switch / port looks in the scan, e.g.
    'matches scan', 'matches scan but down', 'in scan on VLAN 20', 'not in scan'."""
    where = e.get("old_raw") if e.get("old_raw") is not None else e.get("raw")
    if core.norm(where) in core.NOTES_SKIP_VALUES:
        return "no existing switch / port in Notes"
    key = notes_key(e)
    if key is None:
        return "switch / port can't be read"
    p = lookup.get(key)
    if p is None:
        return "not in scan"
    state = "" if p["active"] else " but down"
    if p["vlan"] in vlans:
        return "matches scan%s" % state
    return "in scan on VLAN %s%s" % (p["vlan_raw"] or "blank", state)


# =============================================================================
# The check
# =============================================================================

def check(ports, notes, every=None, index=None):
    """-> (group results, other VLAN ports)
    group result: dict(vlans, name, scan=[ports], notes=[entries], ok,
                       notes_total=[(entry, how it looks in the scan)], scan_in_notes={id: bool})"""
    lookup = scan_lookup(every if every is not None else ports)
    groups = []
    special = set()
    for vlans, name, sections in VLAN_GROUPS:
        special |= set(vlans)
        scan = [p for p in ports if p["vlan"] in vlans]
        listed = notes_ports(notes, sections)
        # every row of these sections in Notes (old and new), for the totals shown
        total = [e for e in notes.get("entries", []) if e["section"] in sections
                 and not (core.norm(e.get("old_raw")) in core.NOTES_SKIP_VALUES
                          and core.norm(e.get("raw")) in core.NOTES_SKIP_VALUES)]
        keys = {notes_key(e) for e in total}
        groups.append({"vlans": vlans, "name": name, "sections": sections, "scan": scan,
                       "notes": listed, "ok": len(scan) == len(listed),
                       "notes_total": [(e, notes_status(e, lookup, vlans)) for e in total],
                       "scan_in_notes": {id(p): (p["x"], p["port"]) in keys for p in scan}})
    other = OrderedDict()
    for p in ports:
        v = p["vlan"]
        if v in special or v in ALLOWED_VLANS or v in ALLOWED_TEXT:
            continue
        if v == "" and not_a_drop(p):
            continue                 # uplinks / core / switch links: no VLAN shown, QA'd separately
        if index and v in AP_SCAN_VLANS and p["x"] is not None and \
                any(d["vlan"] == 100 for d in index.get((p["x"], p["port"]), [])):
            continue                 # AP port: VLAN 100 in Drop List Draft
        other.setdefault(v if v != "" else "(blank)", []).append(p)
    return groups, other


def vlan_label(vlans):
    return "VLAN " + " / ".join(str(v) for v in vlans)


def port_text(p):
    return "%s %s" % (p["host"] or "(no hostname)", p["interface"])
