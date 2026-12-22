#!/usr/bin/env python3
r"""
design_workbook_check.py
========================
Cross-checks the tabs of a network design workbook against each other.

Usage (Windows, Excel installed, `pip install pywin32 xlwings`):

    python design_workbook_check.py

Pick one of the workbooks already open in Excel, or enter 0 to browse for a
file.  The workbook is only read, never modified, and is left open.  Results
are printed in the terminal.  Afterwards you can re-run the checks on the same
workbook (r), run the DOE QA script (q) or exit (Enter).  The QA script's
folder is asked for once and remembered for later runs.

Everything likely to need adjusting (sheet names, column letters, equipment
rules, AP model mapping, fixed cells) is in the CONFIGURATION block below.
"""

import datetime
import difflib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
import traceback

try:                                    # Windows + Excel; also imported by pab_checker_gui.py
    import pythoncom
    import xlwings as xw
except ImportError:                     # lets the checks be imported where Excel isn't available
    pythoncom = xw = None
from collections import Counter, OrderedDict, defaultdict

# =============================================================================
# CONFIGURATION
# =============================================================================

# Tab names (first name is the display name; others are accepted alternates).
# Only visible tabs are used.  Matching ignores case, spaces and punctuation,
# and falls back to a visible tab with a similar name.
SHEETS = OrderedDict([
    ("notes",   ["Notes"]),
    ("diagram", ["Network_Diagram"]),
    ("drop",    ["Drop_List"]),
    ("wired",   ["Wired_Equipment_List", "Wired_Equipment"]),
    ("wdata",   ["Wireless_Design_Data"]),
    ("wequip",  ["Wireless_Equipment_List"]),
    ("pos",     ["POS"]),
    ("video",   ["Video Servers & Consoles"]),
    ("camera",  ["Camera Information"]),
])

# ---- Notes ------------------------------------------------------------------
# Section 1 titles -> accepted spellings.  "POS" is included so that a POS
# block in Notes (if one exists) is picked up for the POS tab check.
NOTES_SECTIONS = OrderedDict([
    ("Apple Cache",       ["Apple Cache", "Apple Caching"]),
    ("LONWorks",          ["LONWorks", "LON Works"]),
    ("CAASS",             ["CAASS"]),
    ("PBX",               ["PBX"]),
    ("EUM",               ["EUM"]),
    ("WTMC",              ["WTMC"]),
    ("Safer Access",      ["Safer Access"]),
    ("IPDVS",             ["IPDVS"]),
    ("CyberShift Clocks", ["CyberShift Clocks", "CyberShift", "Cyber Shift"]),
    ("District Office",   ["District Office"]),
    ("POS",               ["POS", "Point of Sale", "Point of Service"]),
])
NOTES_EXPECTED_TITLE_COL = "A"
# Used only when a section has no "Component | Old ... | New ... | VLAN" header
NOTES_NEW_SWITCH_OFFSET = 2      # columns right of the title column
NOTES_VLAN_OFFSET = 3
# Switch-list labels with no hostname beside them are empty slots of the template
# ('Core X1-B', 'Access Switch 5'), not a closet name.
NOTES_EMPTY_SLOT_RE = re.compile(r"^\s*(core|access|distribution|aggregation)\b|\bswitch\s*\d+\s*$", re.I)
NOTES_SKIP_VALUES = {"", "na", "none", "tbd", "notused", "notapplicable"}

# ---- Network_Diagram --------------------------------------------------------
DIAGRAM_FIRST_ROW = 9
# Fiber notation beside each switch: 'LC to LC' with '# pair(s)' under it, on the
# side facing the X1 (left of the hostname, or right of it for the left-hand
# columns), 1-3 rows below the hostname.  The number must match Drop_List:
#   access switches / X0: the SFP ports with a drop number (= 'SFPs Used')
#   X1: the ports (not QSFP) with a drop number that go to an access switch -
#       X0, the firewall, router, etc. are left out
DIAGRAM_HOST_WIDTH = 9           # merged hostname width, used when merges can't be read
# X1 -> X0 link: a vertical merged cell 2 or 3 columns right of the X1 hostname,
# within this many rows below it: '2 DAC Cables', or 'LC to LC' + '2 pairs'
# (or '2 FIBER').  In a site with a server room X0 has its own 'LC to LC / #
# pairs' like the access switches instead.
DIAGRAM_X0_LINK_COLS = (2, 3)
DIAGRAM_X0_LINK_ROWS = 15
# Sheets where leftover values hidden underneath merged cells are ignored
# (only the top-left cell of a merged block is what Excel displays).
MERGE_CLEAN_SHEETS = ["diagram"]

# ---- Drop_List --------------------------------------------------------------
DROP_PORT_COL = "E"
DROP_NUMBER_COL = "F"            # a port counts as used when this holds a drop (not blank / 0)
DROP_VLAN_COL = "I"
DROP_TYPE_COL = "K"              # where IOT_IPDVS is expected
DROP_WIRELESS_COL = "P"          # compared with Wireless_Design_Data column D
DROP_IPDVS_LABEL = "IOT_IPDVS"
# IOT_IPDVS ports whose column P (Notes) contains one of these words are not
# cameras, so they are not expected on the Camera Information tab.
DROP_IPDVS_NOT_CAMERA = ["Server", "UPS", "MVS", "Safer Access"]
DROP_HEADER_ROW = 3              # column titles, used in messages
# Ports counted as QSFP (Network_Diagram 'QSFPs Used' on the X1 cores) instead of
# SFP: the 40/100G ports, e.g. Hu1/0/49, HundredGigE1/0/50, Fo1/1/1.
DROP_QSFP_PORT_RE = re.compile(r"^\s*(hu|fo|hundred|forty)", re.I)
# Notes 'Safer Access' ports for these components must be labelled exactly
# "Safer Access (<name>)" in Drop_List column P.  Sites with two sets add 1 or 2:
# "Safer Access (Main Entrance 1)".  When the Notes component has a number
# (Main Entrance 2) the label must have the same number.
SAFER_ACCESS_LABELS = ["Main Entrance", "Secondary Entrance", "Tertiary Entrance", "Security Desk"]
# Notes sections whose ports need their own description in Drop_List column P.
# A port described only by the section name ("EUM", "WTMC", "LONWorks") or left
# blank gets a warning to check it.  section -> X numbers whose ports are NOT
# checked (LONWorks ports on X0, or X66 on older designs, are left out).
GENERIC_LABEL_SECTIONS = OrderedDict([
    ("EUM",      ()),
    ("WTMC",     ()),
    ("LONWorks", (0, 66)),
])
# A Drop_List port is a POS port when its whole column P (Notes) text is one of
# these, optionally followed by more words ("POS", "Dietician Office").  A word
# inside an AP name (85Q008_B_DIET) doesn't count, and TRUNK ports never do.
# Ports that Notes or the POS tab already call out are matched on switch + port
# (and VLAN) instead, whatever the label says.
DROP_POS_LABELS = ["POS", "Dietician", "Dietitian", "Kiosk"]
# Uplinks on the X1 core(s): every X1 port whose column P names an access
# switch (any hostname that isn't X0 / X1) counts as one access switch.  With
# two cores (X1-A / X1-B) the access switches must be split evenly between them.

# ---- Wired_Equipment_List ---------------------------------------------------
WIRED_FIRST_ROW = 4
WIRED_MODEL_COL = "B"
WIRED_DESC_COL = "C"
WIRED_QTY_COLS = ("D", "E")
WIRED_ROOM_COL = "H"
WIRED_CLOSET_COL = "G"           # "MDF / IDF" - only used to describe rows in messages
ACCESS_MODEL = "C9300X"          # model token inside hostnames
# Switches with these X numbers are core; every other new switch is access-layer.
CORE_X_NUMBERS = (0, 1)
# The X1+ line is required when the design has a second X1 core (X1-A + X1-B
# in Notes / Drop_List) - no fixed switch limit, since that can change.
# Equipment counts use the model in the hostname only.  The Notes status
# column ("Installed New", "Reconfigured and Reused", "Installed EOL", or the
# writer's own remarks) is ignored.
# Part numbers that must have nothing in D or E
# Notes locations that are not network closets and are never on this tab - their
# switches are left out of every count here.  Matched on the start of the name.
WIRED_SKIP_LOCATIONS = ["LAB"]
WIRED_MUST_BE_BLANK = ["C1161X-8P", "MS130-24X-HW", "7X02TVVU00", "F1DC108V"]

# ---- Wireless_Design_Data ---------------------------------------------------
WDATA_FIRST_ROW = 5
WDATA_HEADER_ROW = 4             # column titles, used in messages
WDATA_MATCH_COL = "D"            # must equal Drop_List column P
WDATA_PORT_COL = "G"
WDATA_X_COL = "H"
WDATA_MODEL_COL = "L"
WDATA_ADDRESS_COL = "R"          # address, row 5 down: must not be blank or an Excel error
# Columns normally left blank at this stage (row 5 down) - a warning, since they
# are sometimes filled for a special situation.  (row-4 header words, column
# used when the header isn't found)
WDATA_BLANK_COLS = [("apsernum", "J"), ("ethernet", "K"), ("notes", "S")]
# "City, ST ZIP" in the address: a comma between city and state is all that's
# required - extra spaces are fine ("Brooklyn ,  NY 11245").  Every cell on the
# tab that ends in a state + ZIP is checked (usually row 7 / column R), so the
# cell's position doesn't matter.
WDATA_CITY_STATE_ZIP_RE = re.compile(r"[A-Za-z][A-Za-z .'\-]*?\s*,\s*[A-Za-z]{2}\.?\s*\d{5}(?:-\d{4})?\s*$")
# Cells that look like a city / state / zip attempt: ending in a state + ZIP,
# in the site's state (NY) with or without a ZIP, or in ", ZIP".
WDATA_ADDRESS_STATES = ["NY"]
WDATA_STATE_ZIP_TAIL_RE = re.compile(
    r"[A-Za-z].*(?:\b[A-Z]{2}\.?\s*\d{5}(?:-\d{4})?|,\s*\d{5}(?:-\d{4})?"
    r"|(?<![A-Za-z0-9_])(?:%s)\.?)\s*$" % "|".join(WDATA_ADDRESS_STATES), re.I)
# Faceplate ID and Patch Panel (e.g. G296B-D002-W1 / 244-D002-W1) should both end
# with W1 (the W1 label; "-W1" or " W1"), and normally carry the same drop number
# (D002).  Anything else is a warning to go and check.  The columns are found by
# their row-4 headers; set a letter here to use a fixed column instead.
WDATA_FACEPLATE_COL = None
WDATA_PATCH_PANEL_COL = None
WDATA_DROP_SUFFIX = "W1"
WDATA_TAG_CELL = "P5"            # network tag: borough + 1 (odd rack ID) / 2 (even rack ID)
WDATA_RACK_CELL = "A2"           # rack ID, e.g. 26Q216
BOROUGHS = OrderedDict([("Q", "Queens"), ("B", "Brooklyn"), ("M", "Manhattan"),
                        ("R", "Staten Island"), ("X", "Bronx")])
# exact spelling of the network tag (before the 1 / 2); the client wants a capital I
# in statenIsland, everything else lower case
NETWORK_TAGS = {"Q": "queens", "B": "brooklyn", "M": "manhattan", "R": "statenIsland", "X": "bronx"}

# ---- Wireless_Equipment_List ------------------------------------------------
WEQUIP_MODEL_COL = "B"
WEQUIP_DESC_COL = "C"
WEQUIP_QTY_COLS = ("D", "E")
# (part number prefix, text the description must contain, name used in
#  Wireless_Design_Data column L).  A design name of None = line is ignored.
WIRELESS_MAP = [
    ("MR46E-HW",      "",            "MR46E"),
    ("MR56-HW",       "",            "MR56"),
    ("MR57-HW",       "",            "MR57"),
    ("MR86-HW_Omni",  "",            "MR86-Omni"),
    ("MR86-HW_Patch", "",            "MR86-Patch"),
    ("CW9176D1-CFG",  "Old IPSchema", None),
    ("CW9176D1-CFG",  "IPSchema2",   "Cisco 9176"),
    ("CW9178I-CFG",   "Old IPSchema", None),
    ("CW9178I-CFG",   "IPSchema2",   "Cisco 9178"),
]

# ---- POS --------------------------------------------------------------------
POS_PORT_COL = "G"
POS_X_COL = "H"

# ---- Video Servers & Consoles -----------------------------------------------
# (label, X# cell, port cell, regex matched against the Notes IPDVS component)
VIDEO_SPLIT_CELLS = [
    ("Server 1 NIC", "E8",  "E9",  r"(server|srv)\s*1\b.*nic|nic.*(server|srv)\s*1\b"),
    ("Server 1 IMM", "E11", "E12", r"(server|srv)\s*1\b.*imm|imm.*(server|srv)\s*1\b"),
    ("Server 2 NIC", "F8",  "F9",  r"(server|srv)\s*2\b.*nic|nic.*(server|srv)\s*2\b"),
    ("Server 2 IMM", "F11", "F12", r"(server|srv)\s*2\b.*imm|imm.*(server|srv)\s*2\b"),
    ("UPS 1",        "E14", "E15", r"\bups(\s*1)?\b"),
]
# (label, cell holding "X#/port", regex matched against the Notes component)
VIDEO_COMBINED_CELLS = [
    ("MVS 1", "E28", r"\bmvs\s*1\b"),
    ("MVS 2", "E29", r"\bmvs\s*2\b"),
    ("MVS 3", "E30", r"\bmvs\s*3\b"),
]
# Notes IPDVS components that belong on the Video tab.  Anything else (VPU1,
# encoders, ...) is listed on the camera tab, so it isn't expected here.
VIDEO_TAB_COMPONENTS = r"server|srv|\bnic|\bimm|\bups|\bmvs|viewing|workstation|console"
# Tabs searched for a "Switch Name" / "Switch Port" header; every port listed
# under it must be IOT_IPDVS in Drop_List column K.
SWITCH_TABLE_SHEETS = ["video", "camera"]
SWITCH_TABLE_HEADER_ROWS = 40    # how far down to look for the header
# Also require the fixed Video cells above to be IOT_IPDVS in Drop_List?
VIDEO_FIXED_CELLS_MUST_BE_IPDVS = True
# Camera names: a Drop_List description (column P) that starts with a camera
# number like "C1-12" ("C1-12 Interior camera - hallway") must match the camera
# name in column A of the camera tab ("CB-03" counts too), comparing the first CAMERA_NAME_CHARS
# characters (up to the first space).  Other descriptions (MAC addresses,
# camera models, ...) aren't compared.  Differences are warnings, since naming
# varies by site.
CAMERA_NAME_COL = "A"
CAMERA_NAME_CHARS = 5
CAMERA_DESC_RE = re.compile(r"^\s*[A-Za-z]{1,2}\d{0,3}\s*-\s*\d{1,3}(?![0-9])")

# ---- Wireless_Design_Data column A fix (runs before the checks) -------------
# Column A from row 5 down is converted to real numbers (text '3' -> 3) and
# formatted "0".  Turned on/off with the box in the window (saved setting).
WDATA_FIX_COL = "A"
WDATA_FIX_FIRST_ROW = 5
WDATA_FIX_TITLE = "Wireless_Design_Data column %s fix" % WDATA_FIX_COL

# ---- DOE QA script (offered after the checks) -------------------------------
QA_SCRIPT_NAME = "QA_Automation_03_17v3.py"
# Where the chosen QA folder is remembered between runs
SETTINGS_FILE = os.path.join(os.path.expanduser("~"), ".pab_checker_settings.json")

# ---- Restricted features ----------------------------------------------------
# Windows usernames (the login name, not the display name) that see the
# restricted features.  Upper/lower case doesn't matter.  To add someone, add
# their username to this list, then push and rebuild the exe.  They can find
# their username by typing  echo %USERNAME%  in Command Prompt.
SPECIAL_USERS = [
    "lli",
]

# =============================================================================
# GENERIC HELPERS
# =============================================================================

# The X# token of a hostname: X5, X1, and for a pair of cores X1-A / X1-B
X_TOKEN = r"X\d+[A-Za-z]?(?:-[A-Za-z](?![A-Za-z0-9]))?"
HOST_RE = re.compile(
    r"(?<![A-Za-z0-9_\-])"
    r"([A-Za-z0-9\-]+(?:_[A-Za-z0-9\-]+)*?_" + X_TOKEN + r"(?![A-Za-z0-9])"
    r"(?:_[A-Za-z0-9\-]+)*)"
)


def col(letter):
    """'A' -> 1, 'AA' -> 27"""
    n = 0
    for ch in letter.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def col_letter(n):
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def a1(r, c):
    return "%s%d" % (col_letter(c), r)


def cell_rc(addr):
    m = re.match(r"^([A-Za-z]+)(\d+)$", addr)
    return int(m.group(2)), col(m.group(1))


# Excel error values.  Through COM they arrive as large negative numbers
# (-2146828288 + code); openpyxl and text copies give the '#N/A' style text.
EXCEL_ERRORS = {2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?",
                2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2046: "#CONNECT!",
                2047: "#BLOCKED!", 2048: "#UNKNOWN!", 2049: "#FIELD!", 2050: "#CALC!"}


def excel_error(v):
    """'#N/A' etc. when the cell holds an Excel error, otherwise None."""
    if isinstance(v, int) and not isinstance(v, bool) and -2146828288 <= v <= -2146826000:
        return EXCEL_ERRORS.get(v + 2146828288, "#ERROR")
    if isinstance(v, str):
        t = v.strip().upper()
        if t in EXCEL_ERRORS.values() or t in ("#N/A!", "#ERROR"):
            return t
    return None


def clean(v):
    """Cell value -> tidy string ('' for empty)."""
    if v is None:
        return ""
    if excel_error(v):
        return excel_error(v)
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, datetime.datetime):
        return "%d/%d/%d" % (v.month, v.day, v.year)
    if isinstance(v, float):
        if v != v or v in (float("inf"), float("-inf")):
            return ""
        return str(int(v)) if v == int(v) else str(v)
    if isinstance(v, int):
        return str(v)
    return re.sub(r"\s+", " ", str(v).replace("\xa0", " ")).strip()


def norm(v):
    """Lower-case alphanumerics only - for forgiving text comparison."""
    return re.sub(r"[^a-z0-9]", "", clean(v).lower())


def num(v):
    """None if blank, a number if numeric, otherwise the text itself."""
    t = clean(v)
    if t == "":
        return None
    try:
        f = float(t)
        return int(f) if f.is_integer() else f
    except ValueError:
        return t


def is_blank(v):
    n = num(v)
    return n is None or n == 0


def qty(d, e):
    """Total quantity for a row: column D (existing) + column E (needed)."""
    total = 0
    for v in (d, e):
        n = num(v)
        if isinstance(n, (int, float)):
            total += n
    return total


def parse_port(v):
    """41, '41', 'Gi1/0/41', 'Port 41' -> 41 ; None when there is no number."""
    nums = re.findall(r"\d+", clean(v))
    return int(nums[-1]) if nums else None


def port_is_simple(v):
    return bool(re.fullmatch(r"\d+", clean(v)))


def parse_x(v):
    """'X5', 'x 5', 5, or a full hostname -> 5"""
    t = clean(v)
    if not t:
        return None
    m = HOST_RE.search(t)
    if m:
        return host_x(m.group(1))
    m = re.search(r"(?<![A-Za-z0-9])X\s*(\d+)", t, re.I)
    if m:
        return int(m.group(1))
    if re.fullmatch(r"\d+", t):
        return int(t)
    return None


def host_x(host):
    m = re.search(r"_X(\d+)[A-Za-z]?(?![A-Za-z0-9])", host, re.I)
    return int(m.group(1)) if m else None


def host_xid(host):
    """X# plus any -A / -B core suffix: '..._X1-A_RM-338' -> '1-A', '..._X5_..' -> '5'."""
    m = re.search(r"_X(\d+[A-Za-z]?(?:-[A-Za-z])?)(?![A-Za-z0-9])", host, re.I)
    return m.group(1).upper() if m else None


def host_model(host):
    """Token immediately before the X# token, e.g. C9300X."""
    toks = host.split("_")
    for i, t in enumerate(toks):
        if re.fullmatch(X_TOKEN, t, re.I):
            return toks[i - 1].upper() if i >= 2 else ""
    return ""


def host_room(host):
    """'..._RM-232' -> '232' ('' when the hostname has no room token)."""
    toks = host.split("_")
    for i, t in enumerate(toks):
        if re.fullmatch(X_TOKEN, t, re.I):
            rest = "_".join(toks[i + 1:])
            return re.sub(r"^(RM|ROOM)[\-_ ]*", "", rest, flags=re.I)
    return ""


def parse_switch_port(v):
    """
    'HOST / 41', 'HOST/41', 'HOST \\ 41', 'X5/13', 'X5 / 13'
    -> dict(raw, host, x, port)   (host is upper-cased; None when only X# given)
    """
    t = clean(v)
    res = {"raw": t, "host": None, "x": None, "port": None, "xid": None}
    if not t:
        return res
    m = HOST_RE.search(t)
    if m:
        res["host"] = m.group(1).upper()
        res["x"] = host_x(res["host"])
        res["xid"] = host_xid(res["host"])
        nums = re.findall(r"\d+", t[m.end():])
        res["port"] = int(nums[-1]) if nums else None
        return res
    m = re.search(r"(?<![A-Za-z0-9])X\s*(\d+)(?:\s*-\s*([A-Za-z]))?\s*[/\\]\s*[A-Za-z]*\s*(\d+(?:/\d+)*)",
                  t, re.I)
    if m:
        res["x"] = int(m.group(1))
        res["xid"] = m.group(1) + ("-" + m.group(2).upper() if m.group(2) else "")
        res["port"] = int(m.group(3).split("/")[-1])
    return res


def norm_vlan(v):
    t = clean(v)
    m = re.fullmatch(r"(?:vlan)?\s*(\d+)", t, re.I)
    return m.group(1) if m else re.sub(r"\s+", "", t.upper())


MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def parse_date(v):
    """Excel date / serial / text containing a date -> datetime.date or None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime.datetime) or isinstance(v, datetime.date):
        try:
            return datetime.date(v.year, v.month, v.day)
        except Exception:
            return None
    if isinstance(v, (int, float)):
        if 30000 < v < 80000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))
        return None
    t = clean(v)
    try:
        m = re.search(r"(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})", t)
        if m:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        m = re.search(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", t)
        if m:
            y = int(m.group(3))
            y += 2000 if y < 100 else 0
            return datetime.date(y, int(m.group(1)), int(m.group(2)))
        m = re.search(r"([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})", t)
        if m and m.group(1)[:3].lower() in MONTHS:
            return datetime.date(int(m.group(3)), MONTHS[m.group(1)[:3].lower()], int(m.group(2)))
        m = re.search(r"(\d{1,2})\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})", t)
        if m and m.group(2)[:3].lower() in MONTHS:
            return datetime.date(int(m.group(3)), MONTHS[m.group(2)[:3].lower()], int(m.group(1)))
    except ValueError:
        pass
    return None


def close_match(name, candidates):
    hit = difflib.get_close_matches(name, list(candidates), n=1, cutoff=0.93)
    return hit[0] if hit else None


class Grid:
    """A sheet as a plain 2-D block of values, addressed 1-based like Excel."""

    def __init__(self, name, rows):
        self.name = name
        self.rows = [list(r) for r in rows]
        self.hidden = []         # (visible value, hidden value) under merged cells
        self.merges = {}         # (row, col) of a merged block's top-left -> (rows, cols)
        self.nrows = len(self.rows)
        self.ncols = max((len(r) for r in self.rows), default=0)

    def get(self, r, c):
        if 1 <= r <= self.nrows and 1 <= c <= len(self.rows[r - 1]):
            return self.rows[r - 1][c - 1]
        return None

    def text(self, r, c):
        return clean(self.get(r, c))

    def at(self, addr):
        r, c = cell_rc(addr)
        return self.get(r, c)

    def row_cells(self, r):
        """[(col, text)] for the non-empty cells of a row."""
        if not (1 <= r <= self.nrows):
            return []
        out = []
        for c, v in enumerate(self.rows[r - 1], 1):
            t = clean(v)
            if t:
                out.append((c, t))
        return out


class Report:
    """ERROR / WARN are issues.  NOTE lines are the few summary lines worth
    keeping on screen.  A tab with no issues prints 'No issues found'."""

    def __init__(self):
        self.items = []          # (tab, level, message)
        self.footer = []         # (title, [lines]) printed after every tab

    @staticmethod
    def plain(msg):
        """Message without the **bold** markers (terminal, copied text)."""
        return msg.replace("**", "")

    @staticmethod
    def _tidy(msg):
        # a message ending in a question ('did you mean X?') gets no extra full stop
        return re.sub(r"([?!])\.(\s*)$", r"\1\2", msg)

    def error(self, tab, msg):
        self.items.append((tab, "ERROR", self._tidy(msg)))

    def warn(self, tab, msg):
        self.items.append((tab, "WARN", self._tidy(msg)))

    def note(self, tab, msg):
        self.items.append((tab, "NOTE", self._tidy(msg)))

    def count(self, level):
        return sum(1 for i in self.items if i[1] == level)

    def sections(self, tab_order):
        """[(tab, [(level, message)] errors first, then warnings, then notes)]"""
        tabs = list(tab_order) + [t for t in dict.fromkeys(i[0] for i in self.items)
                                  if t not in tab_order]
        out = []
        for tab in tabs:
            mine = [i for i in self.items if i[0] == tab]
            out.append((tab, [(lv, msg) for level in ("ERROR", "WARN", "NOTE")
                              for _, lv, msg in mine if lv == level]))
        return out

    def render(self, tab_order):
        lines = ["SUMMARY: %d error(s), %d warning(s)" % (self.count("ERROR"), self.count("WARN"))]
        tags = {"ERROR": "[ERROR] ", "WARN": "[WARN ] ", "NOTE": ""}
        for tab, items in self.sections(tab_order):
            lines += ["", "=" * 78, tab, "=" * 78]
            lines += [tags[lv] + self.plain(msg) for lv, msg in items]
            if not any(lv in ("ERROR", "WARN") for lv, _ in items):
                lines.append("No issues found in %s." % tab)
        for title, body in self.footer:
            lines += ["", "=" * 78, title, "=" * 78] + list(body)
        return "\n".join(lines)


# =============================================================================
# NOTES
# =============================================================================

def _section_title(text):
    """Return the canonical section name if `text` is one of the titles."""
    if not text or len(text) > 45:
        return None
    for name, aliases in NOTES_SECTIONS.items():
        for alias in aliases:
            pat = r"^\s*" + r"[\s_\-]*".join(re.escape(w) for w in alias.split()) + r"(?![A-Za-z])"
            if re.match(pat, text, re.I):
                return name
    return None


def _title_at(g, r, c):
    """Title cell = a known title sitting alone on its row."""
    name = _section_title(g.text(r, c))
    if name and len(g.row_cells(r)) == 1:
        return name
    return None


def find_latest_design_notes(g, rep):
    T = "Notes"
    hits = []
    for r in range(1, g.nrows + 1):
        for c in (1, 2):
            t = g.text(r, c)
            if "design notes" in t.lower() and len(t) <= 45:
                d = parse_date(t)
                if d is None:
                    for cc in range(1, min(g.ncols, 6) + 1):
                        if cc != c:
                            d = parse_date(g.get(r, cc))
                            if d:
                                break
                hits.append((r, d))
                break
    if not hits:
        rep.warn(T, "No 'Design Notes' heading found in column A/B - the whole sheet was used.")
        return 1, g.nrows, None
    dated = [h for h in hits if h[1]]
    if dated:
        chosen = max(dated, key=lambda h: (h[1], h[0]))
        if len(dated) < len(hits):
            rep.warn(T, "Some 'Design Notes' headings have no readable date (rows %s); they were "
                        "ignored when picking the latest." %
                     ", ".join(str(h[0]) for h in hits if not h[1]))
    else:
        chosen = hits[-1]
        rep.warn(T, "No readable date beside any 'Design Notes' heading - used the last one "
                    "on the sheet (row %d)." % chosen[0])
    later = [h[0] for h in hits if h[0] > chosen[0]]
    end = (min(later) - 1) if later else g.nrows
    if later and chosen[0] != max(h[0] for h in hits):
        rep.warn(T, "The latest-dated Design Notes section is not the lowest one on the page.")
    return chosen[0], end, chosen[1]


def parse_notes_sections(g, start, end, rep):
    """Section 1: Apple Cache, LONWorks, ... -> list of entries."""
    T = "Notes"
    entries = []
    exp_col = col(NOTES_EXPECTED_TITLE_COL)
    for r in range(start, end + 1):
        for c, _ in g.row_cells(r):
            name = _title_at(g, r, c)
            if not name:
                continue
            if c != exp_col:
                rep.warn(T, "Section '%s' title is in column %s (row %d); expected column %s."
                         % (name, col_letter(c), r, NOTES_EXPECTED_TITLE_COL))
            # header row: Component | Old Switch / Port | New Switch / Port | VLAN
            comp_c, new_c, vlan_c, first = c, c + NOTES_NEW_SWITCH_OFFSET, c + NOTES_VLAN_OFFSET, r + 1
            old_c = None
            for hr in (r + 1, r + 2):
                cells = g.row_cells(hr)
                if any("component" in t.lower() for _, t in cells):
                    for cc, t in cells:
                        tl = t.lower()
                        if "component" in tl:
                            comp_c = cc
                        elif "new" in tl:
                            new_c = cc
                        elif "old" in tl:
                            old_c = cc
                        elif "vlan" in tl:
                            vlan_c = cc
                    first = hr + 1
                    break
            found = 0
            for rr in range(first, end + 1):
                comp = g.text(rr, comp_c)
                new_raw = g.text(rr, new_c)
                if not comp and not new_raw:
                    break
                if _title_at(g, rr, comp_c) or norm(comp) in ("oldswitches", "newswitches"):
                    break
                found += 1
                sp = parse_switch_port(new_raw)
                entries.append({
                    "section": name, "component": comp, "row": rr,
                    "cell": a1(rr, new_c), "raw": new_raw,
                    "old_raw": g.text(rr, old_c) if old_c else None,
                    "host": sp["host"], "x": sp["x"], "xid": sp["xid"], "port": sp["port"],
                    "vlan": norm_vlan(g.get(rr, vlan_c)), "vlan_raw": g.text(rr, vlan_c),
                })
    return entries


def parse_notes_switches(g, start, end, rep):
    """Section 2: MDF / IDFn / labs -> Old Switches / New Switches lists."""
    switches = []
    loc, mode, mcol, last_marker = None, None, None, None
    for r in range(start, end + 1):
        cells = g.row_cells(r)
        marker = None
        for c, t in cells:
            n = norm(t)
            if n in ("oldswitches", "oldswitch"):
                marker = ("old", c)
            elif n in ("newswitches", "newswitch"):
                marker = ("new", c)
            if marker:
                break
        if marker:
            mode, mcol = marker
            # 'New Switches' straight after an 'Old Switches' list belongs to the
            # same closet; otherwise the closet name sits just above the heading
            same_closet = mode == "new" and last_marker == "old"
            last_marker = mode
            for up in (() if same_closet else (r - 1, r - 2)):
                above = g.text(up, mcol)
                if above:
                    if (not HOST_RE.search(g.text(up, mcol + 1))
                            and norm(above) not in ("oldswitches", "newswitches")):
                        loc = above
                    break
                if g.row_cells(up):
                    break
            continue
        if not mode:
            continue
        host, hcol = None, None
        for c, t in cells:
            if c > mcol:
                m = HOST_RE.search(t)
                if m:
                    host, hcol = m.group(1).upper(), c
                    break
        if not host:
            # a device name without an X# (e.g. '10X306_C9300X_48HXN') beside a label
            t = g.text(r, mcol + 1)
            if g.text(r, mcol) and re.fullmatch(r"[A-Za-z0-9\-]+(?:_[A-Za-z0-9\-]+)+", t):
                host, hcol = t.upper(), mcol + 1
                if mode == "new":
                    rep.warn("Notes", "Row %d in %s: '%s' has no X# in its hostname." % (r, loc or "?", t))
        if not host:
            # A text-only row inside a block.  Normally it is the next closet's
            # name (followed by 'Old Switches').  If switches follow it directly,
            # the 'Old Switches' / 'New Switches' heading was overwritten.
            title = g.text(r, mcol)
            if mode == "new" and NOTES_EMPTY_SLOT_RE.match(title) and len(g.row_cells(r)) == 1:
                continue                         # an empty slot ('Core X1-B', 'Access Switch 5')
            if not title or not _hosts_follow(g, r, mcol, end):
                mode = None                      # block finished
                continue
            if mode == "old":
                mode = "new"
                rep.warn("Notes", "Row %d in %s reads '%s' where the 'New Switches' heading should be. "
                                  "The switches below it were treated as New Switches - please fix the heading."
                         % (r, loc or "the switch list", title))
            else:
                loc = title
                rep.warn("Notes", "Row %d: '%s' is followed by switches without an 'Old Switches' / "
                                  "'New Switches' heading. They were treated as New Switches for '%s'."
                         % (r, title, title))
            continue
        if hcol != mcol + 1:
            rep.warn("Notes", "Row %d: hostname %s is in column %s; expected column %s."
                     % (r, host, col_letter(hcol), col_letter(mcol + 1)))
        switches.append({
            "loc": loc or "UNKNOWN", "kind": mode, "label": g.text(r, mcol),
            "host": host, "status": g.text(r, hcol + 1), "row": r,
            "x": host_x(host), "model": host_model(host), "room": host_room(host),
        })
    return switches


def _hosts_follow(g, r, mcol, end):
    """True when the next non-empty row after r holds a hostname (not a heading)."""
    for rr in range(r + 1, min(end, r + 3) + 1):
        cells = g.row_cells(rr)
        if not cells:
            continue
        if any(norm(t) in ("oldswitches", "oldswitch", "newswitches", "newswitch") for _, t in cells):
            return False
        return any(c > mcol and HOST_RE.search(t) for c, t in cells)
    return False


def loc_type(name):
    n = norm(name)
    if n.startswith("mdf"):
        return "MDF"
    if n.startswith("idf"):
        return "IDF"
    return "OTHER"


def is_access(sw):
    return sw["x"] not in CORE_X_NUMBERS


def model_breakdown(switches):
    """[(8) C9300X & (1) C9500]-style text for a list of switches."""
    c = Counter(s["model"] or "unknown model" for s in switches)
    return " & ".join("(%d) %s" % (n, m) for m, n in c.most_common())


def is_new_access_model(sw):
    """Any switch in a 'New Switches' list whose hostname model is C9300X,
    whatever its status says."""
    return sw["model"].startswith(ACCESS_MODEL)


def parse_notes(g, rep):
    T = "Notes"
    start, end, date = find_latest_design_notes(g, rep)
    entries = parse_notes_sections(g, start, end, rep)
    switches = parse_notes_switches(g, start, end, rep)
    new = [s for s in switches if s["kind"] == "new"]
    old = [s for s in switches if s["kind"] == "old"]

    new_hosts = OrderedDict()
    for s in new:
        if s["host"] in new_hosts:
            rep.error(T, "New switch %s is listed more than once (rows %d and %d)."
                      % (s["host"], new_hosts[s["host"]]["row"], s["row"]))
        else:
            new_hosts[s["host"]] = s
    by_x, by_xid = defaultdict(list), defaultdict(list)
    for s in new_hosts.values():
        if s["x"] is not None:
            by_x[s["x"]].append(s["host"])
            by_xid[host_xid(s["host"])].append(s["host"])
    for xid, hosts in by_xid.items():
        if len(hosts) > 1:
            rep.error(T, "X%s is used by more than one new switch: %s" % (xid, ", ".join(hosts)))

    locs = OrderedDict()
    for s in new_hosts.values():
        L = locs.setdefault(s["loc"], {"type": loc_type(s["loc"]), "switches": [], "rooms": set()})
        L["switches"].append(s)
        if s["room"]:
            L["rooms"].add(s["room"].upper())
            tail = re.search(r"(\d+[A-Za-z]?)$", s["room"])     # LAB-224 -> 224
            if tail:
                L["rooms"].add(tail.group(1).upper())
    if not new:
        rep.error(T, "No 'New Switches' blocks were found in the latest Design Notes section.")
    else:
        rep.note(T, "New switches per location: " + "; ".join(
            "%s = %d (%d access, %s)" % (
                name, len(L["switches"]), sum(1 for s in L["switches"] if is_access(s)),
                model_breakdown(L["switches"]))
            for name, L in locs.items()))

    # every switch marked reused on the Old side must be marked reused on the New side
    def reused(lst):
        return [s for s in lst if re.search(r"re-?\s*used?", s["status"], re.I)]
    old_r, new_r = reused(old), reused(new_hosts.values())
    if len(old_r) != len(new_r):
        rep.error(T, "'Reconfigured and Reused' count does not match: %d under Old Switches (%s), "
                     "%d under New Switches (%s)."
                  % (len(old_r), ", ".join("%s: %s" % (s["loc"], s["host"]) for s in old_r) or "none",
                     len(new_r), ", ".join("%s: %s" % (s["loc"], s["host"]) for s in new_r) or "none"))

    # internal consistency of Section 1 against Section 2
    for e in entries:
        ref = "%s / %s" % (e["section"], e["component"])
        if norm(e["raw"]) in NOTES_SKIP_VALUES:
            e["skip"] = True
            continue
        e["skip"] = False
        if e["x"] is None or e["port"] is None:
            rep.error(T, "%s: could not read a switch and port from '%s'." % (ref, e["raw"]))
            e["skip"] = True
            continue
        if e["host"] is None:
            xid = e.get("xid") or str(e["x"])
            hosts = by_xid.get(xid, []) if "-" in xid else by_x.get(e["x"], [])
            if len(hosts) == 1:
                e["host"] = hosts[0]
            elif len(hosts) > 1:
                rep.error(T, "%s: X%s matches more than one new switch (%s) - say which one, e.g. X%s-A."
                          % (ref, xid, ", ".join(hosts), xid))
            else:
                rep.error(T, "%s: X%s does not match any new switch." % (ref, xid))
        elif new_hosts and e["host"] not in new_hosts:
            hint = close_match(e["host"], new_hosts)
            rep.error(T, "%s: %s is not in any 'New Switches' list%s."
                      % (ref, e["host"], " - did you mean %s?" % hint if hint else ""))
        if not e["vlan"]:
            rep.warn(T, "%s: no VLAN listed." % ref)
    seen = {}
    for e in entries:
        if e["skip"]:
            continue
        key = (e["host"] or "X%s" % e["x"], e["port"])
        if key in seen:
            rep.error(T, "%s port %s is assigned twice: '%s / %s' (row %d) and '%s / %s' (row %d)."
                      % (key[0], key[1], seen[key]["section"], seen[key]["component"],
                         seen[key]["row"], e["section"], e["component"], e["row"]))
        else:
            seen[key] = e

    # firewall model being installed (e.g. 'FPR3130' from '19B302-FPR3130'),
    # taken from the rows under 'New Device' in the latest Design Notes
    new_fw, any_fw, under_new = [], [], False
    for r in range(start, end + 1):
        cells = g.row_cells(r)
        names = [norm(t) for _, t in cells]
        if "newdevice" in names:
            under_new = True
        elif "olddevice" in names or not cells:
            under_new = False
        for _, t in cells:
            for m in re.finditer(r"FPR\s*-?\s*(\d{4})", t, re.I):
                (new_fw if under_new else any_fw).append("FPR" + m.group(1))
    firewall = (new_fw or any_fw or [None])[-1]

    return {"start": start, "end": end, "date": date, "entries": entries, "firewall": firewall,
            "switches": switches, "new": new, "old": old, "new_hosts": new_hosts,
            "old_hosts": OrderedDict((s["host"], s) for s in old),
            "by_x": by_x, "locs": locs}


# =============================================================================
# NETWORK_DIAGRAM
# =============================================================================

def _find_label(g, r0, c0, word, row_span, col_span):
    best = None
    for r in range(r0 + row_span[0], r0 + row_span[1] + 1):
        for c in range(max(1, c0 + col_span[0]), c0 + col_span[1] + 1):
            n = norm(g.text(r, c))
            if word in n and not (word == "sfpsused" and "qsfp" in n):
                cand = (r - r0, abs(c - c0), r, c)
                if best is None or cand < best:
                    best = cand
    return (best[2], best[3]) if best else None


def _value_right_of(g, r, c, reach=14):
    for cc in range(c + 1, c + reach + 1):
        t = g.text(r, cc)
        if not t:
            continue
        if HOST_RE.search(t) or "used" in t.lower():
            return None
        return num(g.get(r, cc))
    return None


def parse_diagram(g, rep):
    T = "Network_Diagram"
    if g.hidden:
        rep.warn(T, "Hidden data detected underneath %d merged cell(s). Only the visible (first) "
                    "value was used; the hidden values were ignored. To see the hidden data, select "
                    "the merged cell and unmerge it (Home > Merge & Center).\n%s"
                 % (len(g.hidden), "\n".join("          %s  - hidden underneath: %s" % p for p in g.hidden)))
    instances = []
    claimed = {}
    for r in range(DIAGRAM_FIRST_ROW, g.nrows + 1):
        for c, t in g.row_cells(r):
            for m in HOST_RE.finditer(t):
                host = m.group(1).upper()
                inst = {"host": host, "cell": a1(r, c), "sfps": None, "ports": None, "qsfps": None,
                        "x": host_x(host), "model": host_model(host)}
                sfp = _find_label(g, r, c, "sfpsused", (1, 3), (-2, 6))
                anchor = sfp or (r, c)
                if sfp:
                    if sfp in claimed:
                        inst["shared"] = claimed[sfp]
                    else:
                        claimed[sfp] = inst["cell"]
                        inst["sfps"] = _value_right_of(g, sfp[0], sfp[1])
                        inst["has_block"] = True
                prt = _find_label(g, anchor[0], anchor[1], "portsused", (1, 3), (-1, 1) if sfp else (-2, 6))
                if prt and inst.get("has_block"):
                    inst["has_ports_label"] = True
                    inst["ports"] = _value_right_of(g, prt[0], prt[1])
                qsfp = _find_label(g, anchor[0], anchor[1], "qsfpsused", (1, 3), (-1, 1)) if sfp else None
                if qsfp and inst.get("has_block"):           # X1 cores
                    inst["has_qsfps_label"] = True
                    inst["qsfps"] = _value_right_of(g, qsfp[0], qsfp[1])
                instances.append(inst)
    _diagram_fiber_labels(g, instances)
    hosts = OrderedDict()
    for i in instances:
        hosts.setdefault(i["host"], []).append(i)
    for host, lst in hosts.items():
        blocks = [i for i in lst if i.get("has_block")]
        if not blocks:
            rep.warn(T, "%s: no 'SFPs Used' / 'Ports Used' block found beneath it." % host)
            continue
        if len(blocks) > 1:
            rep.warn(T, "%s appears on the diagram %d times." % (host, len(blocks)))
        for b in blocks:
            if not isinstance(b["sfps"], (int, float)):
                rep.error(T, "%s: 'SFPs Used' has no number beside it." % host)
            # core switches list QSFPs instead of Ports Used - only checked when present
            if b.get("has_ports_label") and not isinstance(b["ports"], (int, float)):
                rep.error(T, "%s: 'Ports Used' has no number beside it." % host)
            if b.get("has_qsfps_label") and not isinstance(b["qsfps"], (int, float)):
                rep.error(T, "%s: 'QSFPs Used' has no number beside it." % host)
    return {"instances": instances, "hosts": hosts}


PAIRS_RE = re.compile(r"(\d+)\s*pairs?\b", re.I)


def _diagram_fiber_labels(g, instances):
    """Attach the '# pair(s)' label beside each switch (inst['pairs']) and, for
    the X1, the link down to X0 (inst['x0_link'])."""
    cands = {}                                   # (row, col) -> number of pairs
    for r in range(DIAGRAM_FIRST_ROW, g.nrows + 1):
        for c, t in g.row_cells(r):
            m = PAIRS_RE.search(t)
            if m and "run" not in t.lower():
                cands[(r, c)] = int(m.group(1))
    taken = set()
    for inst in instances:
        if not inst.get("has_block"):
            continue
        r, c = cell_rc(inst["cell"])
        w = g.merges.get((r, c), (1, DIAGRAM_HOST_WIDTH))[1] if g.merges else DIAGRAM_HOST_WIDTH
        inst["end_col"] = c + w - 1
        best = None
        for (pr, pc), n in cands.items():
            if (pr, pc) in taken or not (1 <= pr - r <= 3):
                continue
            if 1 <= c - pc <= 8:
                d = c - pc
            elif 1 <= pc - inst["end_col"] <= 6:
                d = pc - inst["end_col"]
            else:
                continue
            if best is None or (pr - r, d) < best[0]:
                best = ((pr - r, d), (pr, pc), n)
        if best:
            taken.add(best[1])
            inst["pairs"], inst["pairs_cell"] = best[2], a1(*best[1])
        if inst["x"] == 1:
            texts = []
            for rr in range(r + 1, r + DIAGRAM_X0_LINK_ROWS + 1):
                for off in DIAGRAM_X0_LINK_COLS:
                    t = g.text(rr, inst["end_col"] + off)
                    if t and "run" not in t.lower() and not HOST_RE.search(t):
                        texts.append((a1(rr, inst["end_col"] + off), t))
            if texts:
                joined = " ".join(t for _, t in texts)
                nums = [int(m.group(1)) for _, t in texts for m in [PAIRS_RE.search(t) or
                        re.search(r"(\d+)\s*(dac|fiber|fibre)", t, re.I)] if m]
                inst["x0_link"] = {"cell": texts[0][0], "text": " / ".join(t for _, t in texts),
                                   "kind": "DAC" if re.search(r"\bdac\b", joined, re.I) else "fiber",
                                   "count": nums[0] if nums else None}


def check_diagram_vs_notes(notes, diagram, rep):
    T = "Network_Diagram"
    nh, dh = notes["new_hosts"], diagram["hosts"]
    for h in nh:
        if h not in dh:
            rep.error(T, "%s (Notes %s) is not on the diagram." % (h, nh[h]["loc"]))
    for h in dh:
        if h in nh:
            continue
        if h in notes["old_hosts"]:
            rep.error(T, "%s is an OLD switch in Notes (status '%s') but is on the diagram."
                      % (h, notes["old_hosts"][h]["status"]))
        else:
            hint = close_match(h, nh)
            rep.error(T, "%s is on the diagram but not in the Notes 'New Switches' lists%s."
                      % (h, " - possible typo of %s" % hint if hint else ""))


# =============================================================================
# DROP_LIST
# =============================================================================

def parse_drop(g, rep):
    T = "Drop_List"
    pc, vc, kc, wc = col(DROP_PORT_COL), col(DROP_VLAN_COL), col(DROP_TYPE_COL), col(DROP_WIRELESS_COL)
    dc = col(DROP_NUMBER_COL)
    devices = OrderedDict()
    cur = None
    for r in range(1, g.nrows + 1):
        cells = g.row_cells(r)
        if not cells:
            continue
        m = HOST_RE.search(cells[0][1])
        if m and len(cells) <= 2:                       # merged hostname row
            host = m.group(1).upper()
            if host in devices:
                rep.error(T, "%s has more than one header row (rows %d and %d)."
                          % (host, devices[host]["row"], r))
            cur = devices.setdefault(host, {"host": host, "row": r, "ports": defaultdict(list),
                                            "x": host_x(host), "model": host_model(host),
                                            "used_ports": 0, "used_sfps": 0, "used_qsfps": 0})
            continue
        if cur is None:
            continue
        # used = something in Drop Number (unused ports show 0 from a formula);
        # plain numbered ports are copper, anything else (Te1/1/1, 1_C9300X-NM-8Y_1,
        # Twe1/0/1) is a modular / SFP port, and Hu1/0/49 / Fo1/1/1 is a QSFP port
        if g.text(r, pc) and g.text(r, dc) and num(g.get(r, dc)) != 0:
            if port_is_simple(g.get(r, pc)):
                cur["used_ports"] += 1
            elif DROP_QSFP_PORT_RE.match(g.text(r, pc)):
                cur["used_qsfps"] += 1
            else:
                cur["used_sfps"] += 1
        port = parse_port(g.get(r, pc))
        if port is None:
            continue
        cur["ports"][port].append({
            "row": r, "port": port, "port_raw": g.text(r, pc),
            "simple": port_is_simple(g.get(r, pc)),
            "vlan": norm_vlan(g.get(r, vc)), "vlan_raw": g.text(r, vc),
            "k": g.text(r, kc), "p": g.text(r, wc), "dropno": g.text(r, dc),
        })
    by_x = defaultdict(list)
    for h, d in devices.items():
        if d["x"] is not None:
            by_x[d["x"]].append(h)
        for port, rows in d["ports"].items():
            simple = [x for x in rows if x["simple"]]
            if len(simple) > 1:
                rep.error(T, "%s port %d is listed %d times (rows %s)."
                          % (h, port, len(simple), ", ".join(str(x["row"]) for x in simple)))
    # POS ports (by the label in column P) and the X1 core's access uplinks
    pos_re = re.compile(r"\s*(%s)('s)?(\s+[A-Za-z']+)*\s*" % "|".join(re.escape(l) for l in DROP_POS_LABELS), re.I)
    pos = {}
    for h, d in devices.items():
        for port, rows in d["ports"].items():
            for x in rows:
                if (x["simple"] and d["x"] is not None and pos_re.fullmatch(x["p"])
                        and x["vlan"] != "TRUNK"):
                    pos[(d["x"], port)] = x
    uplinks = None                     # [(core host, port, description)]
    cores = [d for d in devices.values() if d["x"] == 1]
    if cores:
        uplinks = []
        for d in cores:
            for port, rows in sorted(d["ports"].items()):
                for x in rows:          # every row: Twe1/0/1 and Twe1/1/1 share port number 1
                    m = HOST_RE.search(x["p"])
                    if m and host_x(m.group(1)) not in CORE_X_NUMBERS:
                        uplinks.append((d["host"], port, x["p"]))
    return {"devices": devices, "by_x": by_x, "pos": pos, "uplinks": uplinks,
            "cores": [d["host"] for d in cores],
            "p_header": g.text(DROP_HEADER_ROW, wc) or "column %s" % DROP_WIRELESS_COL}


def drop_lookup(drop, host, x, port):
    """-> (status, device hostname, rows, matched_by)
       status: 'ok' | 'no_device' | 'no_port'"""
    cands, via = [], "host"
    if host and host.upper() in drop["devices"]:
        cands = [host.upper()]
    elif x is not None and drop["by_x"].get(x):
        cands, via = drop["by_x"][x], "x"
    if not cands:
        return "no_device", None, [], via
    for h in cands:
        rows = drop["devices"][h]["ports"].get(port, [])
        if rows:
            return "ok", h, ([r for r in rows if r["simple"]] or rows), via
    return "no_port", cands[0], [], via


def safer_access_expected(component, sets=1):
    """Notes Safer Access component -> (accepted column P labels, text for messages),
    or None when it isn't one of SAFER_ACCESS_LABELS.  sets = how many of this
    door Notes lists: the numbered labels are only suggested when it is more than 1."""
    for name in SAFER_ACCESS_LABELS:
        m = re.fullmatch(r"\s*%s\s*([12])?\s*" % r"\s+".join(map(re.escape, name.split())),
                         clean(component), re.I)
        if m:
            if m.group(1):
                label = "Safer Access (%s %s)" % (name, m.group(1))
                return [label], "'%s'" % label
            labels = ["Safer Access (%s)" % name] + ["Safer Access (%s %d)" % (name, n) for n in (1, 2)]
            if sets > 1:
                return labels, "'%s' or '%s'" % (labels[1], labels[2])
            return labels, "'%s'" % labels[0]
    return None


def _generic_label(e, rows):
    """True when a Notes EUM / WTMC / LONWorks port is described in Drop_List
    column P by nothing but the section name (or not at all).  LONWorks ports on
    X0 / X66 are left out."""
    if e["section"] not in GENERIC_LABEL_SECTIONS or e["x"] in GENERIC_LABEL_SECTIONS[e["section"]]:
        return False
    bare = {norm(a) for a in NOTES_SECTIONS.get(e["section"], [e["section"]])} | {""}
    return all(norm(r["p"]) in bare for r in rows)


def _safer_door(component):
    """'Main Entrance 2' -> 'main entrance' (None for other components)."""
    for name in SAFER_ACCESS_LABELS:
        if re.fullmatch(r"\s*%s\s*([12])?\s*" % r"\s+".join(map(re.escape, name.split())), clean(component), re.I):
            return name.lower()
    return None


def _check_safer_access_label(T, ref, e, dev, rows, rep, sets=None):
    if norm(e["section"]) != norm("Safer Access"):
        return
    exp = safer_access_expected(e["component"], (sets or {}).get(_safer_door(e["component"]), 1))
    if not exp:
        return
    labels, shown = exp
    have = [re.sub(r"\s+", " ", r["p"]).strip() for r in rows]
    if not any(h in labels for h in have):
        rep.error(T, "%s: %s port %s (row %s) is labelled '%s' in column %s - it should be %s."
                  % (ref, dev, e["port"], ", ".join(str(r["row"]) for r in rows),
                     ", ".join(h or "blank" for h in have), DROP_WIRELESS_COL, shown))


def _mentions_x0(text):
    m = HOST_RE.search(text)
    if m:
        return host_x(m.group(1)) == 0
    return bool(re.search(r"(?<![A-Za-z0-9])X\s*0(?![0-9])", text, re.I))


def _check_fiber_labels(diagram, devs, rep):
    """Network_Diagram '# pair(s)' beside each switch and the X1 -> X0 link vs Drop_List."""
    T = "Network_Diagram"
    x0_links, x0_ports = [], []                 # diagram link(s); Drop_List X1 rows going to X0
    for h, lst in diagram["hosts"].items():
        d = devs.get(h)
        for b in lst:
            if not b.get("has_block"):
                continue
            if b["x"] == 1 and d is None:
                continue                         # not in Drop_List (reported elsewhere)
            if d is not None and d["x"] == 1:
                rows = [x for xs in d["ports"].values() for x in xs
                        if x["dropno"] and num(x["dropno"]) != 0
                        and not DROP_QSFP_PORT_RE.match(x["port_raw"])]
                access = [x for x in rows if HOST_RE.search(x["p"])
                          and host_x(HOST_RE.search(x["p"]).group(1)) not in CORE_X_NUMBERS]
                x0_ports += [(h, x) for x in rows if _mentions_x0(x["p"])]
                if b.get("pairs") is not None and b["pairs"] != len(access):
                    rep.error(T, "%s: '%d pairs' (%s) but Drop_List has %d port(s) with a drop number going to "
                                 "access switches (X0, firewall, router etc. not counted)."
                              % (h, b["pairs"], b["pairs_cell"], len(access)))
                elif b.get("pairs") is None:
                    rep.warn(T, "%s: no 'LC to LC / # pairs' found beside it." % h)
                if b.get("x0_link"):
                    x0_links.append((h, b["x0_link"]))
                continue
            if b.get("pairs") is not None:
                have = d["used_sfps"] if d is not None else b.get("sfps")
                if isinstance(have, (int, float)) and b["pairs"] != int(have):
                    rep.error(T, "%s: '%d pair%s' (%s) but %s %d SFP/modular port(s) with a drop number."
                              % (h, b["pairs"], "" if b["pairs"] == 1 else "s", b["pairs_cell"],
                                 "Drop_List has" if d is not None else "'SFPs Used' is", int(have)))
                if d is not None and d["x"] == 0:
                    x0_links.append((h, {"cell": b["pairs_cell"], "kind": "fiber", "count": b["pairs"],
                                         "text": "%d pairs" % b["pairs"]}))
            elif b["x"] not in CORE_X_NUMBERS:
                rep.warn(T, "%s: no 'LC to LC / # pair' found beside it." % h)

    # X1 <-> X0
    if not any(d["x"] == 1 for d in devs.values()) or not any(d["x"] == 0 for d in devs.values()):
        return
    if not x0_links:
        rep.warn(T, "No X1 -> X0 connection found: nothing 2-3 columns right of the X1 hostname "
                    "(e.g. '2 DAC Cables') and no 'LC to LC / # pairs' beside X0.")
        return
    shown = sum(l["count"] or 0 for _, l in x0_links)
    where = "; ".join("'%s' (%s)" % (l["text"], l["cell"]) for _, l in x0_links)
    if shown != len(x0_ports):
        rep.error(T, "X1 -> X0 connection: %s, but Drop_List has %d X1 port(s) with a drop number going to X0%s."
                  % (where, len(x0_ports), (" (%s)" % ", ".join("%s row %d" % (x["port_raw"], x["row"])
                                                             for _, x in x0_ports)) if x0_ports else ""))
    kinds = {l["kind"] for _, l in x0_links}
    fiber = [x for _, x in x0_ports if re.search(r"fib", x["dropno"], re.I)]
    dac = [x for _, x in x0_ports if re.search(r"\bdac\b", x["dropno"], re.I)]
    if "DAC" in kinds and fiber:
        rep.error(T, "X1 -> X0 connection: %s says DAC, but Drop_List has FIBER on %s."
                  % (where, ", ".join("%s (row %d)" % (x["port_raw"], x["row"]) for x in fiber)))
    elif kinds == {"fiber"} and dac:
        rep.error(T, "X1 -> X0 connection: %s is fiber, but Drop_List has DAC on %s."
                  % (where, ", ".join("%s (row %d)" % (x["port_raw"], x["row"]) for x in dac)))


def check_drop(notes, diagram, drop, rep):
    T = "Drop_List"
    devs = drop["devices"]
    wanted = OrderedDict()
    for h in notes["new_hosts"]:
        wanted.setdefault(h, []).append("Notes")
    for h in diagram["hosts"]:
        wanted.setdefault(h, []).append("Network_Diagram")
    for h, src in wanted.items():
        if h not in devs:
            hint = close_match(h, devs)
            rep.error(T, "%s (from %s) is not listed in Drop_List%s."
                      % (h, " + ".join(src), " - possible typo of %s" % hint if hint else ""))
    for h, d in devs.items():
        if h not in wanted:
            hint = close_match(h, wanted)
            rep.error(T, "%s (row %d) is not in Notes or Network_Diagram%s."
                      % (h, d["row"], " - possible typo of %s" % hint if hint else ""))

    # Network_Diagram 'Ports Used' / 'SFPs Used' / 'QSFPs Used' vs ports with a drop number.
    # Access switches and X0: Ports Used = copper ports, SFPs Used = uplinks (modular ports).
    # X1: SFPs Used = its fiber links; QSFPs Used only when there are two cores (X1-A / X1-B).
    n_cores = len(drop.get("cores") or []) or sum(1 for s in notes["new_hosts"].values() if s["x"] == 1)
    for h, lst in diagram["hosts"].items():
        d = devs.get(h)
        if d is None:
            continue
        for b in lst:
            if not b.get("has_block"):
                continue
            if d["x"] == 1 and b.get("has_qsfps_label") and isinstance(b["qsfps"], (int, float)):
                if n_cores < 2 and int(b["qsfps"]) != 0:
                    rep.error("Network_Diagram", "%s: 'QSFPs Used' is %d, but it should be 0 with only one X1 "
                                                 "core (QSFPs are only used between X1-A and X1-B)."
                              % (h, int(b["qsfps"])))
                elif n_cores >= 2 and int(b["qsfps"]) == 0 and d["used_qsfps"] == 0:
                    rep.error("Network_Diagram", "%s: 'QSFPs Used' is 0, but with two X1 cores (X1-A / X1-B) "
                                                 "the cores are linked on QSFP ports." % h)
            for key, label, word in (("ports", "Ports Used", "port"), ("sfps", "SFPs Used", "SFP/modular port"),
                                     ("qsfps", "QSFPs Used", "QSFP port")):
                if key != "sfps" and not b.get("has_%s_label" % key):
                    continue
                shown, have = b[key], d["used_%s" % key]
                if isinstance(shown, (int, float)) and int(shown) != have:
                    rep.error("Network_Diagram", "%s: '%s' is %d but Drop_List has %d %s%s with a drop number."
                              % (h, label, int(shown), have, word, "" if have == 1 else "s"))

    _check_fiber_labels(diagram, devs, rep)

    # X1 uplinks: one per access switch, each naming a real switch
    if drop.get("uplinks") is not None:
        cores = drop.get("cores") or []
        per_core = OrderedDict((c, 0) for c in cores)
        for core, port, text in drop["uplinks"]:
            per_core[core] = per_core.get(core, 0) + 1
        if notes["new_hosts"]:
            n_notes = sum(1 for s in notes["new_hosts"].values() if is_access(s))
            if len(drop["uplinks"]) != n_notes:
                where = ("X1" if len(cores) < 2 else
                         " + ".join("%s (%d)" % (c, n) for c, n in per_core.items()))
                rep.error(T, "Access switches: Notes lists %d, but %d uplink port(s) on %s name an "
                             "access switch." % (n_notes, len(drop["uplinks"]), where))
        if len(cores) == 2:
            (a, na), (b, nb) = per_core.items()
            if abs(na - nb) > (len(drop["uplinks"]) % 2):
                rep.error(T, "Access switches are not split evenly between the two cores: %s has %d, "
                             "%s has %d." % (a, na, b, nb))
        elif len(cores) > 2:
            rep.error(T, "%d X1 core switches found (%s); expected one, or a pair named X1-A and X1-B."
                      % (len(cores), ", ".join(cores)))
        seen = {}
        for core, port, text in drop["uplinks"]:
            host = HOST_RE.search(text).group(1).upper()
            if host in seen:
                rep.error(T, "%s is uplinked twice: X%s port %d and X%s port %d."
                          % (host, host_xid(seen[host][0]), seen[host][1], host_xid(core), port))
            seen.setdefault(host, (core, port))
            if notes["new_hosts"] and host not in notes["new_hosts"]:
                hint = close_match(host, notes["new_hosts"])
                rep.warn(T, "X%s port %d description '%s' does not match a switch in Notes%s."
                         % (host_xid(core), port, text, " - possible typo of %s" % hint if hint else ""))

    # Notes Section 1 patching: port present + VLAN correct
    generic = OrderedDict()            # section -> [(dev, port, rows, column P text)]
    safer_sets = Counter(_safer_door(e["component"]) for e in notes["entries"]
                         if norm(e["section"]) == norm("Safer Access") and not e.get("skip"))
    for e in notes["entries"]:
        if e.get("skip"):
            continue
        ref = "Notes %s / %s (%s)" % (e["section"], e["component"], e["raw"])
        status, dev, rows, via = drop_lookup(drop, e["host"], e["x"], e["port"])
        if status == "no_device":
            rep.error(T, "%s: switch not found in Drop_List." % ref)
            continue
        if via == "x" and e["host"] and dev != e["host"]:
            rep.warn(T, "%s: matched to %s by X# only - hostname differs." % (ref, dev))
        if status == "no_port":
            rep.error(T, "%s: port %s is not listed under %s." % (ref, e["port"], dev))
            continue
        if e["vlan"] and not any(r["vlan"] == e["vlan"] for r in rows):
            rep.error(T, "%s: Notes says VLAN %s but Drop_List has '%s' on %s port %s (row %s)."
                      % (ref, e["vlan_raw"], ", ".join(r["vlan_raw"] or "blank" for r in rows),
                         dev, e["port"], ", ".join(str(r["row"]) for r in rows)))
        _check_safer_access_label(T, ref, e, dev, rows, rep, safer_sets)
        if _generic_label(e, rows):
            generic.setdefault(e["section"], []).append((dev, e["port"], rows, e))
    for section, ports in generic.items():
        rep.warn(T, "%d %s port(s) in Notes have only '%s' (or nothing) as their description in column %s - "
                    "please check these ports to make sure the descriptions are correct:\n%s"
                 % (len(ports), section, section, DROP_WIRELESS_COL, "\n".join(
                     "          %s port %s (row %s): %s - Notes %s / %s, old switch / port: %s"
                     % (dev, port, ", ".join(str(r["row"]) for r in rows),
                        ", ".join("'%s'" % r["p"] if r["p"] else "blank" for r in rows),
                        e["section"], e["component"] or "(no component)",
                        e.get("old_raw") or "blank")
                     for dev, port, rows, e in ports)))


# =============================================================================
# WIRED_EQUIPMENT_LIST
# =============================================================================

def expected_pdus(ltype, n_access):
    """MDF: 4 for up to 4 access switches, 6 from the 5th, then +2 per 6.
       IDF: minimum 2, +2 for every 6 access switches."""
    if ltype == "MDF":
        if n_access <= 4:
            return 4
        return 4 + 2 * int(math.ceil((n_access - 4) / 6.0))
    return max(2, 2 * int(math.ceil(n_access / 6.0)))


def classify_wired(model, desc):
    m, d = model.upper().strip(), desc
    if m.startswith("AP9571A"):
        return "pdu"
    if m.startswith("C9300X-48HXN"):
        return "c9300x_x0" if re.search(r"-\s*X0\s*$", d, re.I) else "c9300x"
    if re.match(r"FPR31\d\d-NGFW", m):
        return "fw"
    if m.startswith("C8300-2N2S-4T2X"):
        return "c8300"
    if m.startswith("C1100TG-1N32A"):
        return "c1100tg"
    if m.startswith("C9500-48Y4C"):
        # only the "( X1 for Schools ...)" / "( X1+ for Schools ...)" lines count;
        # the generic "Catalyst 9500 48-port ..." line is not used
        flat = d.upper().replace(" ", "")
        if "X1+" in flat:
            return "c9500_x1plus"
        if re.search(r"(?<![A-Z0-9])X1(?![A-Z0-9])", d.upper()):
            return "c9500_x1"
        return None
    if m.startswith("SFP-10/25G-CSR-S"):
        return "sfp"
    for b in WIRED_MUST_BE_BLANK:
        if m.startswith(b.upper()):
            return "blank"
    return None


def map_room(room_text, locs):
    """Match a column-H value to a Notes location by name or by room number."""
    n = norm(room_text)
    if not n:
        return None
    for name in sorted(locs, key=lambda s: -len(norm(s))):
        ln = norm(name)
        i = n.find(ln)
        if ln and i >= 0 and not n[i + len(ln):i + len(ln) + 1].isdigit():
            return name
    for name, L in locs.items():
        for room in L["rooms"]:
            if re.search(r"(?<![A-Za-z0-9])" + re.escape(room) + r"(?![A-Za-z0-9])",
                         room_text, re.I):
                return name
    return None


def map_room_loose(room_text, locs):
    """Same room number ignoring a letter suffix (129 vs 129A).
    -> (location, the Notes room it matched) or (None, None)"""
    core = re.fullmatch(r"\s*([A-Za-z]?)(\d+)[A-Za-z]?\s*", clean(room_text))
    if not core:
        return None, None
    hits = [(name, room) for name, L in locs.items() for room in L["rooms"]
            if re.fullmatch(r"%s%s[A-Za-z]?" % (re.escape(core.group(1)), core.group(2)), room, re.I)]
    return hits[0] if len({h[0] for h in hits}) == 1 else (None, None)


def check_wired(g, notes, diagram, drop, rep):
    T = "Wired_Equipment_List"
    # labs aren't on this tab - only network closets
    locs = OrderedDict((n, L) for n, L in notes["locs"].items()
                       if not any(norm(n).startswith(norm(p)) for p in WIRED_SKIP_LOCATIONS))
    dc, ec = col(WIRED_QTY_COLS[0]), col(WIRED_QTY_COLS[1])
    rows, last_room, last_closet = [], "", ""
    for r in range(WIRED_FIRST_ROW, g.nrows + 1):
        room = g.text(r, col(WIRED_ROOM_COL))
        closet = g.text(r, col(WIRED_CLOSET_COL))
        if room:
            last_room = room
        if closet:
            last_closet = closet
        model, desc = g.text(r, col(WIRED_MODEL_COL)), g.text(r, col(WIRED_DESC_COL))
        if not model and not desc:
            continue
        rows.append({"row": r, "model": model, "desc": desc, "d": g.get(r, dc), "e": g.get(r, ec),
                     "room": room or last_room, "closet": closet or last_closet,
                     "kind": classify_wired(model, desc)})
    for x in rows:
        x["loc"] = map_room(x["room"], locs)
        x["loose"] = None
        if x["loc"] is None and norm(x["room"]) not in ("", "0"):
            x["loc"], x["loose"] = map_room_loose(x["room"], locs)
        x["qty"] = qty(x["d"], x["e"])

    def closet_of(x):
        """Notes location named in column G (e.g. 'IDF 4' -> IDF4), or None."""
        return next((n for n in locs if norm(n) == norm(x["closet"])), None) if x["closet"] else None

    def de(x):
        out = "row %d: D=%s, E=%s" % (x["row"], clean(x["d"]) or "blank", clean(x["e"]) or "blank")
        g = closet_of(x)
        if g and x["loc"] and g != x["loc"]:
            # the room in H belongs to another closet than the one this row sits under
            out += " - under %s in column %s, but room %s in column %s is %s's room" % (
                x["closet"], WIRED_CLOSET_COL, x["room"], WIRED_ROOM_COL, x["loc"])
        return out

    def misplaced(kinds, name):
        """Lines of these kinds under closet `name` in column G whose room (H) points elsewhere."""
        bad = [x for x in rows if x["kind"] in kinds and closet_of(x) == name and x["loc"] != name and x["qty"]]
        return "".join(" - row %d is under %s in column %s but has room %s in column %s (%s's room)"
                       % (x["row"], x["closet"], WIRED_CLOSET_COL, x["room"] or "blank", WIRED_ROOM_COL,
                          x["loc"] or "no closet") for x in bad)

    def pick(kind, loc=None, pool=None):
        return [x for x in (pool if pool is not None else rows)
                if x["kind"] == kind and (loc is None or x["loc"] == loc)]

    rooms_ok = any(x["loc"] for x in rows)
    loose = OrderedDict()
    for x in rows:
        if x["loose"]:
            loose.setdefault((x["room"], x["loose"], x["loc"]), 0)
    for (sheet_room, notes_room, name) in loose:
        # the hostname is the reference, so the sheet's room number is what needs fixing
        rep.warn(T, "Room %s in column %s is %s in the Notes hostnames for %s - counted as %s, "
                    "please correct the room number to %s." % (sheet_room, WIRED_ROOM_COL, notes_room, name, name, notes_room))

    # rows with a quantity that could not be placed because column H has no room number
    roomless = [x for x in rows if x["kind"] and x["loc"] is None and x["qty"]
                and norm(x["room"]) in ("", "0")]
    if rooms_ok and roomless:
        rep.error(T, "No room number entered in column %s for %d line(s) with a quantity, so they "
                     "could not be matched to a closet:\n%s"
                  % (WIRED_ROOM_COL, len(roomless), "\n".join(
                      "          row %d: %s%s (D=%s, E=%s)"
                      % (x["row"], x["model"], " under '%s'" % x["closet"] if x["closet"] else "",
                         clean(x["d"]) or "blank", clean(x["e"]) or "blank") for x in roomless)))

    # rows with a room number that matches no Notes closet (e.g. Notes says RM-B29, sheet says 129)
    unknown_rooms = OrderedDict()
    for x in rows:
        if x["kind"] and x["loc"] is None and x["qty"] and norm(x["room"]) not in ("", "0"):
            unknown_rooms.setdefault(x["room"], x["closet"])

    def no_room(kinds, name=None):
        out = ""
        n = sum(1 for x in roomless if x["kind"] in kinds)
        if n and rooms_ok:
            out += " - %d line(s) of this item have no room number entered" % n
        if name and rooms_ok and unknown_rooms:
            out += (" - Notes hostnames put %s in room %s, but column %s has room %s that matches no closet in Notes"
                    % (name, " / ".join(sorted(locs[name]["rooms"])) or "(no room in hostname)", WIRED_ROOM_COL,
                       ", ".join("%s%s" % (r, " (%s)" % c if c else "") for r, c in unknown_rooms.items())))
        return out
    if not rooms_ok:
        rep.warn(T, "Column %s rooms could not be matched to the Notes locations (%s), so "
                    "per-room checks were replaced by whole-sheet totals."
                 % (WIRED_ROOM_COL, ", ".join(locs) or "none"))

    mdf_names = [n for n, L in locs.items() if L["type"] == "MDF"]
    mdf = mdf_names[0] if mdf_names else None
    if rooms_ok and mdf and any(x["loc"] == mdf for x in rows):
        mdf_rows = [x for x in rows if x["loc"] == mdf]
    else:
        mdf_rows = rows

    all_new = [s for s in notes["new_hosts"].values() if s["loc"] in locs]
    total_access = sum(1 for s in all_new if is_access(s))
    if drop.get("uplinks") is not None:          # Drop_List X1 uplinks are the reference
        total_access = len(drop["uplinks"])
    sfp_model = sum(1 for s in all_new if is_new_access_model(s) and s["x"] != 0)   # X0 not counted
    total_model = sum(1 for s in all_new if is_new_access_model(s))
    mdf_model = sum(1 for s in (locs[mdf]["switches"] if mdf else []) if is_new_access_model(s))

    # ---- AP9571A PDUs ---------------------------------------------------
    PDU = "AP9571A (PDU)"
    exp_total = 0
    for name, L in locs.items():
        if L["type"] == "OTHER":
            continue
        n_acc = sum(1 for s in L["switches"] if is_access(s))
        exp = expected_pdus(L["type"], n_acc)
        exp_total += exp
        if not rooms_ok:
            continue
        got_rows = pick("pdu", name)
        got = sum(x["qty"] for x in got_rows)
        if not got_rows:
            rep.error(T, "%s: no line found for %s (expected **%d** for %d access switches)%s%s."
                      % (PDU, name, exp, n_acc, misplaced(("pdu",), name), no_room(("pdu",), name)))
        elif got != exp:
            rep.error(T, "%s in %s: expected **%d** (%d access switches), found **%s** (%s)%s."
                      % (PDU, name, exp, n_acc, got, "; ".join(de(x) for x in got_rows),
                         no_room(("pdu",))))
    if not rooms_ok:
        got = sum(x["qty"] for x in pick("pdu"))
        if got != exp_total:
            rep.error(T, "%s total: expected **%d** across MDF/IDFs, found **%s**." % (PDU, exp_total, got))

    # ---- C9300X-48HXN-M (main line + X0 line) ---------------------------
    sw_rows = pick("c9300x") + pick("c9300x_x0")
    got_total = sum(x["qty"] for x in sw_rows)
    if got_total == total_model:
        rep.note(T, "C9300X-48HXN-M total (all lines incl. X0) = **%d**, matching the %s switches in Notes."
                 % (got_total, ACCESS_MODEL))
    else:
        not_model = Counter(s_["model"] or "unknown model" for s_ in all_new
                            if is_access(s_) and not is_new_access_model(s_))
        why = (" - Notes also has %s access switch(es) whose hostname isn't %s: %s"
               % (sum(not_model.values()), ACCESS_MODEL,
                  ", ".join("(%d) %s" % (n, m) for m, n in not_model.most_common()))) if not_model else ""
        rep.error(T, "C9300X-48HXN-M total (all lines incl. X0): expected **%d** %s switches from Notes, "
                     "found **%s** (%s)%s." % (total_model, ACCESS_MODEL, got_total,
                                           "; ".join(de(x) for x in sw_rows if x["qty"]) or "nothing entered", why))
    if rooms_ok:
        for name, L in locs.items():
            exp = sum(1 for s in L["switches"] if is_new_access_model(s))
            lr = [x for x in sw_rows if x["loc"] == name]
            got = sum(x["qty"] for x in lr)
            if got != exp:
                # Notes switches in this closet whose hostname isn't C9300X - the usual
                # reason the expected number is lower than the sheet
                others = [s_ for s_ in L["switches"] if not is_new_access_model(s_)]
                why = (" - Notes lists %d new switch(es) in %s, %d with %s in the hostname; the others are %s"
                       % (len(L["switches"]), name, exp, ACCESS_MODEL, model_breakdown(others))) if others else ""
                rep.error(T, "C9300X-48HXN-M in %s: expected **%d**, found **%s** (%s)%s%s%s."
                          % (name, exp, got, "; ".join(de(x) for x in lr if x["qty"]) or
                             ("; ".join(de(x) for x in lr) or "no line"),
                             why, misplaced(("c9300x", "c9300x_x0"), name),
                             no_room(("c9300x", "c9300x_x0"), name if not lr else None)))
    diag_model = sum(1 for h, lst in diagram["hosts"].items() if lst[0]["model"].startswith(ACCESS_MODEL))
    notes_model_all = sum(1 for s in notes["new_hosts"].values() if s["model"].startswith(ACCESS_MODEL))
    if diagram["hosts"] and diag_model != notes_model_all:
        rep.error(T, "%s hostnames: Notes has **%d**, Network_Diagram has **%d**."
                  % (ACCESS_MODEL, notes_model_all, diag_model))

    x0_rows = pick("c9300x_x0", pool=mdf_rows)
    if not x0_rows:
        rep.error(T, "C9300X-48HXN-M '- X0' line not found.")
    else:
        got = sum(x["qty"] for x in x0_rows)
        if got != mdf_model:
            rep.error(T, "C9300X-48HXN-M - X0 line: expected **%d** (%s switches in the MDF), found **%s** (%s)."
                      % (mdf_model, ACCESS_MODEL, got, "; ".join(de(x) for x in x0_rows)))

    # ---- Firewalls: exactly one line with 1 in column E ------------------
    fw = pick("fw", pool=mdf_rows)
    filled = [x for x in fw if not is_blank(x["e"])]
    if not fw:
        rep.error(T, "No FPR31xx-NGFW-K9 firewall lines found.")
    elif not filled:
        rep.error(T, "No firewall has a quantity in column %s (exactly one line should be 1)." % WIRED_QTY_COLS[1])
    elif not (len(filled) == 1 and num(filled[0]["e"]) == 1):
        rep.error(T, "Firewall: exactly one line should have 1 in column %s, found: %s."
                  % (WIRED_QTY_COLS[1], "; ".join("%s '%s' %s" % (x["model"], x["desc"], de(x)) for x in filled)))
    wired_fw = sorted({re.match(r"FPR\d{4}", x["model"].upper()).group(0) for x in filled
                       if not is_blank(x["e"]) and re.match(r"FPR\d{4}", x["model"].upper())})
    notes_fw = notes.get("firewall")
    if notes_fw and wired_fw and notes_fw not in wired_fw:
        rep.error(T, "Firewall: Notes says %s but %s is selected here." % (notes_fw, " / ".join(wired_fw)))
    fpr3130 = notes_fw == "FPR3130" or "FPR3130" in wired_fw

    # ---- single-quantity MDF items (the part can appear on several rows) ----
    for kind, label in (("c8300", "C8300-2N2S-4T2X"), ("c1100tg", "C1100TG-1N32A")):
        r_ = pick(kind, pool=mdf_rows)
        vals = [num(x["e"]) for x in r_ if not is_blank(x["e"])]
        if not r_:
            rep.error(T, "%s line not found." % label)
        elif vals != [1]:
            rep.error(T, "%s should total 1 in column %s (%s)."
                      % (label, WIRED_QTY_COLS[1], "; ".join(de(x) for x in r_)))

    # ---- must be blank -----------------------------------------------------
    for x in pick("blank"):
        if not (is_blank(x["d"]) and is_blank(x["e"])):
            rep.error(T, "%s '%s' should be blank (%s)." % (x["model"], x["desc"], de(x)))

    # ---- C9500 X1 / X1+ ------------------------------------------------------
    def has_one(x):
        return num(x["d"]) == 1 or num(x["e"]) == 1

    x1 = pick("c9500_x1", pool=mdf_rows)
    if not x1:
        rep.error(T, "C9500-48Y4C-EDU '( X1 for Schools ...)' line not found.")
    elif not any(has_one(x) for x in x1):
        rep.error(T, "C9500-48Y4C-EDU X1 should have 1 in D or E (%s)." % "; ".join(de(x) for x in x1))
    x1p = pick("c9500_x1plus", pool=mdf_rows)
    x1p_blank = all(is_blank(x["d"]) and is_blank(x["e"]) for x in x1p)
    cores = [h for h, s in notes["new_hosts"].items() if s["x"] == 1] or list(drop.get("cores") or [])
    if len(cores) >= 2:
        why = "%d X1 cores: %s; %d access switches detected" % (len(cores), ", ".join(cores), total_access)
        if not x1p:
            rep.error(T, "C9500-48Y4C-EDU X1+ line not found, but it is required (%s)." % why)
        elif not any(has_one(x) for x in x1p):
            rep.error(T, "C9500-48Y4C-EDU X1+ should have 1 in D or E (%s) - %s."
                      % ("; ".join(de(x) for x in x1p), why))
        else:
            rep.note(T, "X1 and X1+ needed (%s)" % why)
    elif x1p_blank:
        rep.note(T, "Only 1 X1 needed (**%d** access switches detected)" % total_access)
    else:
        rep.error(T, "C9500-48Y4C-EDU X1+ should be blank - only 1 X1 core in the design, "
                     "%d access switches detected (%s)." % (total_access, "; ".join(de(x) for x in x1p)))

    # ---- SFPs --------------------------------------------------------------
    sfp = pick("sfp", pool=mdf_rows)
    exp = sfp_model * 2 + 8 + (8 if fpr3130 else 0)       # FPR3130 needs 8 more
    if not sfp:
        rep.error(T, "SFP-10/25G-CSR-S= line not found.")
    else:
        got = sum(x["qty"] for x in sfp)
        if got != exp:
            rep.error(T, "SFP-10/25G-CSR-S=: expected **%d** (%d x 2 + 8%s), found **%s** (%s)."
                      % (exp, sfp_model, " + 8" if fpr3130 else "",
                         got, "; ".join(de(x) for x in sfp)))

    # ---- anything else with a quantity (equipment this script has no rule for) ----
    def is_qty(v):
        n = num(v)
        return isinstance(n, (int, float)) and n != 0

    others = [x for x in rows if x["kind"] is None and (is_qty(x["d"]) or is_qty(x["e"]))]
    if others:
        rep.warn(T, "%d other item(s) have a quantity in column %s or %s and are not covered by a check:\n%s"
                 % (len(others), WIRED_QTY_COLS[0], WIRED_QTY_COLS[1],
                    "\n".join("          row %d: %s - %s (D=%s, E=%s)"
                               % (x["row"], x["model"] or "(no part #)", x["desc"] or "(no description)",
                                  clean(x["d"]) or "blank", clean(x["e"]) or "blank") for x in others)))

    # ---- MDF-only items entered against another room -----------------------
    if rooms_ok and mdf_rows is not rows:
        for x in rows:
            if (x["kind"] in ("fw", "c8300", "c1100tg", "c9500_x1", "c9500_x1plus", "c9300x_x0", "sfp")
                    and x["loc"] and x["loc"] != mdf and not (is_blank(x["d"]) and is_blank(x["e"]))):
                rep.warn(T, "MDF-only item %s has a quantity against room '%s' (%s)."
                         % (x["model"], x["room"], de(x)))


# =============================================================================
# WIRELESS
# =============================================================================

# A Drop_List port is an AP when it's a TRUNK and column P holds an AP name:
# RACKID_... (78Q505_2_210) with no X# in it and not an IPDVS device.
DROP_AP_NAME_RE = re.compile(r"^\s*\d{2}[A-Za-z]\d{3}_")


def is_drop_ap(x):
    return (x["vlan"] == "TRUNK" and bool(DROP_AP_NAME_RE.match(x["p"]))
            and not HOST_RE.search(x["p"]) and "ipdvs" not in x["p"].lower())


def check_wireless_data(g, drop, rep):
    T = "Wireless_Design_Data"
    my_hdr = g.text(WDATA_HEADER_ROW, col(WDATA_MATCH_COL)) or "column %s" % WDATA_MATCH_COL
    drop_hdr = drop.get("p_header") or "column %s" % DROP_WIRELESS_COL
    counts = Counter()
    labels = {}
    seen = {}
    for r in range(WDATA_FIRST_ROW, g.nrows + 1):
        model = g.text(r, col(WDATA_MODEL_COL))
        port_raw, x_raw = g.text(r, col(WDATA_PORT_COL)), g.text(r, col(WDATA_X_COL))
        if not port_raw and not x_raw:
            if model:
                rep.warn(T, "Row %d has AP model '%s' but no switch/port - not counted." % (r, model))
            continue
        if model:
            counts[norm(model)] += 1
            labels.setdefault(norm(model), model)
        else:
            rep.warn(T, "Row %d has a port but no AP model." % r)
        port, x = parse_port(port_raw), parse_x(x_raw)
        if port is None or x is None:
            rep.error(T, "Row %d: cannot read port '%s' / switch '%s'." % (r, port_raw, x_raw))
            continue
        if (x, port) in seen:
            rep.error(T, "Row %d: X%d port %d is already used on row %d." % (r, x, port, seen[(x, port)]))
        seen[(x, port)] = r
        status, dev, rows, _ = drop_lookup(drop, None, x, port)
        if status == "no_device":
            rep.error(T, "Row %d: X%d is not a device in Drop_List." % (r, x))
        elif status == "no_port":
            rep.error(T, "Row %d: X%d port %d is not listed under %s in Drop_List." % (r, x, port, dev))
        else:
            mine = g.text(r, col(WDATA_MATCH_COL))
            if not any(norm(d["p"]) == norm(mine) for d in rows):
                rep.error(T, "Row %d: %s '%s' does not match Drop_List %s '%s' (%s port %d, row %s)."
                          % (r, my_hdr, mine, drop_hdr,
                             ", ".join(d["p"] or "blank" for d in rows), dev, port,
                             ", ".join(str(d["row"]) for d in rows)))
    # the other way round: every AP port in Drop_List should have a row here
    missing = []
    for h, d in drop["devices"].items():
        if d["x"] is None:
            continue
        for port, rows in sorted(d["ports"].items()):
            for x in rows:
                if x["simple"] and is_drop_ap(x) and (d["x"], port) not in seen:
                    missing.append("          %s port %d (row %d): %s" % (h, port, x["row"], x["p"]))
                    break
    if missing:
        rep.error(T, "%d AP(s) in Drop_List (column %s) have no row in Wireless_Design_Data:\n%s"
                  % (len(missing), DROP_WIRELESS_COL, "\n".join(missing)))
    check_network_tags(g, rep)
    check_drop_numbers(g, rep)
    check_addresses(g, rep)
    check_city_state_zip(g, rep)
    check_blank_columns(g, rep)
    rep.note(T, "AP model counts: %s." % (", ".join("%s = %d" % (labels[k], v) for k, v in counts.items()) or "none"))
    return {"counts": counts, "labels": labels}


def _row_ranges(rows):
    """[5, 6, 7, 9] -> '5-7, 9'"""
    out = []
    for r in sorted(rows):
        if out and r == out[-1][1] + 1:
            out[-1][1] = r
        else:
            out.append([r, r])
    return ", ".join(str(a) if a == b else "%d-%d" % (a, b) for a, b in out)


def check_addresses(g, rep):
    """Every AP row (row 5 down) needs an address in column R that is not blank
    and not an Excel error.  Problems are grouped so 100 bad rows give one line."""
    T = "Wireless_Design_Data"
    ac = col(WDATA_ADDRESS_COL)
    name = g.text(WDATA_HEADER_ROW, ac) or "Address"
    problems = OrderedDict()                    # 'is blank' / 'shows an Excel error (#N/A)' -> rows
    for r in range(WDATA_FIRST_ROW, g.nrows + 1):
        is_ap = any(g.text(r, col(c)) for c in (WDATA_MODEL_COL, WDATA_PORT_COL, WDATA_X_COL))
        if not is_ap and r != WDATA_FIRST_ROW:
            continue
        v = g.get(r, ac)
        if excel_error(v):
            problems.setdefault("shows an Excel error (%s)" % excel_error(v), []).append(r)
        elif clean(v) == "":
            problems.setdefault("is blank", []).append(r)
    for what, rows in problems.items():
        rep.error(T, "%s %s (%s %s)." % (name, what, "row" if len(rows) == 1 else "rows", _row_ranges(rows)))


def check_city_state_zip(g, rep):
    """Every cell that looks like a city / state / zip ('Brooklyn NY 11245',
    'New York, NY', 'New York / NY 11216') must read 'City, ST 12345' - a comma
    between the city and state, and a ZIP.  Each wrong value is listed once;
    nothing found at all is an error too.  The street address goes in the cell
    one row above (unless the cell holds the whole address, street included)."""
    T = "Wireless_Design_Data"
    found, bad, no_street = 0, OrderedDict(), []  # value -> [cells]; (cell, value, cell above)
    for r in range(1, g.nrows + 1):
        for c, t in g.row_cells(r):
            if not WDATA_STATE_ZIP_TAIL_RE.search(t):
                continue
            found += 1
            if not WDATA_CITY_STATE_ZIP_RE.search(t):
                bad.setdefault(t, []).append(a1(r, c))
            has_street = re.match(r"\s*\d", t) or t.count(",") >= 2      # '1827 Archer St, Bronx, NY ...'
            above = g.text(r - 1, c)
            if not has_street and (not above or excel_error(g.get(r - 1, c))):
                no_street.append((a1(r, c), t, a1(r - 1, c) if r > 1 else "the row above"))
    if bad:
        rep.error(T, "Address is not in the 'City, State Zip Code' format:\n%s"
                  % "\n".join("          %s: '%s'" % (_cells_text(cells), v) for v, cells in bad.items()))
    elif not found:
        rep.error(T, "Address is not in the 'City, State Zip Code' format - none found on the tab.")
    if no_street:
        rep.error(T, "Street address is missing - it should be in the row above the City, State Zip Code:\n%s"
                  % "\n".join("          %s is blank (above %s: '%s')" % (up, cell, v) for cell, v, up in no_street))


def _cells_text(cells):
    """['R5', 'R6', 'R7', 'R9'] -> 'R5-R7, R9' (rows of one column grouped)."""
    out = []
    for cell in cells:
        m = re.match(r"([A-Z]+)(\d+)$", cell)
        if out and out[-1][0] == m.group(1) and int(m.group(2)) == out[-1][2] + 1:
            out[-1][2] = int(m.group(2))
        else:
            out.append([m.group(1), int(m.group(2)), int(m.group(2))])
    shown = ["%s%d" % (c, a) if a == b else "%s%d-%s%d" % (c, a, c, b) for c, a, b in out]
    return ", ".join(shown[:6]) + (" + %d more" % (len(shown) - 6) if len(shown) > 6 else "")


def check_blank_columns(g, rep):
    """AP SER NUM / ETHERNET / Notes should be empty from row 5 down (warning)."""
    T = "Wireless_Design_Data"
    for words, fallback in WDATA_BLANK_COLS:
        c = _wdata_col(g, None, words) or col(fallback)
        filled = [(r, g.text(r, c)) for r in range(WDATA_FIRST_ROW, g.nrows + 1) if g.text(r, c)]
        if filled:
            rep.warn(T, "%s (column %s) is normally blank at this stage but is filled in on %d row(s):\n%s"
                     % (g.text(WDATA_HEADER_ROW, c) or words, col_letter(c), len(filled),
                        "\n".join("          row %d: %s" % rv for rv in filled[:20])
                        + ("\n          ... and %d more" % (len(filled) - 20) if len(filled) > 20 else "")))


def _wdata_col(g, fixed, words):
    """Column fixed in the configuration, or the row-4 header containing `words`."""
    if fixed:
        return col(fixed)
    hit = [c for c, t in g.row_cells(WDATA_HEADER_ROW) if words in norm(t)]
    return hit[0] if hit else None


def _drop_id(label):
    """'G296B-D002 W1' -> 'D002' (the drop number), or ''.  A wireless drop
    written with W instead of D ('G296B-W002') gives the same 'D002'."""
    return _drop_parts(label)[1]


def _drop_parts(label):
    """'G296B-D002 W1' -> ('G296B', 'D002'); 'G296B-W002' -> ('G296B', 'D002').
    The room is whatever comes before the drop number.  ('', '') if none."""
    for letter in "DW":                         # a D number wins over the W1 suffix
        m = re.search(r"(?<![A-Za-z0-9])%s(\d+)(?![0-9])" % letter, label, re.I)
        if m:
            room = re.sub(r"[\s\-_]+$", "", label[:m.start()]).strip().upper()
            return room, "D%03d" % int(m.group(1))
    return "", ""


# A drop that uses W instead of D ('G296B-W002') needs no W1 suffix.
WDATA_W_DROP_RE = re.compile(r"(?<![A-Za-z0-9])W\d+(?![0-9])", re.I)


def check_drop_numbers(g, rep):
    """Every AP row's Faceplate ID and Patch Panel should end with W1 (one warning
    line per row - they share the drop number, so both are usually wrong
    together) and must have the same drop number (error)."""
    T = "Wireless_Design_Data"
    cols = [(c, g.text(WDATA_HEADER_ROW, c) or default) for c, default in (
        (_wdata_col(g, WDATA_FACEPLATE_COL, "faceplate"), "Faceplate ID"),
        (_wdata_col(g, WDATA_PATCH_PANEL_COL, "patchpanel"), "Patch Panel")) if c]
    if not cols:
        rep.warn(T, "No 'Faceplate ID' or 'Patch Panel' header found in row %d, so the %s labels were "
                    "not checked." % (WDATA_HEADER_ROW, WDATA_DROP_SUFFIX))
        return
    suffix = re.compile(r"[\s\-_]%s$" % re.escape(WDATA_DROP_SUFFIX), re.I)
    wrong, blank, differ = [], OrderedDict(), []
    for r in range(WDATA_FIRST_ROW, g.nrows + 1):
        if not any(g.text(r, col(c)) for c in (WDATA_MODEL_COL, WDATA_PORT_COL, WDATA_X_COL)):
            continue                                    # not an AP row
        vals = []
        for c, name in cols:
            v = g.text(r, c)
            vals.append(v)
            if not v:
                blank.setdefault(name, []).append(r)
        if any(v and not suffix.search(v) and not WDATA_W_DROP_RE.search(v) for v in vals):
            wrong.append((r, " / ".join(v or "blank" for v in vals)))
        if len(vals) == 2 and all(vals) and _drop_id(vals[0]) and _drop_id(vals[1]) \
                and _drop_id(vals[0]) != _drop_id(vals[1]):
            differ.append((r, vals[0], vals[1]))
    if wrong:
        rep.warn(T, "%s does not end with %s on %d row(s) - check whether the %s label is missing:\n%s"
                 % (" / ".join(n for _, n in cols), WDATA_DROP_SUFFIX, len(wrong), WDATA_DROP_SUFFIX,
                    "\n".join("          row %d: %s" % (r, v) for r, v in wrong)))
    # the same drop number twice in one room (D002 and D002-W1, or W002 and D002)
    dc, dname = cols[0]                        # Faceplate ID (Patch Panel if that's all there is)
    used = OrderedDict()                       # (room, D###) -> [(row, label)]
    for r in range(WDATA_FIRST_ROW, g.nrows + 1):
        v = g.text(r, dc)
        room, drop = _drop_parts(v)
        if room and drop:
            used.setdefault((room, drop), []).append((r, v))
    dups = [(k, v) for k, v in used.items() if len(v) > 1]
    if dups:
        rep.error(T, "%d drop number(s) are used more than once in the same room (%s):\n%s"
                  % (len(dups), dname, "\n".join(
                      "          room %s %s:\n%s" % (room, drop, "\n".join("              row %d '%s'" % rv
                                                                         for rv in rows))
                      for (room, drop), rows in dups)))
    if differ:
        rep.error(T, "%s and %s have different drop numbers on %d row(s):\n%s"
                 % (cols[0][1], cols[1][1], len(differ),
                    "\n".join("          row %d: %s / %s" % d for d in differ)))
    for name, rows in blank.items():
        rep.warn(T, "%s is blank (%s %s)." % (name, "row" if len(rows) == 1 else "rows", _row_ranges(rows)))


def check_network_tags(g, rep):
    """The network tag in P5 (the rest of column P refers to it) must be the
    site's borough + 1 (odd rack ID) or 2 (even rack ID).  The borough is the
    3rd character of the rack ID in A2 (26Q216 -> Queens, even -> 2)."""
    T = "Wireless_Design_Data"
    rack = clean(g.at(WDATA_RACK_CELL)).upper()
    m = re.fullmatch(r"\d{2}([A-Z])\d*(\d)", rack)
    if not m or m.group(1) not in BOROUGHS:
        rep.error(T, "RACK ID '%s' (cell %s) does not match template - network tag was not checked."
                  % (rack or "blank", WDATA_RACK_CELL))
        return
    want = "1" if int(m.group(2)) % 2 else "2"
    expected = NETWORK_TAGS[m.group(1)] + want                    # e.g. bronx2, statenIsland1
    tag = clean(g.at(WDATA_TAG_CELL))
    if tag != expected:
        rep.error(T, "Network tag '%s' should be %s - rack ID %s is %s."
                  % (tag or "blank", expected, rack, "odd" if want == "1" else "even"))


def check_wireless_equipment(g, wdata, rep):
    T = "Wireless_Equipment_List"
    counts, labels = wdata["counts"], wdata["labels"]
    dc, ec = col(WEQUIP_QTY_COLS[0]), col(WEQUIP_QTY_COLS[1])
    used = set()
    seen_lines = set()
    for r in range(1, g.nrows + 1):
        model, desc = g.text(r, col(WEQUIP_MODEL_COL)), g.text(r, col(WEQUIP_DESC_COL))
        if not model:
            continue
        for idx, (prefix, must, design) in enumerate(WIRELESS_MAP):
            if model.upper().startswith(prefix.upper()) and norm(must) in norm(desc):
                break
        else:
            continue
        if design is None or idx in seen_lines:
            continue
        seen_lines.add(idx)
        used.add(norm(design))
        exp = counts.get(norm(design), 0)
        d, e = g.get(r, dc), g.get(r, ec)
        vals = [num(v) for v in (d, e) if num(v) is not None]
        okay = all(v == exp for v in vals) and (bool(vals) or exp == 0)
        if not okay:
            rep.error(T, "%s '%s' (row %d): Wireless_Design_Data has **%d** x '%s'; D=**%s**, E=**%s**."
                      % (model, desc, r, exp, design, clean(d) or "blank", clean(e) or "blank"))
    for idx, (prefix, must, design) in enumerate(WIRELESS_MAP):
        if design and idx not in seen_lines and counts.get(norm(design), 0):
            rep.error(T, "Line %s%s not found on the sheet, but Wireless_Design_Data has **%d** x '%s'."
                      % (prefix, " (%s)" % must if must else "", counts[norm(design)], design))
    for k, v in counts.items():
        if k not in used:
            rep.warn(T, "AP model '%s' (**%d** in Wireless_Design_Data) has no matching equipment line."
                     % (labels[k], v))


# =============================================================================
# POS
# =============================================================================

def check_pos(g, notes, drop, rep):
    """Notes (POS section), the POS tab and Drop_List (POS ports) must all list
    the same switch + port pairs."""
    T = "POS"
    tab = {}
    for r in range(1, g.nrows + 1):
        port_raw, x_raw = g.text(r, col(POS_PORT_COL)), g.text(r, col(POS_X_COL))
        if not port_raw or not x_raw:
            continue
        port, x = parse_port(port_raw), parse_x(x_raw)
        if port is None or x is None:
            continue                              # header or free text
        if (x, port) in tab:
            rep.error(T, "X%d port %d is listed twice on the POS tab (rows %d and %d)."
                      % (x, port, tab[(x, port)], r))
        tab[(x, port)] = r
    pos_entries = [e for e in notes["entries"] if e["section"] == "POS" and not e.get("skip")]
    in_notes = {(e["x"], e["port"]) for e in pos_entries}
    pos_vlans = {e["vlan"] for e in pos_entries if e["vlan"]}

    # Drop_List: ports labelled as POS, plus any port Notes / the POS tab calls
    # out that exists under that switch (Notes ports: any VLAN - a wrong VLAN is
    # reported on the Drop_List tab; POS-tab-only ports: must be on a POS VLAN).
    in_drop = set(drop.get("pos", {}))
    for key in in_notes | set(tab):
        status, _, rows, _ = drop_lookup(drop, None, key[0], key[1])
        if status == "ok" and (key in in_notes or any(r["vlan"] in pos_vlans for r in rows)):
            in_drop.add(key)
    sources = [("Notes", in_notes), ("POS tab", set(tab)), ("Drop_List", in_drop)]
    for key in sorted(set().union(*(s for _, s in sources))):
        missing = [n for n, s in sources if key not in s]
        if missing:
            rep.error(T, "X%d port %d is missing from %s (listed in %s)."
                      % (key[0], key[1], " and ".join(missing),
                         " and ".join(n for n, s in sources if key in s)))
    counts = ", ".join("%s = %d" % (n, len(s)) for n, s in sources)
    rep.note(T, "POS ports: %s." % counts)


# =============================================================================
# VIDEO SERVERS & CONSOLES / CAMERA INFORMATION
# =============================================================================

def _check_ipdvs_port(tab, ref, host, x, port, drop, rep):
    status, dev, rows, _ = drop_lookup(drop, host, x, port)
    who = host or ("X%s" % x)
    if status == "no_device":
        rep.error(tab, "%s: %s is not a device in Drop_List." % (ref, who))
        return False
    if status == "no_port":
        rep.error(tab, "%s: port %s is not listed under %s in Drop_List." % (ref, port, dev))
        return False
    if not any(norm(DROP_IPDVS_LABEL) in norm(r["k"]) for r in rows):
        rep.error(tab, "%s: %s port %s is '%s' in Drop_List (row %s), expected %s."
                  % (ref, dev, port, ", ".join(r["k"] or "blank" for r in rows),
                     ", ".join(str(r["row"]) for r in rows), DROP_IPDVS_LABEL))
        return False
    return True


def _switch_table_headers(g):
    """Find the header row and every (Switch Name column, Switch Port column) pair.
    Cells that are exactly 'Switch Name' / 'Switch Port' win over longer titles
    that merely contain those words (e.g. 'Old Switch Name')."""
    for r in range(1, min(g.nrows, SWITCH_TABLE_HEADER_ROWS) + 1):
        cells = [(c, norm(t)) for c, t in g.row_cells(r)]
        names = [c for c, n in cells if n == "switchname"] or [c for c, n in cells if "switchname" in n]
        ports = [c for c, n in cells if n == "switchport"] or [c for c, n in cells if "switchport" in n]
        if names and ports:
            return r, [(nc, min(ports, key=lambda p: (p < nc, abs(p - nc)))) for nc in names]
    return None


def _ip_column(g, r0, nc):
    """Column holding the shared VPU IP for a 'Switch Name' column: the
    'VPU IP Address' header, otherwise the nearest header to its left with
    'IP' in it (e.g. 'Camera IP Address'), otherwise the column just left."""
    vpu = [c for c, t in g.row_cells(r0) if re.search(r"\bvpu\b", t, re.I) and re.search(r"\bip\b", t, re.I)]
    if vpu:
        return min(vpu, key=lambda c: (c > nc, abs(nc - c)))
    for c in range(nc - 1, 0, -1):
        if re.search(r"\bip\b", g.text(r0, c), re.I):
            return c
    return nc - 1 if nc > 1 else None


def _camera_key(text):
    """'C1-12 Interior camera' -> 'C1-12': first CAMERA_NAME_CHARS characters, up to the first space."""
    t = re.sub(r"\s*-\s*", "-", clean(text)).strip()
    return t.split()[0][:CAMERA_NAME_CHARS].upper() if t else ""


def _check_camera_name(tab, r, cam_name, host, x, port, drop, rep):
    """Drop_List description 'C1-12 ...' vs the camera name on this row (warnings only)."""
    status, dev, rows, _ = drop_lookup(drop, host, x, port)
    if status != "ok":
        return
    for d in rows:
        if not CAMERA_DESC_RE.match(d["p"]):
            continue                                   # MAC address, camera model, ... - not compared
        want, got = _camera_key(d["p"]), _camera_key(cam_name)
        if not got:
            rep.warn("Drop_List", "%s port %d (row %d): description '%s', but %s row %d has no camera name."
                     % (dev, port, d["row"], d["p"], tab, r))
        elif want != got:
            rep.warn("Drop_List", "%s port %d (row %d): description '%s' doesn't match camera '%s' "
                                  "on %s row %d."
                     % (dev, port, d["row"], d["p"], cam_name, tab, r))
        return


def check_switch_table(g, tab, drop, rep, covered, camera_names=False):
    """Verify each port under 'Switch Name' / 'Switch Port' is IOT_IPDVS in Drop_List.
    camera_names: also compare Drop_List descriptions with the camera names (camera tab)."""
    hdr = _switch_table_headers(g)
    if not hdr:
        return None
    r0, pairs = hdr
    n = 0
    seen = {}            # (x, port) -> (first row, IP on that row)
    for nc, pc in pairs:
        ipc = _ip_column(g, r0, nc)
        for r in range(r0 + 1, g.nrows + 1):
            name, port_raw = g.text(r, nc), g.text(r, pc)
            if not name and not port_raw:
                continue
            if nc == pc:
                sp = parse_switch_port(name)
                host, x, port = sp["host"], sp["x"], sp["port"]
            else:
                m = HOST_RE.search(name)
                host = m.group(1).upper() if m else None
                x, port = parse_x(name), parse_port(port_raw)
            n += 1
            ref = "Row %d (%s / %s)" % (r, name or "blank", port_raw or "blank")
            if x is None or port is None:
                rep.error(tab, "%s: switch or port is missing / unreadable." % ref)
                continue
            ip = g.text(r, ipc) if ipc else ""
            if (x, port) in seen:
                first, first_ip = seen[(x, port)]
                if ip and ip == first_ip:
                    # analog cameras behind a VPU all share its uplink port
                    # and its IP - not a duplicate (Drop_List already checked)
                    continue
                if ip and first_ip:
                    rep.error(tab, "%s: X%d port %d is already used on row %d with a different IP "
                                   "(%s here, %s on row %d)."
                              % (ref, x, port, first, ip, first_ip, first))
                else:
                    rep.error(tab, "%s: X%d port %d is already used on row %d." % (ref, x, port, first))
                continue
            seen[(x, port)] = (r, ip)
            covered.add((x, port))
            if _check_ipdvs_port(tab, ref, host, x, port, drop, rep) and camera_names:
                _check_camera_name(tab, r, g.text(r, col(CAMERA_NAME_COL)), host, x, port, drop, rep)
    # an empty table is fine: a site without cameras leaves it blank, and the
    # missing-IPDVS-info error covers sites whose Drop_List has camera ports
    return n


def check_ipdvs_coverage(tab, notes, drop, covered, rep):
    """Every IOT_IPDVS camera port in Drop_List must appear on the camera tab."""
    known = set(covered) | {(e["x"], e["port"]) for e in notes["entries"] if not e.get("skip")}
    skip = [norm(w) for w in DROP_IPDVS_NOT_CAMERA]
    for h, d in drop["devices"].items():
        for port, rows in sorted(d["ports"].items()):
            for x in rows:
                if not x["simple"] or norm(DROP_IPDVS_LABEL) not in norm(x["k"]):
                    continue
                if (d["x"], port) in known or any(w in norm(x["p"]) for w in skip):
                    continue
                rep.error(tab, "%s port %d is %s in Drop_List (row %d, %s) but is not listed in %s."
                          % (h, port, DROP_IPDVS_LABEL, x["row"], x["p"] or "no description", tab))


def _find_labelled_cells(g, pattern, max_row=80):
    """Every (row, col) whose normalised text fully matches `pattern`, top to bottom."""
    rx = re.compile(pattern)
    return [(r, c) for r in range(1, min(g.nrows, max_row) + 1)
            for c, t in g.row_cells(r) if rx.fullmatch(norm(t))]


def _find_labelled_cell(g, pattern, max_row=80):
    """First (row, col) whose normalised text fully matches `pattern`."""
    found = _find_labelled_cells(g, pattern, max_row)
    return found[0] if found else None


def _video_items(g):
    """Server / UPS / MVS switch+port values.  The cells are found by their
    labels ('NIC-1 Switch', 'IMM Port', 'UPS Switch', and 'Viewing Station n' /
    'MVS n' under a 'Switch / Port' header), so the tab layout can move around.
    When a label appears more than once (older templates, lookup lists off to
    the side) the copy that has a value next to it wins, and the fixed cells in
    the configuration are used when the labels give nothing.
    -> [(label, where, x, port, raw text, Notes regex)]"""
    def blank(v):
        return clean(v) == ""

    items = []
    labels = {"Server 1 NIC": ("nic", 1), "Server 2 NIC": ("nic", 2),
              "Server 1 IMM": ("imm", 1), "Server 2 IMM": ("imm", 2), "UPS 1": ("ups", 1)}
    for label, xc, pcell, pat in VIDEO_SPLIT_CELLS:
        choices = []                                   # (switch, port, where)
        if label in labels:
            word, n = labels[label]
            for a in _find_labelled_cells(g, r"%s\d*switch" % word):
                for b in _find_labelled_cells(g, r"%s\d*port" % word):
                    if b[1] == a[1] and 0 < b[0] - a[0] <= 3:     # 'Port' just below 'Switch'
                        choices.append((g.get(a[0], a[1] + n), g.get(b[0], b[1] + n),
                                        "%s/%s" % (a1(a[0], a[1] + n), a1(b[0], b[1] + n))))
        choices.append((g.at(xc), g.at(pcell), "%s/%s" % (xc, pcell)))
        sw, pt, where = next((ch for ch in choices if not (blank(ch[0]) and blank(ch[1]))),
                             choices[0])
        items.append((label, where, parse_x(sw), parse_port(pt),
                      "%s / %s" % (clean(sw) or "blank", clean(pt) or "blank"), pat))

    # MVS / viewing stations listed under a 'Switch / Port' column
    tables = []
    for hdr in _find_labelled_cells(g, r"switch(and)?port"):
        mvs = {}
        for r in range(hdr[0] + 1, min(g.nrows, hdr[0] + 15) + 1):
            names = " ".join(t for c, t in g.row_cells(r) if c < hdr[1])
            m = re.search(r"(?:mvs|viewing\s*station)\s*(\d+)", names, re.I)
            if m:
                mvs.setdefault(int(m.group(1)), (g.get(r, hdr[1]), a1(r, hdr[1])))
        if mvs:
            tables.append(mvs)
    # prefer the table that actually has something filled in
    mvs = next((t for t in tables if any(not blank(v) for v, _ in t.values())),
               tables[0] if tables else {})
    for label, cc, pat in VIDEO_COMBINED_CELLS:
        n = int(re.search(r"\d+", label).group(0))
        val, where = mvs.get(n, (g.at(cc), cc))
        sp = parse_switch_port(val)
        items.append((label, where, sp["x"], sp["port"], sp["raw"] or "blank", pat))
    return items


def check_video(g, notes, drop, rep, covered):
    T = "Video Servers & Consoles"
    ipdvs = [e for e in notes["entries"] if e["section"] == "IPDVS" and not e.get("skip")]
    items = _video_items(g)
    filled = sum(1 for _, _, x, port, _, _ in items if x is not None or port is not None)
    matched = set()
    for label, where, x, port, raw, pat in items:
        cands = [e for e in ipdvs if re.search(pat, e["component"].lower())]
        blank = x is None and port is None
        if not cands:
            if not blank:
                rep.warn(T, "%s is %s here but Notes IPDVS has no matching component (components there: %s)."
                         % (label, raw, ", ".join(e["component"] for e in ipdvs) or "none"))
            continue
        for e in cands:
            matched.add(id(e))
        if blank or x is None or port is None:
            rep.error(T, "%s is '%s' but Notes has %s." % (label, raw,
                      " / ".join("X%s port %s" % (e["x"], e["port"]) for e in cands)))
            continue
        if not any(e["x"] == x and e["port"] == port for e in cands):
            rep.error(T, "%s is X%d port %d but Notes IPDVS '%s' says %s."
                      % (label, x, port, cands[0]["component"],
                         " / ".join("X%s port %s" % (e["x"], e["port"]) for e in cands)))
        covered.add((x, port))
        if VIDEO_FIXED_CELLS_MUST_BE_IPDVS:
            _check_ipdvs_port(T, label, None, x, port, drop, rep)
    for e in ipdvs:
        # VPUs, encoders etc. are listed on the camera tab, not here - only
        # warn about the server / UPS / viewing-station parts this tab holds
        if id(e) not in matched and re.search(VIDEO_TAB_COMPONENTS, e["component"], re.I):
            rep.warn(T, "Notes IPDVS component '%s' (X%s port %s) was not matched to any cell on this tab."
                     % (e["component"], e["x"], e["port"]))
    return filled


# =============================================================================
# DRIVER
# =============================================================================

def run_checks(grids):
    """grids: {key: Grid or None}  ->  (Report, parsed data dict)"""
    rep = Report()
    name = {k: v[0] for k, v in SHEETS.items()}
    info = grids.get("_info") or {}
    for k in SHEETS:
        if grids.get(k) is None:
            rep.error(name[k], info.get(k) or "Tab not found in the workbook - its checks were skipped.")
        elif info.get(k):
            rep.note(name[k], info[k])

    def guard(tab, fn, *args):
        try:
            return fn(*args)
        except Exception:
            rep.error(tab, "Check stopped unexpectedly: %s" % traceback.format_exc().strip().splitlines()[-1])
            return None

    empty_notes = {"entries": [], "switches": [], "new": [], "old": [], "new_hosts": OrderedDict(),
                   "old_hosts": OrderedDict(), "by_x": {}, "locs": OrderedDict()}
    notes = (guard("Notes", parse_notes, grids["notes"], rep) if grids.get("notes") else None) or empty_notes
    diagram = (guard("Network_Diagram", parse_diagram, grids["diagram"], rep)
               if grids.get("diagram") else None) or {"instances": [], "hosts": OrderedDict()}
    drop = (guard("Drop_List", parse_drop, grids["drop"], rep)
            if grids.get("drop") else None) or {"devices": OrderedDict(), "by_x": {}, "p_header": "", "pos": {}, "uplinks": None}

    have_notes, have_drop = bool(grids.get("notes")), bool(grids.get("drop"))
    if have_notes and grids.get("diagram"):
        guard("Network_Diagram", check_diagram_vs_notes, notes, diagram, rep)
    if have_drop:
        guard("Drop_List", check_drop, notes, diagram, drop, rep)
    if grids.get("wired"):
        guard(name["wired"], check_wired, grids["wired"], notes, diagram, drop, rep)
    wdata = None
    if grids.get("wdata"):
        wdata = guard(name["wdata"], check_wireless_data, grids["wdata"], drop, rep)
    if grids.get("wequip") and wdata:
        guard(name["wequip"], check_wireless_equipment, grids["wequip"], wdata, rep)
    if grids.get("pos"):
        guard(name["pos"], check_pos, grids["pos"], notes, drop, rep)
    covered = set()                    # IPDVS ports accounted for on the video / camera tabs
    video_filled = camera_rows = 0
    if grids.get("video"):
        video_filled = guard(name["video"], check_video, grids["video"], notes, drop, rep, covered) or 0
    camera_table = False
    for k in SWITCH_TABLE_SHEETS:
        if grids.get(k):
            found = guard(name[k], check_switch_table, grids[k], name[k], drop, rep, covered,
                          k == "camera")
            if k == "camera":
                camera_table = found is not None
                camera_rows = found or 0
                if not camera_table:
                    rep.warn(name[k], "No 'Switch Name' / 'Switch Port' header found in the first %d rows."
                             % SWITCH_TABLE_HEADER_ROWS)
    # IOT_IPDVS ports on access switches, but no IPDVS information anywhere
    notes_ipdvs = any(e["section"] == "IPDVS" and not e.get("skip") for e in notes["entries"])
    no_info = have_drop and not (notes_ipdvs or video_filled or camera_rows)
    if no_info:
        ports = ["%s port %d (row %d)" % (h, port, x["row"]) for h, d in drop["devices"].items()
                 if d["x"] is not None and d["x"] not in CORE_X_NUMBERS
                 for port, rows in sorted(d["ports"].items()) for x in rows[:1]
                 if norm(DROP_IPDVS_LABEL) in norm(x["k"])]
        if ports:
            rep.error(name["video"], "Drop_List has %d %s port(s) on access switches, but there is no IPDVS "
                                     "information in Notes, %s or %s:\n%s"
                      % (len(ports), DROP_IPDVS_LABEL, name["video"], name["camera"],
                         "\n".join("          " + p_ for p_ in ports)))
    elif camera_table and have_drop:
        guard(name["camera"], check_ipdvs_coverage, name["camera"], notes, drop, covered, rep)
    return rep, {"notes": notes, "diagram": diagram, "drop": drop, "wdata": wdata}


# ---- Excel (win32com) -------------------------------------------------------

def _sheet_key(n):
    return re.sub(r"[^a-z0-9]", "", n.lower().replace("&", "and"))


# ---- Excel busy: wait instead of failing -------------------------------------
# Excel turns calls away while it's busy - recalculating, saving / AutoSave, a
# message box open, a cell being edited: "Call was rejected by callee" (and two
# relatives).  Every call made through a Patient waits and tries again instead.
EXCEL_BUSY = (-2147418111, -2147417846, -2147417856)
BUSY_WAIT_SECONDS = 120
BUSY_HINT_SECONDS = 5


class ExcelBusy(Exception):
    pass


def _retry(fn, seconds=BUSY_WAIT_SECONDS):
    start, hinted = time.time(), False
    while True:
        try:
            return fn()
        except Exception as exc:
            if getattr(exc, "hresult", None) not in EXCEL_BUSY:
                raise
            waited = time.time() - start
            if waited > seconds:
                raise ExcelBusy("Excel stayed busy for %d seconds and didn't answer. Close any message box in "
                                "Excel, press Enter or Esc if a cell is being edited, then run the check again."
                                % waited) from None
            if not hinted and waited > BUSY_HINT_SECONDS:
                hinted = True
                print("  Waiting for Excel... if it has a message box open, or a cell is being edited, "
                      "close the box or press Enter / Esc in Excel.")
            time.sleep(0.25)


def _unwrap(v):
    return object.__getattribute__(v, "_o") if isinstance(v, Patient) else v


def _wrap(v):
    if isinstance(v, Patient):
        return v
    if hasattr(v, "_oleobj_") or (callable(v) and not isinstance(v, type)):
        return Patient(v)
    return v


class Patient:
    """An Excel object whose every property read / write and method call waits
    while Excel is busy (see EXCEL_BUSY)."""
    __slots__ = ("_o",)

    def __init__(self, obj):
        object.__setattr__(self, "_o", _unwrap(obj))

    def __getattr__(self, name):
        o = object.__getattribute__(self, "_o")
        return _wrap(_retry(lambda: getattr(o, name)))

    def __setattr__(self, name, value):
        o = object.__getattribute__(self, "_o")
        _retry(lambda: setattr(o, name, _unwrap(value)))

    def __call__(self, *args, **kwargs):
        o = object.__getattribute__(self, "_o")
        args = [_unwrap(a) for a in args]
        kwargs = {k: _unwrap(v) for k, v in kwargs.items()}
        return _wrap(_retry(lambda: o(*args, **kwargs)))

    def __iter__(self):
        """A collection (wb.Worksheets ...): item by item, each one patiently."""
        o = object.__getattribute__(self, "_o")
        n = _retry(lambda: o.Count)
        for i in range(1, n + 1):
            yield _wrap(_retry(lambda i=i: o.Item(i)))


def _excel_com():
    try:
        import win32com.client
        return win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        return None


def _open_protected(pv, confirm=None):
    """Workbook behind a Protected View window: read it as-is if Excel allows,
    otherwise offer to click 'Enable Editing' for the user.
    confirm(question) -> True/False; defaults to asking in the terminal."""
    try:
        wb = pv.Workbook
        wb.Worksheets.Count                     # make sure it can be read
        return wb
    except Exception:
        pass
    if confirm is None:
        confirm = lambda q: ask(q + " (y = yes, Enter = cancel): ") == "y"
    if confirm("%s is in Protected View. Enable editing so it can be checked?" % pv.SourceName):
        try:
            return pv.Edit()
        except Exception as exc:
            print("Could not enable editing: %s" % exc)
    return None


def list_open_workbooks():
    """Every workbook open in every running Excel instance, including files in
    Protected View.  -> [(label, opener)] where opener(confirm=None) returns the
    Excel Workbook object (or None)."""
    pythoncom.CoInitialize()

    workbook_choices = []
    seen = set()

    def add(label, key, getter):
        if key not in seen:
            seen.add(key)
            workbook_choices.append((label, getter))

    # Gather all open workbooks from all running Excel instances (xlwings).
    # xlwings cannot read an Excel instance whose window is showing a file in
    # Protected View, so that instance is read directly through Excel below.
    any_failed = False
    try:
        apps = list(xw.apps)
    except Exception:
        apps, any_failed = [], True
    for app in apps:
        try:
            for wb in app.books:
                add(wb.name, wb.fullname, lambda confirm=None, wb=wb: wb.api)
        except Exception:
            any_failed = True

    xl = _excel_com()
    if xl is not None:
        if any_failed:
            try:
                for i in range(1, xl.Workbooks.Count + 1):
                    wb = xl.Workbooks(i)
                    add(wb.Name, wb.FullName, lambda confirm=None, wb=wb: wb)
            except Exception:
                pass
        # files open in Protected View ('Enable Editing' bar)
        try:
            for i in range(1, xl.ProtectedViewWindows.Count + 1):
                pv = xl.ProtectedViewWindows(i)
                add("%s  (Protected View)" % pv.SourceName, "pv:" + pv.SourcePath + pv.SourceName,
                    lambda confirm=None, pv=pv: _open_protected(pv, confirm))
        except Exception:
            pass
    return workbook_choices


def open_workbook_path(path):
    """Open a workbook file in Excel (or return it if it is already open)."""
    pythoncom.CoInitialize()
    target = os.path.normcase(os.path.abspath(path))
    xl = _excel_com()
    if xl is not None:
        try:
            for i in range(1, xl.Workbooks.Count + 1):
                wb = xl.Workbooks(i)
                if os.path.normcase(str(wb.FullName)) == target:
                    return wb
            return xl.Workbooks.Open(path)
        except Exception:
            pass
    return xw.App(visible=True, add_book=False).books.open(path).api


def select_or_open_workbook():
    workbook_choices = list_open_workbooks()

    # If there are open workbooks, let user choose one
    if workbook_choices:
        print("Select from open workbooks:")
        for idx, (label, _) in enumerate(workbook_choices, start=1):
            print(f"{idx}: {label}")

        try:
            choice = int(input("Enter number or 0 to open a new file: ").strip())
            if 1 <= choice <= len(workbook_choices):
                return workbook_choices[choice - 1][1]()
        except Exception:
            pass

    # Fallback: use active Excel instance if one exists, otherwise create one
    xl = _excel_com()
    app = None
    try:
        if xw.apps.count > 0:
            app = xw.apps.active
            if app is None:
                app = list(xw.apps)[0]
            app.api                             # fails for a Protected View window
    except Exception:
        app = None
    if app is None and xl is not None:          # open the file in the running Excel
        try:
            file_path = xl.GetOpenFilename(
                FileFilter="Excel Files (*.xlsx;*.xlsm), *.xlsx;*.xlsm",
                Title="Select an Excel workbook")
            if not file_path or file_path is False:
                return None
            return xl.Workbooks.Open(file_path)
        except Exception:
            pass
    if app is None:
        app = xw.App(visible=True, add_book=False)

    file_path = app.api.GetOpenFilename(
        FileFilter="Excel Files (*.xlsx;*.xlsm), *.xlsx;*.xlsm",
        Title="Select an Excel workbook"
    )

    if not file_path or file_path is False:
        return None

    return app.books.open(file_path).api


def resolve_sheets(sheets):
    """sheets: [(tab name, is_visible)] in workbook order.
    Only VISIBLE tabs are used.  Each expected tab is matched by exact name
    first, then by a similar name (e.g. 'Video Servers and Consoles (IP)').
    Returns ({key: tab name or None}, {key: message about the choice})."""
    visible = [n for n, v in sheets if v]
    hidden = [n for n, v in sheets if not v]
    chosen, info, claimed = {}, {}, set()

    def wanted(key):
        return [_sheet_key(n) for n in SHEETS[key]]

    for key in SHEETS:                                   # 1. exact name
        for n in visible:
            if n not in claimed and _sheet_key(n) in wanted(key):
                chosen[key] = n
                claimed.add(n)
                break
    for key in SHEETS:                                   # 2. similar name
        if key in chosen:
            continue
        best, best_score = None, 0.0
        for n in visible:
            if n in claimed:
                continue
            k = _sheet_key(n)
            for w in wanted(key):
                score = 1.0 if (k.startswith(w) or w.startswith(k)) else \
                    difflib.SequenceMatcher(None, k, w).ratio()
                if score > best_score:
                    best, best_score = n, score
        hid = [n for n in hidden if _sheet_key(n) in wanted(key)]
        if best is not None and best_score >= 0.85:
            chosen[key] = best
            claimed.add(best)
            info[key] = "Using visible tab '%s'%s." % (
                best, " (the tab '%s' is hidden and was ignored)" % hid[0] if hid else "")
        else:
            chosen[key] = None
            if hid:
                info[key] = ("The tab '%s' is hidden and no visible tab with a similar name was "
                             "found - its checks were skipped." % hid[0])
    return chosen, info


def _last_cell(ws):
    """(last row, last column) that really hold something.  Excel's UsedRange
    often runs far past the data (formatting, deleted rows - 60,000 rows on
    some Notes tabs), and reading all those empty cells is what makes a check
    slow.  Falls back to UsedRange if the search isn't possible."""
    XL_FORMULAS, XL_VALUES, XL_PART, XL_BY_ROWS, XL_BY_COLUMNS, XL_PREVIOUS = -4123, -4163, 2, 1, 2, 2
    try:
        ur = ws.UsedRange
        ur_r, ur_c = ur.Row + ur.Rows.Count - 1, ur.Column + ur.Columns.Count - 1
    except Exception:
        ur_r = ur_c = None
    last_r = last_c = 0
    found = False
    start = ws.Cells(1, 1)
    # Search both formulas and values: on a protected tab, cells with the
    # 'Hidden' protection flag are invisible to a formulas search.
    for look_in in (XL_FORMULAS, XL_VALUES):
        try:
            r = ws.Cells.Find("*", start, look_in, XL_PART, XL_BY_ROWS, XL_PREVIOUS)
            c = ws.Cells.Find("*", start, look_in, XL_PART, XL_BY_COLUMNS, XL_PREVIOUS)
        except Exception:
            continue
        found = True
        if r is not None:
            last_r = max(last_r, r.Row)
        if c is not None:
            last_c = max(last_c, c.Column)
    if not found and ur_r is not None:
        return ur_r, ur_c
    if ur_r is not None:
        try:
            protected = bool(ws.ProtectContents)
        except Exception:
            protected = False
        if protected:
            # protected template tabs (Video Servers & Consoles) often mark every
            # cell 'Hidden', which can hide them from the search above - read
            # the whole used area instead (these tabs are small)
            last_r = max(last_r, min(ur_r, 5000))
    if ur_c is not None:
        # columns are cheap compared with rows - never read fewer than UsedRange
        # has (up to a sane limit), so a value the search missed still gets read
        last_c = max(last_c, min(ur_c, 100))
        if last_r == 0 and ur_r:
            last_r = min(ur_r, 2000)
    return last_r, last_c


def read_grids(wb, progress=None):
    """wb: Excel Workbook COM object -> {key: Grid or None}.  Read only.
    progress(text) is called before each tab is read (used by the window)."""
    grids = {k: None for k in SHEETS}
    by_name = {ws.Name: ws for ws in wb.Worksheets}
    chosen, info = resolve_sheets([(ws.Name, ws.Visible == -1) for ws in wb.Worksheets])
    grids["_info"] = info
    for key in SHEETS:
        ws = by_name.get(chosen.get(key))
        if ws is None:
            continue
        if progress:
            progress("Reading %s" % ws.Name)
        last_r, last_c = _last_cell(ws)
        if last_r < 1 or last_c < 1:
            vals = ()
        else:
            vals = ws.Range(ws.Cells(1, 1), ws.Cells(last_r, last_c)).Value
            if not isinstance(vals, tuple):
                vals = ((vals,),)
        hidden = []
        if key in MERGE_CLEAN_SHEETS:
            vals, hidden, merges = _drop_values_hidden_by_merges(ws, vals)
        grids[key] = Grid(ws.Name, vals)
        grids[key].hidden = hidden
        if key in MERGE_CLEAN_SHEETS:
            grids[key].merges = merges
    return grids


def _drop_values_hidden_by_merges(ws, vals):
    """A merged block only shows its top-left cell, but the other cells can still
    hold old values (e.g. a previous hostname).  Blank those so only what is
    visible in Excel gets checked.
    Returns (cleaned rows, [(visible value, hidden value), ...],
    {(row, col) of a block's top-left: (rows, cols)}).
    Few Excel calls: a row with no merged cells costs one call, and a merged block
    is asked about once (its other cells are then known without asking)."""
    rows = [list(r) for r in vals]
    hidden, merges = [], {}
    width = max((len(r) for r in rows), default=0)
    block_of = {}                         # (row, col) inside a known merged block -> (top, left)
    for r, row in enumerate(rows, 1):
        if not any(v is not None and v != "" for v in row):
            continue
        if not any((r, c) in block_of for c in range(1, width + 1)):
            try:
                if ws.Range(ws.Cells(r, 1), ws.Cells(r, width)).MergeCells is False:
                    continue              # nothing merged on this row
            except Exception:
                pass
        for c, v in enumerate(row, 1):
            if v is None or v == "":
                continue
            top_left = block_of.get((r, c))
            if top_left is None:
                cell = ws.Cells(r, c)
                if not cell.MergeCells:
                    continue
                area = cell.MergeArea
                ar, ac, nr, nc = area.Row, area.Column, area.Rows.Count, area.Columns.Count
                for rr in range(ar, ar + nr):
                    for cc in range(ac, ac + nc):
                        block_of[(rr, cc)] = (ar, ac)
                if (ar, ac) not in merges:
                    merges[(ar, ac)] = (nr, nc)
                top_left = (ar, ac)
            ar, ac = top_left
            if (ar, ac) != (r, c):                # a hidden cell of the block - blank it
                top = rows[ar - 1][ac - 1] if ar <= len(rows) and ac <= len(rows[ar - 1]) else None
                pair = (clean(top) or "(blank)", clean(v))
                if pair not in hidden:
                    hidden.append(pair)
                row[c - 1] = None
    return rows, hidden, merges


# ---- DOE QA script hand-off --------------------------------------------------

def load_settings():
    """Everything saved between runs (QA script location, wireless fix on/off)."""
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(**changes):
    data = load_settings()
    data.update(changes)
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as fh:
            json.dump(data, fh, indent=2)
        return True
    except OSError:
        return False


def load_qa_settings():
    """-> (folder, script file name); the name falls back to QA_SCRIPT_NAME."""
    data = load_settings()
    return data.get("qa_folder") or "", data.get("qa_script") or QA_SCRIPT_NAME


def save_qa_settings(folder, script_name):
    if not save_settings(qa_folder=folder, qa_script=script_name):
        print("Could not save the script location; you will be asked again next time.")


def wireless_fix_enabled():
    """On unless it has been switched off in the window."""
    return bool(load_settings().get("fix_wireless_ids", True))


def set_wireless_fix_enabled(on):
    save_settings(fix_wireless_ids=bool(on))


def _dialog(kind, **options):
    import tkinter
    from tkinter import filedialog
    root = tkinter.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        return getattr(filedialog, kind)(parent=root, **options) or ""
    finally:
        root.destroy()


def pick_folder():
    """Folder picker; returns '' when the user cancels or closes it."""
    try:
        return _dialog("askdirectory", title="Select the folder containing the DOE QA script")
    except Exception:
        try:
            return input("Type the folder path (or press Enter to cancel): ").strip().strip('"')
        except EOFError:
            return ""


def pick_script(folder):
    """File picker opened in `folder`; returns '' when the user cancels."""
    try:
        return _dialog("askopenfilename", title="Select the DOE QA Python script",
                       initialdir=folder, filetypes=[("Python scripts", "*.py")])
    except Exception:
        try:
            return input("Type the full path of the .py file (or press Enter to cancel): ").strip().strip('"')
        except EOFError:
            return ""


def ask(prompt):
    try:
        return input(prompt).strip().lower()
    except EOFError:
        return ""


def locate_script_in(folder, expected):
    """The expected file is missing from `folder`: offer to pick the script
    (its name changes when it is updated).  Returns the file name or ''."""
    print("%s was not found in:\n  %s" % (expected, folder))
    if ask("Do you want to locate the Python script in this folder? (y = yes, Enter = no): ") != "y":
        return ""
    path = pick_script(folder)
    if not path or not os.path.isfile(path):
        return ""
    return os.path.normpath(path)


def find_qa_script():
    """Return the full path of the QA script, or None when the user gives up."""
    folder, name = load_qa_settings()
    if folder and not os.path.isdir(folder):
        print("The saved DOE QA script folder is no longer accessible:\n  %s\nPlease select it again." % folder)
        folder = ""
    while True:
        if not folder:
            print("Select the folder with the DOE QA script...")
            folder = pick_folder()
            folder = os.path.normpath(folder) if folder else ""
        if folder:
            path = os.path.join(folder, name)
            if not os.path.isfile(path):
                path = locate_script_in(folder, name)
            if path:
                save_qa_settings(os.path.dirname(path), os.path.basename(path))
                return path
            folder = ""
        print("DOE QA script aborted.")
        if ask("Do you want to try again or exit? (y = try again, Enter = exit): ") != "y":
            return None


def qa_xlsx_files(folder):
    """The .xlsx files in the DOE QA folder (Excel's ~$ lock files ignored).
    Raises OSError if the folder can't be read."""
    return sorted(f for f in os.listdir(folder)
                  if f.lower().endswith(".xlsx") and not f.startswith("~$")
                  and os.path.isfile(os.path.join(folder, f)))


def same_workbook(found, checked_name):
    """Is the file in the DOE QA folder the workbook that was checked?
    Compared by file name, ignoring upper/lower case and the extension."""
    def stem(n):
        return os.path.splitext(os.path.basename(str(n)))[0].strip().lower()
    return stem(found) == stem(checked_name)


def qa_folder_ready(folder, checked_name=None):
    """The DOE QA script expects exactly one .xlsx in its folder, normally the
    workbook that was just checked.  Keep checking until that is true, or the
    user chooses to go ahead / exit.  -> True to go ahead."""
    while True:
        try:
            files = qa_xlsx_files(folder)
        except OSError as exc:
            print("Could not read the folder %s: %s" % (folder, exc))
            files = None
        if files is not None and len(files) == 1:
            print("Excel file found: %s" % files[0])
            if not checked_name or same_workbook(files[0], checked_name):
                return True
            print("This is not the workbook that was just checked (%s)." % checked_name)
            answer = ask("Continue with this file? (y = continue, r = check the folder again, Enter = exit): ")
            if answer == "y":
                return True
            if answer == "r":
                continue
            print("DOE QA script aborted.")
            return False
        if files is not None:
            if not files:
                print("\nNo Excel file (.xlsx) was found in:\n  %s" % folder)
            else:
                print("\n%d Excel files (.xlsx) were found in:\n  %s\n%s"
                      % (len(files), folder, "\n".join("    " + f for f in files)))
            print("There must be exactly 1 .xlsx file in this folder for the DOE QA script.")
        if ask("Fix the folder, then press y to check again (Enter = exit): ") != "y":
            print("DOE QA script aborted.")
            return False


def python_for_scripts():
    """Command that runs a .py file.  Normally the Python running this script; in a
    PyInstaller .exe that is the .exe itself, so look for Python on the PC instead.
    -> list such as ['C:\\...\\python.exe'] or ['C:\\Windows\\py.exe', '-3'], or None."""
    if not getattr(sys, "frozen", False):
        exe = sys.executable
        if os.path.basename(exe).lower() == "pythonw.exe":       # the QA script needs a console
            exe = os.path.join(os.path.dirname(exe), "python.exe")
        return [exe]
    for cmd in (["python"], ["py", "-3"]):
        found = shutil.which(cmd[0])
        if found and "windowsapps" not in found.lower():         # skip the Microsoft Store stub
            return [found] + cmd[1:]
    return None


def clean_child_environment():
    """Environment for starting the PC's own Python from the PyInstaller .exe.
    The .exe points Tcl/Tk and its own settings at its temporary folder, and
    Windows passes that on - the QA script's Python would then load the .exe's
    copies (tkinter file dialogs fail, or Python doesn't start at all)."""
    env = dict(os.environ)
    if getattr(sys, "frozen", False):
        bundle = os.path.normcase(getattr(sys, "_MEIPASS", "") or "")
        for k in list(env):
            if k.startswith(("_PYI", "_MEIPASS", "PYINSTALLER")) or (
                    bundle and k in ("TCL_LIBRARY", "TK_LIBRARY", "PYTHONHOME", "PYTHONPATH")
                    and bundle in os.path.normcase(env[k])):
                env.pop(k, None)
        if bundle:                              # the .exe's folder at the front of PATH
            env["PATH"] = os.pathsep.join(p for p in env.get("PATH", "").split(os.pathsep)
                                          if bundle not in os.path.normcase(p))
        try:                                    # undo the .exe's DLL folder for child processes
            import ctypes
            ctypes.windll.kernel32.SetDllDirectoryW(None)
        except Exception:
            pass
    return env


def start_qa_window(python, script):
    """Start the QA script in its own Command Prompt window, which stays open when
    the script ends or fails, so its output and any error can be read."""
    cmdline = subprocess.list2cmdline(python + [script])
    title = "DOE QA - %s" % os.path.basename(script)
    return subprocess.Popen('cmd /s /k "title %s & %s"' % (title, cmdline), cwd=os.path.dirname(script),
                            env=clean_child_environment(),
                            creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0))


def run_qa_script(checked_name=None):
    script = find_qa_script()
    if not script:
        return
    if not qa_folder_ready(os.path.dirname(script), checked_name):
        return
    python = python_for_scripts()
    if not python:
        print("Python was not found on this PC, so the DOE QA script can't be run from here.")
        return
    print("\nRunning %s ...\n" % script)
    # same terminal; this script ends when the QA script ends
    subprocess.call(python + [script], cwd=os.path.dirname(script))


def windows_username():
    """The Windows login name of whoever is running this, e.g. 'lli'."""
    name = os.environ.get("USERNAME") or ""
    if not name:
        try:
            import getpass
            name = getpass.getuser()
        except Exception:
            name = ""
    return name.split("\\")[-1].strip().lower()          # DOMAIN\lli -> lli


def special_access():
    """True when this Windows user is in SPECIAL_USERS."""
    return windows_username() in {u.strip().lower() for u in SPECIAL_USERS if u.strip()}


def tab_order():
    return [v[0] for v in SHEETS.values()]


def _is_number_text(v):
    if not isinstance(v, str) or not v.strip():
        return None
    try:
        f = float(v.strip())
    except ValueError:
        return None
    return f if math.isfinite(f) else None


def fix_wireless_ids(wb):
    """Convert Wireless_Design_Data column A (row 5 down) to real numbers and
    format it "0".  Only cells holding a number stored as text are rewritten;
    formulas, error values, blanks and real text are left alone.
    -> [lines describing what happened]"""
    names = [(ws.Name, ws.Visible == -1) for ws in wb.Worksheets]
    chosen, _ = resolve_sheets(names)
    name = chosen.get("wdata")
    if not name:
        return ["Skipped - no Wireless_Design_Data tab in this workbook."]
    ws = wb.Worksheets(name)
    c, r0 = WDATA_FIX_COL, WDATA_FIX_FIRST_ROW
    XL_UP, XL_CALC_MANUAL = -4162, -4135
    last = ws.Cells(ws.Rows.Count, c).End(XL_UP).Row
    if last < r0:
        return ["Skipped - no data in %s!%s%d and below." % (name, c, r0)]
    rng = ws.Range("%s%d:%s%d" % (c, r0, c, last))
    values, formulas = rng.Value, rng.Formula
    if not isinstance(values, tuple):
        values, formulas = ((values,),), ((formulas,),)

    updated = skipped = 0
    changes = []                                   # (row, number)
    for i, (v, f) in enumerate(zip(values, formulas)):
        v, f = v[0], f[0]
        if isinstance(f, str) and f.startswith("="):
            # a formula: counted like the cell it shows, but never overwritten
            ok = isinstance(v, (int, float)) and not isinstance(v, bool) and excel_error(v) is None
            updated, skipped = updated + ok, skipped + (not ok)
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool) and excel_error(v) is None:
            updated += 1                           # already a number
            continue
        n = _is_number_text(v)
        if n is None:
            skipped += 1                           # blank, text, error value, date
            continue
        changes.append((r0 + i, n))
        updated += 1

    xl = wb.Application
    saved = (xl.ScreenUpdating, xl.EnableEvents, xl.Calculation)
    try:
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.Calculation = XL_CALC_MANUAL
        # write each run of neighbouring rows in one go
        k = 0
        while k < len(changes):
            j = k
            while j + 1 < len(changes) and changes[j + 1][0] == changes[j][0] + 1:
                j += 1
            run = changes[k:j + 1]
            target = ws.Range("%s%d:%s%d" % (c, run[0][0], c, run[-1][0]))
            target.Value = tuple((n,) for _, n in run) if len(run) > 1 else run[0][1]
            k = j + 1
        rng.NumberFormat = "0"
    except Exception as exc:
        msg = getattr(exc, "excepinfo", None)
        msg = (msg[2] if msg and len(msg) > 2 and msg[2] else str(exc)).strip()
        return ["Could not update %s column %s: %s" % (name, c, msg),
                "If the tab is protected, unprotect it (Review > Unprotect Sheet) and run again."]
    finally:
        try:
            xl.ScreenUpdating, xl.EnableEvents, xl.Calculation = saved
        except Exception:
            pass
    lines = ["Cells updated: %d" % updated, "Cells skipped: %d" % skipped]
    if changes:
        lines.append("%d of them were numbers stored as text and have been converted. "
                     "Save the workbook to keep the change." % len(changes))
    return lines


def check_workbook_report(wb, progress=None, fix_wireless=None):
    """Optionally fix Wireless_Design_Data column A, then read the workbook and
    run every check -> Report (the fix's result is printed at the bottom).
    fix_wireless=None uses the saved setting."""
    wb = Patient(wb)                     # every Excel call waits while Excel is busy
    if fix_wireless is None:
        fix_wireless = wireless_fix_enabled()
    fix_lines = None
    if fix_wireless:
        if progress:
            progress("Fixing Wireless_Design_Data column %s" % WDATA_FIX_COL)
        try:
            fix_lines = fix_wireless_ids(wb)
        except Exception as exc:
            fix_lines = ["Could not run: %s" % exc]
    grids = read_grids(wb, progress)
    if progress:
        progress("Comparing the tabs")
    rep, parsed = run_checks(grids)
    rep.parsed = parsed                  # kept for the restricted tools (Notes VLAN counts)
    rep.parsed["notes_grid"] = grids.get("notes")
    if fix_lines is not None:
        rep.footer.append((WDATA_FIX_TITLE, fix_lines))
    return rep


def check_workbook(wb):
    """Run the checks and print the results.  -> the workbook's file name."""
    name = str(wb.Name)
    print("\nReading %s ...\n" % name)
    rep = check_workbook_report(wb)
    print("Workbook: %s" % name)
    print(rep.render(tab_order()))
    return name


def main():
    wb = None
    checked_name = None                        # file name of the workbook last checked
    try:
        wb = select_or_open_workbook()
        if wb is None:
            print("No workbook selected.")
        else:
            checked_name = check_workbook(wb)
    except Exception:
        traceback.print_exc()
    while True:
        choice = ask("\nAre all the errors fixed? Do you want to re-run PAB checker or run DOE QA script? "
                     "(r = re-run PAB checker, q = DOE QA script, Enter = exit): ")
        if choice == "r":
            try:
                if wb is None:
                    wb = select_or_open_workbook()
                if wb is None:
                    print("No workbook selected.")
                else:
                    checked_name = check_workbook(wb)   # same workbook, read again as it is now
            except Exception:
                traceback.print_exc()
                wb = None                      # e.g. workbook was closed - ask again next time
        elif choice == "q":
            run_qa_script(checked_name)
            return 0
        else:
            return 0


if __name__ == "__main__":
    import pythoncom
    import xlwings as xw
    sys.exit(main())
