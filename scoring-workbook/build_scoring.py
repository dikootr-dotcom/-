# -*- coding: utf-8 -*-
"""Build the English scoring workbook (Pro / Sport / Novice) for paragliding aerobatics events.

Layout follows the judges' paper sheet: one block per pilot, manoeuvre names typed
across (variants written in the name, e.g. "twisted infinity tumbling twisted exit"),
each judge's score under each manoeuvre, then choreography, then landing.

Usage: python build_scoring.py out.xlsx [--example]
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

OUT = sys.argv[1]
EXAMPLE = "--example" in sys.argv

N_PILOTS = 30      # pilot blocks per round sheet (and pilots per group)
NJ = 5             # judge rows per block
NM = 12            # manoeuvre columns per block
HEAD = 6           # header row of round sheets
FIRST = 7          # first block row
RK_FIRST = 7
RK_LAST = RK_FIRST + N_PILOTS - 1
N_ALIAS = 400
MAN_ROWS = 60

MC = [L(3 + j) for j in range(NM)]          # C..N
M1, MN = MC[0], MC[-1]

FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_small = Font(name=FONT, size=9)
f_bold = Font(name=FONT, size=10, bold=True)
f_name = Font(name=FONT, size=10, bold=True, color="0000FF")
f_title = Font(name=FONT, size=14, bold=True, color="1F3A5F")
f_head = Font(name=FONT, size=9, bold=True, color="FFFFFF")
f_input = Font(name=FONT, size=10, color="0000FF")
f_note = Font(name=FONT, size=9, color="555555")
f_warn = Font(name=FONT, size=8, color="C00000")
f_grey = Font(name=FONT, size=9, color="999999")
fill_head = PatternFill("solid", fgColor="1F3A5F")
fill_head2 = PatternFill("solid", fgColor="5B6F86")
fill_input = PatternFill("solid", fgColor="FFF9D6")
fill_name = PatternFill("solid", fgColor="FFF0B3")
fill_calc = PatternFill("solid", fgColor="EEF1F5")
fill_key = PatternFill("solid", fgColor="DCEBD7")
fill_off = PatternFill("solid", fgColor="E6E6E6")
thin = Side(style="thin", color="B9C2CF")
thick = Side(style="medium", color="1F3A5F")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
border_top = Border(left=thin, right=thin, top=thick, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def q(name):
    return "'" + name + "'"


def head(ws, row, col, text, width=None, fill=fill_head, comment=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font, c.fill, c.alignment, c.border = f_head, fill, center, border
    if width:
        ws.column_dimensions[L(col)].width = width
    if comment:
        c.comment = Comment(comment, "Scoring")
    return c


def style(ws, r1, r2, c1, c2, kind, fmt=None, top=False):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border_top if (top and r == r1) else border
            if kind == "input":
                cell.font, cell.fill = f_input, fill_input
            elif kind == "name":
                cell.font, cell.fill = f_name, fill_name
            elif kind == "calc":
                cell.font, cell.fill = f_norm, fill_calc
            elif kind == "key":
                cell.font, cell.fill = f_bold, fill_key
            elif kind == "warn":
                cell.font, cell.fill = f_warn, fill_calc
            elif kind == "off":
                cell.font, cell.fill = f_grey, fill_off
            elif kind == "label":
                cell.font, cell.fill = f_small, fill_calc
            cell.alignment = left if kind in ("warn", "label") else center
            if fmt:
                cell.number_format = fmt


def title_block(ws, title, lines):
    ws["A1"] = title
    ws["A1"].font = f_title
    for i, t in enumerate(lines):
        ws.cell(row=2 + i, column=1, value=t).font = f_note


def add_list(ws, rng, formula, prompt=None, strict=True):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.error = "Please choose from the list"
    dv.errorTitle = "Invalid entry"
    dv.showErrorMessage = strict
    if prompt:
        dv.prompt = prompt
        dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)


SC_FMT = '[>10]0\\.0;0.0'   # 47 is shown as 4.7 (shorthand), 8 as 8.0


def sc_avg(rng):
    """Average of judge scores where a number above 10 is shorthand for one decimal (47 = 4.7)."""
    return f'(SUMIF({rng},"<=10")+SUMIF({rng},">10")/10)/COUNT({rng})'


def add_score(ws, rng):
    tl = rng.split(":")[0]
    dv = DataValidation(type="custom", allow_blank=True,
                        formula1=f"OR(AND({tl}>=0,{tl}<=10),AND({tl}>10,{tl}<=100,{tl}=INT({tl})))")
    dv.error = "Type 0-10 (e.g. 7.5 or 10) or the shorthand without the decimal point (47 = 4.7, 100 = 10.0)"
    dv.errorTitle = "Invalid score"
    ws.add_data_validation(dv)
    dv.add(rng)


def add_num(ws, rng, hi):
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2=str(hi), allow_blank=True)
    dv.error = f"Score must be between 0 and {hi}"
    dv.errorTitle = "Invalid score"
    ws.add_data_validation(dv)
    dv.add(rng)


def subst(expr, pairs):
    for a, b in pairs:
        expr = f'SUBSTITUTE({expr},"{a}","{b}")'
    return expr


# ======================================================================= data
BK = ["T", "TE", "FT", "DT", "DTS", "HC", "CS", "TTS", "R", "F", "DF"]
BLABEL = ["TW", "TE", "FT", "DT", "DTS", "HC", "CS", "TTS", "REV", "FLIP", "DFLIP"]
BNAME = ["Twisted (entry)", "Twisted Exit", "Full Twisted", "Devil Twist", "Devil Twist Stall",
         "Hardcore Entry", "Cab Slide", "To Twisted SAT", "Reverse", "Flip", "Double Flip"]
TOK = ["#tw", "#te", "#ft", "#dt", "#dts", "#hc", "#cs", "#tts", "#rv", "#fl", "#df"]
TWISTED_TOK = TOK[:8]
# what judges may write -> token (applied in this order; longest phrases first)
TOKEN_STEPS = [
    [(" devil twist stall ", " #dts "), (" dts ", " #dts "), (" devil twist ", " #dt "), (" devil ", " #dt "),
     (" dt ", " #dt "), (" twisted exit ", " #te "), (" twist exit ", " #te "), (" te ", " #te "),
     (" full twisted ", " #ft "), (" full twist ", " #ft "), (" ft ", " #ft "),
     (" to twisted sat ", " to sat #tts "), (" tts ", " #tts ")],
    [(" twisted ", " #tw "), (" tw ", " #tw "), (" hardcore ", " #hc "), (" hard core ", " #hc "), (" hc ", " #hc "),
     (" cab slide ", " #cs "), (" cabslide ", " #cs "), (" cs ", " #cs "),
     (" reversed ", " #rv "), (" reverse ", " #rv "), (" rev ", " #rv ")],
    [(" double flipped ", " #df "), (" double flip ", " #df "), (" df ", " #df "), (" misty flip ", " misty "),
     (" flipped ", " #fl "), (" flip ", " #fl "),
     (" left ", " #lt "), (" l ", " #lt "), (" right ", " #rt "), (" r ", " #rt ")],
]
STRIP = ["#dts", "#dt", "#te", "#ft", "#tts", "#tw", "#hc", "#cs", "#rv", "#df", "#fl", "#lt", "#rt"]
NORMALISE = [("-", " "), ("_", " "), (",", " "), ("+", " "), ("/", " "), (".", " "), ("(", " "), (")", " "),
             ("\u00a0", " "), ("\u3000", " "), ("\t", " "), ("\uff0c", " "), ("\uff08", " "), ("\uff09", " "),
             ("\u3001", " "), ("\uff0d", " "), ("CHAR10", " ")]

# name, FAI no., pro coef, bonus dict
PRO = [
    ("Tail Slide", "5.1.1", 1.15, dict(T=6, TE=4.5)),
    ("SAT", "5.1.2", 1.25, dict(T=2.5)),
    ("Asymmetric Spiral", "5.1.3", 1.35, dict(T=2.5)),
    ("Wingovers", "5.1.4", 1.35, dict(T=3.5)),
    ("Looping", "5.1.5", 1.50, dict(T=3.5)),
    ("Asymmetric SAT", "5.1.6", 1.55, dict(T=2.5)),
    ("Stall", "5.1.7", 1.60, dict(T=2.5, TE=4.5, DT=7, F=4.5, DF=5.5)),
    ("Misty Flip", "5.1.8", 1.65, dict(T=2.5, TE=3.5, FT=6)),
    ("X-Chopper", "5.1.9", 1.70, dict(T=3.5, TE=4.5)),
    ("X-Chopper to SAT", "5.1.10", 1.85, dict(T=4, FT=9, DT=8.5)),
    ("Misty to SAT", "5.1.11", 1.70, dict(T=3, FT=6, DT=6, TTS=3)),
    ("Helicopter", "5.1.12", 1.70, dict(T=3, TE=3, FT=9)),
    ("Mac Twist", "5.1.13", 1.70, dict(T=3.5)),
    ("Misty to Helicopter", "5.1.14", 1.75, dict(T=3, R=3, F=3)),
    ("Misty to Misty", "5.1.15", 1.75, dict(T=3.5, TE=4)),
    ("Twister", "5.1.16", 1.80, dict()),
    ("Tumbling", "5.1.17", 1.80, dict(T=3.5, TE=4.5, DT=2, HC=5, CS=2, F=5)),
    ("Anti-Rhythmic SAT", "5.1.18", 1.80, dict(T=3, HC=4)),
    ("SAT to Helicopter", "5.1.19", 1.85, dict(T=4, R=4)),
    ("Helicopter to SAT", "5.1.20", 1.85, dict(T=4.5, R=4)),
    ("Mac Twist to SAT", "5.1.21", 1.85, dict(T=4, FT=8, DT=6.5)),
    ("Mac Twist to Helicopter", "5.1.22", 1.85, dict(T=4, DT=7, R=3.5)),
    ("Infinity Tumbling", "5.1.23", 1.85, dict(T=3.5, TE=4.5, DT=2, HC=5, CS=2, F=5)),
    ("Cowboy", "5.1.24", 1.90, dict(T=4, DT=8, R=4.5)),
    ("SuperCowboy", "5.1.25", 1.90, dict(T=4, DT=8, R=4.5)),
    ("Corkscrew", "5.1.26", 1.90, dict(T=4.5, DT=7, R=4.5)),
    ("Joker", "5.1.27", 1.90, dict(T=4.5, DT=7, R=4.5)),
    ("Mac Twist to Tumbling", "5.1.28", 1.95, dict(T=2.5, TE=4.5, DT=2, CS=2)),
    ("Rhythmic SAT", "5.1.29", 1.95, dict(T=4, TE=4.5, DT=2)),
    ("Esfera", "5.1.30", 1.95, dict(T=6)),
    ("X-Chopper to Tumbling", "5.1.31", 1.95, dict(T=3.5, TE=3, FT=7.5, DT=2, HC=7.5, CS=2)),
    ("Super Stall to Infinity", "5.1.32", 2.00, dict(T=2.5, TE=3, FT=6.5, DT=2, DTS=7.5, CS=2, F=6.5)),
    ("Flat Stall to Infinity", "5.1.33", 2.05, dict(T=2.5, TE=3, FT=6.5, DT=2, DTS=7.5, CS=2, F=6.5)),
    ("MacFly", "5.1.34", 2.10, dict(T=3.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("MistyFly", "5.1.35", 2.10, dict(T=2.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("HeliFly", "5.1.36", 2.10, dict(T=3, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("SatFly", "5.1.37", 2.10, dict(T=3.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("Misty to Tumbling", "5.1.38", 2.15, dict(T=6, TE=4.5, DT=2, CS=2)),
]
STALLINF = {"Super Stall to Infinity", "Flat Stall to Infinity", "MacFly", "MistyFly", "HeliFly", "SatFly"}
TUMBLE = {"Tumbling", "Anti-Rhythmic SAT", "Infinity Tumbling", "Mac Twist to Tumbling", "Rhythmic SAT",
          "Esfera", "X-Chopper to Tumbling", "Misty to Tumbling"} | STALLINF
REPEATABLE = {"Tail Slide", "Wingovers", "Stall"}
SPORT = {"SAT": 1.40, "Asymmetric Spiral": 1.45, "Wingovers": 1.45, "Looping": 1.60, "Asymmetric SAT": 1.65,
         "Stall": 1.60, "Misty Flip": 1.80, "X-Chopper": 1.80, "Misty to SAT": 1.80, "Helicopter": 1.85,
         "Mac Twist": 1.80, "Misty to Helicopter": 1.90, "Misty to Misty": 1.85, "Twister": 1.90,
         "Tumbling": 1.65, "Anti-Rhythmic SAT": 1.65, "SAT to Helicopter": 1.90, "Helicopter to SAT": 1.85,
         "Mac Twist to Helicopter": 1.90, "Infinity Tumbling": 1.70, "Rhythmic SAT": 1.80,
         "Cowboy": 2.00, "Corkscrew": 2.00, "Joker": 2.00}
SPORT_OPT = {"Cowboy", "Corkscrew", "Joker"}
SPORT_TUMBLE = {"Tumbling", "Anti-Rhythmic SAT", "Infinity Tumbling", "Rhythmic SAT"}
SPORT_REPEAT = {"Wingovers", "Stall"}
NOVICE = {  # name: (type, left/right?, minimum)
    "Tail Slide": ("List", "No", "Stable backward flight, wing open, >= 3 s"),
    "SAT": ("List", "Yes", ">= 2 rotations"),
    "Asymmetric Spiral": ("List", "Yes", "Continuous swinging turns in one direction"),
    "Wingovers": ("List", "No", "2 per side, 135 deg"),
    "Looping": ("List", "Yes", ">= 135 deg"),
    "Stall": ("List", "No", ">= 45 deg backward pitch"),
    "Asymmetric SAT": ("Optional", "No", ">= 2 rotations; counts once per run"),
}
PRO_NOTES = {
    "Stall": "Twisted and Devil Twist exclusive; repeatable without deduction",
    "Misty to SAT": "Twisted / Full Twisted / To Twisted SAT / Devil Twist exclusive",
    "Tumbling": "Twisted / Hardcore / Cab Slide exclusive",
    "Infinity Tumbling": "Twisted / Hardcore / Cab Slide exclusive",
    "X-Chopper to Tumbling": "Not in the same run as stall-to-infinity manoeuvres",
    "Super Stall to Infinity": "Twisted / Full Twisted / Devil Twist Stall exclusive",
    "Flat Stall to Infinity": "Must be the first manoeuvre",
    "Misty to Tumbling": "Not in the same run as stall-to-infinity manoeuvres",
    "Tail Slide": "Repeatable without deduction", "Wingovers": "Repeatable without deduction",
}
ALIASES = [
    ("tail slide", "Tail Slide"), ("tailslide", "Tail Slide"),
    ("sat", "SAT"),
    ("asymmetric spiral", "Asymmetric Spiral"), ("asym spiral", "Asymmetric Spiral"),
    ("wingover", "Wingovers"), ("wingovers", "Wingovers"), ("wing over", "Wingovers"), ("wing overs", "Wingovers"),
    ("looping", "Looping"), ("loop", "Looping"),
    ("asymmetric sat", "Asymmetric SAT"), ("asym sat", "Asymmetric SAT"), ("asymetric sat", "Asymmetric SAT"),
    ("stall", "Stall"), ("full stall", "Stall"),
    ("misty", "Misty Flip"), ("mistyflip", "Misty Flip"),
    ("x chopper", "X-Chopper"), ("xchopper", "X-Chopper"), ("chopper", "X-Chopper"),
    ("x chopper to sat", "X-Chopper to SAT"), ("xchopper to sat", "X-Chopper to SAT"), ("chopper to sat", "X-Chopper to SAT"),
    ("misty to sat", "Misty to SAT"),
    ("helicopter", "Helicopter"), ("heli", "Helicopter"), ("helico", "Helicopter"),
    ("mac twist", "Mac Twist"), ("mactwist", "Mac Twist"), ("mac", "Mac Twist"),
    ("misty to helicopter", "Misty to Helicopter"), ("misty to heli", "Misty to Helicopter"), ("misty to helico", "Misty to Helicopter"),
    ("misty to misty", "Misty to Misty"),
    ("twister", "Twister"),
    ("tumbling", "Tumbling"), ("tumble", "Tumbling"),
    ("anti rhythmic sat", "Anti-Rhythmic SAT"), ("anti rhythmic", "Anti-Rhythmic SAT"), ("antirhythmic", "Anti-Rhythmic SAT"),
    ("anti rythmic", "Anti-Rhythmic SAT"), ("anti rythmic sat", "Anti-Rhythmic SAT"),
    ("sat to helicopter", "SAT to Helicopter"), ("sat to heli", "SAT to Helicopter"), ("sat to helico", "SAT to Helicopter"),
    ("helicopter to sat", "Helicopter to SAT"), ("heli to sat", "Helicopter to SAT"), ("helico to sat", "Helicopter to SAT"),
    ("mac twist to sat", "Mac Twist to SAT"), ("mactwist to sat", "Mac Twist to SAT"), ("mac to sat", "Mac Twist to SAT"),
    ("mac twist to helicopter", "Mac Twist to Helicopter"), ("mac twist to heli", "Mac Twist to Helicopter"),
    ("mactwist to heli", "Mac Twist to Helicopter"), ("mac to heli", "Mac Twist to Helicopter"), ("mac to helico", "Mac Twist to Helicopter"),
    ("infinity tumbling", "Infinity Tumbling"), ("infinity", "Infinity Tumbling"), ("infinite tumbling", "Infinity Tumbling"),
    ("infinite", "Infinity Tumbling"), ("inf tumbling", "Infinity Tumbling"), ("inf", "Infinity Tumbling"),
    ("cowboy", "Cowboy"), ("supercowboy", "SuperCowboy"), ("super cowboy", "SuperCowboy"),
    ("corkscrew", "Corkscrew"), ("cork screw", "Corkscrew"), ("joker", "Joker"),
    ("mac twist to tumbling", "Mac Twist to Tumbling"), ("mactwist to tumbling", "Mac Twist to Tumbling"),
    ("mac to tumbling", "Mac Twist to Tumbling"), ("mac twist to tumble", "Mac Twist to Tumbling"),
    ("rhythmic sat", "Rhythmic SAT"), ("rhythmic", "Rhythmic SAT"), ("rythmic sat", "Rhythmic SAT"), ("rythmic", "Rhythmic SAT"),
    ("esfera", "Esfera"),
    ("x chopper to tumbling", "X-Chopper to Tumbling"), ("xchopper to tumbling", "X-Chopper to Tumbling"),
    ("chopper to tumbling", "X-Chopper to Tumbling"),
    ("super stall to infinity", "Super Stall to Infinity"), ("super stall to infinity tumbling", "Super Stall to Infinity"),
    ("superstall to infinity", "Super Stall to Infinity"), ("super stall infinity", "Super Stall to Infinity"),
    ("flat stall to infinity", "Flat Stall to Infinity"), ("flat stall to infinity tumbling", "Flat Stall to Infinity"),
    ("flat stall infinity", "Flat Stall to Infinity"),
    ("macfly", "MacFly"), ("mac fly", "MacFly"), ("mistyfly", "MistyFly"), ("misty fly", "MistyFly"),
    ("helifly", "HeliFly"), ("heli fly", "HeliFly"), ("satfly", "SatFly"), ("sat fly", "SatFly"),
    ("misty to tumbling", "Misty to Tumbling"), ("misty to tumble", "Misty to Tumbling"),
]
# more spellings judges use (combinations with twisted / reverse / flip / L / R are NOT needed here)
ALIASES += [
    ("tail", "Tail Slide"), ("tail slides", "Tail Slide"),
    ("asymetric spiral", "Asymmetric Spiral"), ("asym spirals", "Asymmetric Spiral"), ("asymmetric spirals", "Asymmetric Spiral"),
    ("wo", "Wingovers"), ("loopings", "Looping"), ("loops", "Looping"),
    ("asymm sat", "Asymmetric SAT"), ("asymetrique sat", "Asymmetric SAT"),
    ("fullstall", "Stall"), ("misty flips", "Misty Flip"), ("mistys", "Misty Flip"),
    ("x chopper sat", "X-Chopper to SAT"), ("chopper sat", "X-Chopper to SAT"), ("xchopper sat", "X-Chopper to SAT"),
    ("misty sat", "Misty to SAT"), ("helicopters", "Helicopter"), ("helicoptere", "Helicopter"),
    ("mc twist", "Mac Twist"), ("mac twists", "Mac Twist"),
    ("misty heli", "Misty to Helicopter"), ("misty helico", "Misty to Helicopter"), ("misty helicopter", "Misty to Helicopter"),
    ("misty misty", "Misty to Misty"), ("twisters", "Twister"), ("tumb", "Tumbling"), ("tumblings", "Tumbling"),
    ("antirhythmic sat", "Anti-Rhythmic SAT"), ("antirythmic", "Anti-Rhythmic SAT"), ("antirythmic sat", "Anti-Rhythmic SAT"),
    ("anti rhytmic", "Anti-Rhythmic SAT"), ("anti rhytmic sat", "Anti-Rhythmic SAT"),
    ("sat heli", "SAT to Helicopter"), ("sat helico", "SAT to Helicopter"), ("sat helicopter", "SAT to Helicopter"),
    ("heli sat", "Helicopter to SAT"), ("helico sat", "Helicopter to SAT"), ("helicopter sat", "Helicopter to SAT"),
    ("mac sat", "Mac Twist to SAT"), ("mac twist sat", "Mac Twist to SAT"), ("mactwist sat", "Mac Twist to SAT"),
    ("mac heli", "Mac Twist to Helicopter"), ("mac helico", "Mac Twist to Helicopter"), ("mac twist heli", "Mac Twist to Helicopter"),
    ("mac twist to helico", "Mac Twist to Helicopter"), ("mactwist heli", "Mac Twist to Helicopter"),
    ("infinity tumble", "Infinity Tumbling"), ("infinity tumb", "Infinity Tumbling"), ("inf tumb", "Infinity Tumbling"),
    ("inf tumble", "Infinity Tumbling"), ("infinite tumble", "Infinity Tumbling"), ("infinities", "Infinity Tumbling"),
    ("cowboys", "Cowboy"), ("super cow boy", "SuperCowboy"), ("cow boy", "Cowboy"),
    ("cork", "Corkscrew"), ("corkscrews", "Corkscrew"), ("jokers", "Joker"),
    ("mac tumbling", "Mac Twist to Tumbling"), ("mac twist tumbling", "Mac Twist to Tumbling"), ("mac to tumble", "Mac Twist to Tumbling"),
    ("mactwist tumbling", "Mac Twist to Tumbling"),
    ("rhytmic", "Rhythmic SAT"), ("rhytmic sat", "Rhythmic SAT"),
    ("x chopper tumbling", "X-Chopper to Tumbling"), ("chopper tumbling", "X-Chopper to Tumbling"), ("x chopper to tumble", "X-Chopper to Tumbling"),
    ("super stall to inf", "Super Stall to Infinity"), ("super stall to infinite", "Super Stall to Infinity"),
    ("superstall infinity", "Super Stall to Infinity"), ("superstall to inf", "Super Stall to Infinity"),
    ("super stall to infinite tumbling", "Super Stall to Infinity"),
    ("flat stall to inf", "Flat Stall to Infinity"), ("flat stall to infinite", "Flat Stall to Infinity"),
    ("flatstall to infinity", "Flat Stall to Infinity"), ("flatstall infinity", "Flat Stall to Infinity"),
    ("flat stall to infinite tumbling", "Flat Stall to Infinity"),
    ("mac twist fly", "MacFly"), ("misty to tailslide to infinity", "MistyFly"), ("mactwist to tailslide to infinity", "MacFly"),
    ("helico fly", "HeliFly"), ("helicofly", "HeliFly"),
    ("misty tumbling", "Misty to Tumbling"), ("misty tumb", "Misty to Tumbling"), ("misty to tumb", "Misty to Tumbling"),
]
_seen = set()
ALIASES = [a for a in ALIASES + [(n.lower().replace("-", " "), n) for n, *_ in PRO]
           if not (a[0] in _seen or _seen.add(a[0]))]


PEN = ["Dangerous flying - run 0", "Reserve should have been thrown - run 0", "Reserve thrown - technical only",
       "Ground spiral - DQ", "Disqualified - other reason"]
PEN_LIST = '"' + ",".join(PEN) + '"'

wb = Workbook()

# ======================================================================= Settings
S = wb.active
S.title = "Settings"
SS = q("Settings")
title_block(S, "Settings (blue cells can be changed; every sheet uses these values)",
            ["Check these before every event. Rule numbers refer to the event rules (chapter 2 = main rules, 5 = Sport, 6 = Novice, 7 = common rules)."])
S["A3"] = "Event name"
S["A3"].font = f_bold
S["B3"].font, S["B3"].fill, S["B3"].border = f_input, fill_input, border
S.merge_cells("B3:D3")
S["E3"] = "Shown in the sheet titles, e.g. 'Open 2027'."
S["E3"].font = f_note
rows = [
    ("Technical weight", 0.4, "0%", "Rule 2.2: technical 40%"),
    ("Choreography weight", 0.4, "0%", "Rule 2.2: choreography 40%"),
    ("Landing weight", 0.2, "0%", "Rule 2.2: landing 20%"),
    ("Landing scored this event?", "No", "@", "Yes = landing totals count (L x 20%). No = landing not scored, L = 0 for every group (e.g. land landing without raft)."),
    ("Choreography deduction per repetition / off-list manoeuvre", 0.13, "0%", "Rule 2.4 / chapter 7: 13% of C each time (final value announced at the general briefing)"),
    ("PRO bonus scaled by technical score?", "Yes", "@", "Yes = bonus % x technical score / 10 (FAI 6.6.1, AWT / Cat 1): a poorly flown trick earns less bonus. No = full bonus % whatever the score (FAI allows this for other events). A failed trick (0) never earns a bonus."),
]
for i, (k, v, fmt, note) in enumerate(rows):
    r = 4 + i
    S.cell(row=r, column=1, value=k).font = f_bold
    c = S.cell(row=r, column=2, value=v)
    c.font, c.fill, c.border, c.number_format, c.alignment = f_input, fill_input, border, fmt, center
    S.cell(row=r, column=3, value=note).font = f_note
add_list(S, "B7", '"Yes,No"')
add_list(S, "B9", '"Yes,No"')
W_T, W_C, W_L, LAND_ON, REP, B_SCALED = (f"{SS}!$B$4", f"{SS}!$B$5", f"{SS}!$B$6", f"{SS}!$B$7", f"{SS}!$B$8", f"{SS}!$B$9")
S["A11"] = "Prize money (CNY)"
S["A11"].font = f_bold
for j, h in enumerate(["Place", "Pro", "Sport", "Novice"]):
    head(S, 12, 1 + j, h)
prizes = {1: (5000, 4000, 1000), 2: (3000, 2800, 600), 3: (2000, 1600, 400),
          4: (None, 1300, None), 5: (None, 1200, None), 6: (None, 1100, None)}
for i in range(1, 7):
    r = 12 + i
    c = S.cell(row=r, column=1, value=i)
    c.border, c.alignment = border, center
    for j, v in enumerate(prizes[i]):
        c = S.cell(row=r, column=2 + j, value=v)
        c.font, c.fill, c.border, c.number_format, c.alignment = f_input, fill_input, border, "#,##0", center
S.cell(row=19, column=1, value="Total").font = f_bold
for j in range(3):
    col = L(2 + j)
    c = S.cell(row=19, column=2 + j, value=f"=SUM({col}13:{col}18)")
    c.font, c.border, c.number_format, c.alignment = f_bold, border, "#,##0", center
S.cell(row=20, column=1, value="Rule 8.3. Tied places share the prizes of the places they occupy equally (rule 2.2).").font = f_note
S.column_dimensions["A"].width = 52
for col in "BCD":
    S.column_dimensions[col].width = 12
S.column_dimensions["C"].width = 12
PRIZE_RANK = f"{SS}!$A$13:$A$18"
PRIZE_COL = {"PRO": f"{SS}!$B$13:$B$18", "SPORT": f"{SS}!$C$13:$C$18", "NOVICE": f"{SS}!$D$13:$D$18"}

# ======================================================================= Manoeuvres
MS = wb.create_sheet("Manoeuvres")
SM = q("Manoeuvres")
mh = (["Manoeuvre", "FAI no.", "PRO coef", "PRO repeatable", "PRO stall-to-infinity", "PRO tumbling-type"]
      + [f"{b}\n{lab}" for b, lab in zip(BNAME, BLABEL)]
      + ["SPORT coef", "SPORT type", "SPORT tumbling-type", "SPORT repeatable", "NOVICE type", "NOVICE left/right", "NOVICE minimum", "Notes",
         "PRO: variants that give a bonus (write them in the name, any combination)"])
for j, h in enumerate(mh):
    w = 24 if j == 0 else 40 if h in ("NOVICE minimum", "Notes") else 60 if h.startswith("PRO: variants") else 10
    head(MS, 1, 1 + j, h, width=w)
MS.row_dimensions[1].height = 44
for i, (name, no, coef, b) in enumerate(PRO):
    r = 2 + i
    vals = [name, no, coef, "Yes" if name in REPEATABLE else None, "Yes" if name in STALLINF else None,
            "Yes" if name in TUMBLE else None]
    vals += [b[k] / 100 if k in b else None for k in BK]
    vals += [SPORT.get(name), ("Optional" if name in SPORT_OPT else "List") if name in SPORT else None,
             "Yes" if name in SPORT_TUMBLE else None, "Yes" if name in SPORT_REPEAT else None]
    nv = NOVICE.get(name)
    WORD = dict(T="twisted", TE="twisted exit", FT="full twisted", DT="devil twist", DTS="devil twist stall", HC="hardcore",
                CS="cab slide", TTS="to twisted sat", R="reverse", F="flip", DF="double flip")
    bw = ", ".join(f"{WORD[k]} {b[k]:g}%" for k in BK if k in b) or "none"
    vals += [nv[0] if nv else None, nv[1] if nv else None, nv[2] if nv else None, PRO_NOTES.get(name), bw]
    for j, v in enumerate(vals):
        c = MS.cell(row=r, column=1 + j, value=v)
        c.border = border
        c.font = f_norm if j in (0, 1) else f_input
        c.alignment = left if j in (0, len(vals) - 3, len(vals) - 2, len(vals) - 1) else center
        if 6 <= j <= 16:
            c.number_format = "0.0%"
        if j in (2, 17):
            c.number_format = "0.00"
nman = len(PRO)
MS.cell(row=MAN_ROWS + 3, column=1, value="Source: FAI Sporting Code S7B 2025, section 5.1 (solo manoeuvres); SPORT and NOVICE columns from the event rules chapters 5 and 6.").font = f_note
MS.cell(row=MAN_ROWS + 4, column=1, value="SPORT type: List = allowed; Optional = Cowboy / Corkscrew / Joker (first one in a run counts, later ones are off-list); empty = off-list (not scored, C -13%). NOVICE type: empty = off-list.").font = f_note
MS.cell(row=MAN_ROWS + 5, column=1, value="The manoeuvre names in column A are what the round sheets display. Do not rename them without also changing the Aliases sheet.").font = f_note
MS.cell(row=MAN_ROWS + 6, column=1, value=f"New manoeuvre: type its name in the first empty row under the list (rows 2-{MAN_ROWS + 1} are read), fill coef / bonus % / group columns, then add its spellings on Aliases.").font = f_note
MS.freeze_panes = "B2"


def mcol(j):
    return f"{SM}!${L(j)}$2:${L(j)}${MAN_ROWS + 1}"


MAN_NAME, MAN_PCOEF, MAN_PREP, MAN_SI, MAN_TU = mcol(1), mcol(3), mcol(4), mcol(5), mcol(6)
MAN_BON = f"{SM}!$G$2:$Q${MAN_ROWS + 1}"
MAN_B = {k: mcol(7 + i) for i, k in enumerate(BK)}
MAN_SCOEF, MAN_STYPE, MAN_STU, MAN_SREP = mcol(18), mcol(19), mcol(20), mcol(21)
MAN_NTYPE, MAN_NLR = mcol(22), mcol(23)

# ======================================================================= Combinations (reference list)
from itertools import combinations as _comb
EXCL = {  # FAI 5.1: bonuses that are mutually exclusive on a manoeuvre
    "Stall": [{"T", "DT"}],
    "Misty to SAT": [{"T", "FT", "TTS", "DT"}],
    "Tumbling": [{"T", "HC", "CS"}], "Infinity Tumbling": [{"T", "HC", "CS"}],
    "X-Chopper to Tumbling": [{"T", "FT", "DTS"}, {"FT", "DTS", "CS"}],
    "Super Stall to Infinity": [{"T", "FT", "DTS"}, {"FT", "DTS", "CS"}],
    "Flat Stall to Infinity": [{"T", "FT", "DTS"}, {"FT", "DTS", "CS"}],
    "MacFly": [{"T", "FT", "CS", "HC"}], "MistyFly": [{"T", "FT", "CS", "HC"}],
    "HeliFly": [{"T", "FT", "CS", "HC"}], "SatFly": [{"T", "FT", "CS", "HC"}],
}
PRE = [("HC", "hardcore"), ("CS", "cab slide"), ("DT", "devil twist"), ("T", "twisted"), ("FT", "full twisted")]
POST = [("DTS", "devil twist stall"), ("TE", "twisted exit"), ("R", "reverse"), ("F", "flip"), ("DF", "double flip")]


def combos(name, b):
    keys = [k for k in BK if k in b]
    out = []
    for n in range(len(keys) + 1):
        for sub in _comb(keys, n):
            sset = set(sub)
            if {"F", "DF"} <= sset or {"T", "DT"} <= sset or {"DT", "DTS"} <= sset:
                continue  # flip/double flip, twisted/devil twist entries, devil twist/devil twist stall
            if any(len(sset & g) > 1 for g in EXCL.get(name, [])):
                continue
            if "TE" in sset and not (sset & {"T", "DT", "DTS", "HC", "CS", "FT", "TTS"}):
                continue  # a twisted exit needs a twisted manoeuvre
            out.append(sset)
    return out


CB = wb.create_sheet("Combinations")
title_block(CB, "All manoeuvre + variant combinations (PRO) - reference only, nothing to fill in", [
    "Write the manoeuvre like column D (word order free, L / R can be added anywhere). Combinations are recognised automatically - they do not need to be on the Aliases sheet.",
    "Bonus used in the score = bonus % x technical score / 10 (FAI 6.6.1), e.g. 9% at a technical score of 6.0 gives 5.4% (if Settings 'bonus scaled' = No: the full bonus %). Mutually exclusive bonuses (FAI 5.1) are left out of this list."])
ch = [("Manoeuvre", 24), ("FAI no.", 8), ("Coef", 7), ("How to write it", 46), ("Variants", 26), ("Bonus %", 9),
      ("Bonus at tech 8", 10), ("Counts toward caps", 26)]
for j, (h, w) in enumerate(ch):
    head(CB, 5, 1 + j, h, width=w)
r = 6
for name, no, coef, b in PRO:
    for sset in combos(name, b):
        base = name.lower().replace("-", " ")
        if "TTS" in sset:
            base = base.replace("to sat", "to twisted sat")
        words = [w for k, w in PRE if k in sset] + [base] + [w for k, w in POST if k in sset]
        tot = sum(b[k] for k in sset) / 100
        caps = []
        if sset & {"T", "TE", "FT", "DT", "DTS", "HC", "CS", "TTS"}:
            caps.append("twisted (5)")
        if "R" in sset:
            caps.append("reverse (3)")
        if sset & {"F", "DF"}:
            caps.append("flip (2)")
        if coef >= 1.95:
            caps.append("coef>=1.95 (2)")
        if name in TUMBLE:
            caps.append("tumbling-type (2)")
        if name in STALLINF:
            caps.append("stall-to-infinity (1)")
        lab = " + ".join(lb for k, lb in zip(BK, BLABEL) if k in sset) or "-"
        vals = [name, no, coef, " ".join(words), lab, tot, tot * 0.8, ", ".join(caps)]
        for j, v in enumerate(vals):
            c = CB.cell(row=r, column=1 + j, value=v)
            c.border, c.font = border, (f_input if j == 3 else f_norm)
            c.alignment = left if j in (0, 3, 4, 7) else center
        CB.cell(row=r, column=3).number_format = "0.00"
        CB.cell(row=r, column=6).number_format = "0.0%"
        CB.cell(row=r, column=7).number_format = "0.00%"
        r += 1
CB.freeze_panes = "A6"
CB.auto_filter.ref = f"A5:H{r - 1}"
N_COMBOS = r - 6

# ======================================================================= Aliases
AS = wb.create_sheet("Aliases")
SA = q("Aliases")
head(AS, 1, 1, "What judges write (lower/upper case does not matter)", width=40)
head(AS, 1, 2, "Means manoeuvre", width=26)
head(AS, 1, 3, "Search key (auto)", width=26, fill=fill_head2)
AS.cell(row=1, column=6, value="How names are read").font = f_bold
notes = [
    "1. Variant words are taken out first (see the Guide): twisted, twisted exit, full twisted, devil twist, devil twist stall,",
    "   hardcore, cab slide, to twisted SAT, reverse, flip, double flip, left / right (and their short forms).",
    "2. The words that are left must be exactly one entry of column A (e.g. 'misty to heli'). Word order of the variants does not matter.",
    "3. Add your own short forms in the empty rows at the bottom (e.g. 'inf tumb' -> Infinity Tumbling).",
    "   Do not use variant words inside an alias, and pick the manoeuvre from the drop-down in column B.",
    "   Combinations do NOT need their own line: 'twisted joker reverse' = Joker + twisted + reverse automatically.",
    "4. Hyphens, commas, brackets and + / . are treated as spaces, so 'X-Chopper' = 'x chopper'.",
]
for i, t in enumerate(notes):
    AS.cell(row=2 + i, column=6, value=t).font = f_note
AS.column_dimensions["E"].width = 3
for i in range(N_ALIAS):
    r = 2 + i
    if i < len(ALIASES):
        AS.cell(row=r, column=1, value=ALIASES[i][0])
        AS.cell(row=r, column=2, value=ALIASES[i][1])
    AS.cell(row=r, column=3, value=f'=IF(A{r}="","",TRIM(LOWER({subst(f"A{r}", [(a, b) for a, b in NORMALISE if a != "CHAR10"])})))')
style(AS, 2, N_ALIAS + 1, 1, 2, "input")
style(AS, 2, N_ALIAS + 1, 3, 3, "calc")
for r in range(2, N_ALIAS + 2):
    AS.cell(row=r, column=1).alignment = left
    AS.cell(row=r, column=2).alignment = left
add_list(AS, f"B2:B{N_ALIAS + 1}", f"{SM}!$A$2:$A${MAN_ROWS + 1}")   # new manoeuvres added on Manoeuvres appear too
AS.freeze_panes = "A2"
AL_KEY = f"{SA}!$C$2:$C${N_ALIAS + 1}"
AL_MAN = f"{SA}!$B$2:$B${N_ALIAS + 1}"


# ======================================================================= block helpers
def toks_array(toks):
    return "{" + ",".join(f'" {t} "' for t in toks) + "}"


def has(tok, cell):
    return f'ISNUMBER(FIND(" {tok} ",{cell}))'


GROUPS = {
    "PRO": dict(color="1565C0", label="Pro"),
    "SPORT": dict(color="2E7D32", label="Sport"),
    "NOVICE": dict(color="D35400", label="Novice"),
}


def visible_rows(g):
    v = ["name"] + [f"j{k}" for k in range(1, NJ + 1)] + ["avg", "det"]
    if g == "PRO":
        v += ["coef", "bonus", "status"]
    elif g == "SPORT":
        v += ["coef", "status"]
    else:
        v += ["counts", "status"]
    return v


def helper_rows(g):
    h = ["s0", "t1", "t2", "t3", "base", "code", "m", "var", "dir"]
    if g == "PRO":
        h += ["rpt", "si", "tu", "hi", "twc", "rv", "fl", "over", "scored", "T", "TC", "bt", "na", "B", "key", "rep", "warn", "st"]
    elif g == "SPORT":
        h += ["typ", "opt", "off", "tu", "over", "variant", "scored", "T", "TC", "rpt", "key", "rep", "warn", "st"]
    else:
        h += ["typ", "lr", "variant", "key", "first", "best", "st"]
    return h


VIS_LABEL = {"name": None, "avg": "Technical avg", "det": "Read as", "coef": "Coefficient",
             "bonus": "Bonus %", "counts": "Counts as", "status": "Status"}
for k in range(1, NJ + 1):
    VIS_LABEL[f"j{k}"] = f"Judge {k}"

C_TOT = "O"                                       # choreography total per judge (typed)
LAND = "P"                                        # landing total per judge (typed; used only if Settings says Yes)
RES0 = CI("R")                                    # run results (Q = spacer)
NR = 5                                            # rounds

RESULT_COLS = {
    "PRO": ["T", "TC", "B", "C avg", "Repeats", "C after deductions", "L", "Warnings", "Run penalty", "RUN SCORE", "Notes"],
    "SPORT": ["T", "TC", "C avg", "Repeats", "Off-list", "C after deductions", "L", "Warnings", "Run penalty", "RUN SCORE", "Notes"],
    "NOVICE": ["Best", "2nd best", "Distinct scored", "Warnings", "Run penalty", "RUN SCORE", "Notes"],
}


def res_start(g):
    return RES0 if g != "NOVICE" else CI("P")


def res_col(g, name):
    return L(res_start(g) + RESULT_COLS[g].index(name))


def block_height(g):
    return len(visible_rows(g)) + len(helper_rows(g))


def block_first(g, i):
    return FIRST + i * block_height(g)


def build_round(g, rnd, prev_sheet=None):
    ws = wb.create_sheet(f"{g} R{rnd}")
    res_sheet = f"{g} Results"
    pilots = f"{q(res_sheet)}!$B${RK_FIRST}:$B${RK_LAST}"
    gl = GROUPS[g]["label"]
    lines = {
        "PRO": ["Run score = (T x TC x 0.4 + C x 0.4) x (1 + B); + L x 0.2 only if Settings says landing is scored. T = average of all scored manoeuvres (0 = failed); TC = average of the 3 highest coefficients (max 2 >= 1.95); B = sum of bonus% x score / 10 (or full bonus % if Settings says not scaled).",
                "Caps per run (extras not scored, by flying order): coef >= 1.95: 2, twisted-type: 5, reverse: 3, flip: 2, stall-to-infinity: 1, tumbling-type: 2. Repetition: rounds paired 1-2, 3-4, 5 alone; C -13% per repeat (same manoeuvre + same side; reverse = different manoeuvre)."],
        "SPORT": ["Run score = T x TC x 0.4 + C x 0.4 (no bonus) + L x 0.2 only if Settings says landing is scored. T = average of all scored manoeuvres; TC = average of the 3 highest SPORT coefficients.",
                  "Variants (twisted, reverse, flip ...) are forbidden: that manoeuvre scores 0 (+ warning). Off-list manoeuvres and a 2nd optional (Cowboy/Corkscrew/Joker) are not scored, C -13% each. Max 2 tumbling-type. Repetition as Pro."],
        "NOVICE": ["Run score = average of the 2 best DIFFERENT manoeuvres (left/right of the same manoeuvre: the better side). No coefficient, bonus, choreography or landing.",
                   "Same manoeuvre on the same side counts only the first time in a run. Variants score 0 (+ warning). Off-list manoeuvres are not scored (+ warning)."],
    }[g]
    title_block(ws, f'=IF({SS}!$B$3="","",{SS}!$B$3&" - ")&"{gl} - Round {rnd}"', [
        "Fill in the yellow cells only: pilot name (first cell of each block), manoeuvre names in flying order with the variants written in the name (e.g. 'twisted infinity tumbling twisted exit', 'rev tw joker L'), each judge's score under each manoeuvre"
        + (", each judge's choreography TOTAL and landing TOTAL, and the run penalty if any." if g != "NOVICE" else ", and the run penalty if any."),
        lines[0], lines[1] + "  Check the grey 'Read as' row: it shows how each name was understood. Unknown words -> add them on the Aliases sheet."])
    ws.row_dimensions[HEAD].height = 44
    head(ws, HEAD, 1, "#", width=4)
    head(ws, HEAD, 2, "Pilot", width=16)
    for j, c in enumerate(MC):
        head(ws, HEAD, 3 + j, f"Manoeuvre {j + 1}", width=15)
    if g != "NOVICE":
        head(ws, HEAD, CI(C_TOT), "Choreo\nTOTAL\n(0-10)", width=9,
             comment="Each judge's choreography total, as on the paper sheet.")
        head(ws, HEAD, CI(LAND), "Landing\nTOTAL\n(0-10)", width=9,
             comment="Each judge's landing total. Only counted if Settings 'Landing scored this event?' = Yes (otherwise it is ignored).")
        ws.column_dimensions[L(CI(LAND) + 1)].width = 2
    else:
        ws.column_dimensions["O"].width = 2
    for k, h in enumerate(RESULT_COLS[g]):
        w = 36 if h == "Notes" else 20 if h == "Run penalty" else 9
        head(ws, HEAD, res_start(g) + k, h, width=w, fill=(fill_head if h in ("Run penalty", "Warnings") else fill_head2),
             comment=("Warning deductions given in this run (positive, e.g. 0.5). They are taken off the pilot's TOTAL on the Results sheet." if h == "Warnings" else None))

    vis, hel = visible_rows(g), helper_rows(g)
    H = block_height(g)
    for i in range(N_PILOTS):
        r0 = block_first(g, i)
        R = {n: r0 + k for k, n in enumerate(vis + hel)}
        pilot = f"$B${R['name']}"
        ws.cell(row=R["name"], column=1, value=i + 1)
        for n in vis[1:]:
            ws.cell(row=R[n], column=2, value=VIS_LABEL[n])
        for n in hel:
            ws.cell(row=R[n], column=2, value=n)
        for j, c in enumerate(MC):
            def X(n):
                return f"{c}{R[n]}"

            def ROWR(n):  # whole manoeuvre row, absolute columns
                return f"${M1}${R[n]}:${MN}${R[n]}"

            def CUM(n):   # from first manoeuvre up to this one (inclusive)
                return f"${M1}${R[n]}:{c}{R[n]}"

            def PREV(n):  # before this one
                return f"${M1}${R[n]}:{MC[j - 1]}{R[n]}" if j > 0 else None

            nm = X("name")
            jr = f"{c}{R['j1']}:{c}{R['j' + str(NJ)]}"
            f = {}
            norm = "SUBSTITUTE(" + subst(nm, [(a, b) for a, b in NORMALISE if a != "CHAR10"]) + ',CHAR(10)," ")'
            f["s0"] = f'=IF({nm}="",""," "&TRIM(LOWER({norm}))&" ")'
            f["t1"] = f'=IF({X("s0")}="","",{subst(X("s0"), TOKEN_STEPS[0])})'
            f["t2"] = f'=IF({X("t1")}="","",{subst(X("t1"), TOKEN_STEPS[1])})'
            f["t3"] = f'=IF({X("t2")}="","",{subst(X("t2"), TOKEN_STEPS[2])})'
            f["base"] = (f'=IF({X("t3")}="","",IF(AND(TRIM({subst(X("t3"), [(t, "") for t in STRIP])})="",{has("#dts", X("t3"))}),"stall",'
                         f'TRIM({subst(X("t3"), [(t, "") for t in STRIP])})))')
            f["code"] = f'=IF({X("base")}="","",IFERROR(INDEX({AL_MAN},MATCH({X("base")},{AL_KEY},0)),""))'
            f["m"] = f'=IF({X("code")}="","",IFERROR(MATCH({X("code")},{MAN_NAME},0),""))'
            _dts_lab = (f'IF(AND({X("m")}<>"",N(INDEX({MAN_B["DTS"]},{X("m")}))=0,N(INDEX({MAN_B["DT"]},{X("m")}))>0),"DT ","DTS ")')
            f["var"] = (f'=IF({X("t3")}="","",TRIM(' + "&".join(
                (f'IF({has(t, X("t3"))},{_dts_lab},"")' if t == "#dts" else f'IF({has(t, X("t3"))},"{lab} ","")')
                for t, lab in zip(TOK, BLABEL)) + "))")
            f["dir"] = f'=IF({X("t3")}="","",IF({has("#lt", X("t3"))},"L",IF({has("#rt", X("t3"))},"R","")))'
            f["avg"] = f'=IF({nm}="","",IF(COUNT({jr})=0,"",{sc_avg(jr)}))'
            f["det"] = (f'=IF({nm}="","",IF({X("m")}="","? not recognised",{X("code")}'
                        f'&IF({X("var")}<>""," + "&{X("var")},"")&IF({X("dir")}<>""," ("&{X("dir")}&")","")))')
            ok_m = f'{X("m")}<>""'
            idx = lambda rng: f'INDEX({rng},{X("m")})'
            later = f'COUNTA({MC[j + 1]}{R["name"]}:${MN}${R["name"]})' if j < NM - 1 else "0"
            before = f'COUNTA(${M1}${R["name"]}:{MC[j - 1]}{R["name"]})' if j > 0 else "0"

            if g == "PRO":
                f["coef"] = f'=IF({ok_m},{idx(MAN_PCOEF)},"")'
                f["rpt"] = f'=IF({ok_m},IF({idx(MAN_PREP)}="Yes",1,0),0)'
                f["si"] = f'=IF({ok_m},IF({idx(MAN_SI)}="Yes",1,0),0)'
                f["tu"] = f'=IF({ok_m},IF({idx(MAN_TU)}="Yes",1,0),0)'
                f["hi"] = f'=IF({ok_m},IF({X("coef")}>=1.95,1,0),0)'
                f["twc"] = f'=IF({ok_m},IF(OR(' + ",".join(has(t, X("t3")) for t in TWISTED_TOK) + '),1,0),0)'
                f["rv"] = f'=IF({ok_m},IF({has("#rv", X("t3"))},1,0),0)'
                f["fl"] = f'=IF({ok_m},IF(OR({has("#fl", X("t3"))},{has("#df", X("t3"))}),1,0),0)'
                caps = [("hi", 2, "coef>=1.95 (max 2)"), ("si", 1, "stall-to-infinity (max 1)"), ("tu", 2, "tumbling-type (max 2)"),
                        ("twc", 5, "twisted (max 5)"), ("rv", 3, "reverse (max 3)"), ("fl", 2, "flip (max 2)")]
                f["over"] = (f'=IF({ok_m},TRIM(' + "&".join(
                    f'IF(AND({X(k)}=1,COUNTIF({CUM(k)},1)>{n}),"{lab}; ","")' for k, n, lab in caps) + '),"")')
                f["scored"] = f'=IF(AND({pilot}<>"",{ok_m},{X("over")}=""),1,0)'
                f["T"] = f'=IF({X("scored")}=1,N({X("avg")}),0)'
                f["TC"] = f'=IF(AND({X("scored")}=1,N({X("avg")})>0),{X("coef")},0)'
                dts, dtc = has("#dts", X("t3")), f'N(INDEX({MAN_B["DT"]},{X("m")}))'
                f["bt"] = (f'=IF({X("TC")}=0,0,' + "+".join(f'IF({has(t, X("t3"))},N(INDEX({MAN_B[k]},{X("m")})),0)' for t, k in zip(TOK, BK))
                           + f'+IF(AND({dts},N(INDEX({MAN_B["DTS"]},{X("m")}))=0),{dtc},0))')
                na_parts = []
                for t, lab, k in zip(TOK, BLABEL, BK):
                    cond = f'AND({has(t, X("t3"))},N(INDEX({MAN_B[k]},{X("m")}))=0'
                    if k == "DTS":
                        cond += f",{dtc}=0"
                    na_parts.append(f'IF({cond}),"{lab} ","")')
                f["na"] = f'=IF({ok_m},TRIM(' + "&".join(na_parts) + '),"")'
                if j == 0:
                    f["bonus"] = f'=IF({nm}="","",{X("bt")})'
                else:
                    f["bonus"] = (f'=IF({nm}="","",IF(AND({X("rpt")}=1,COUNTIFS({PREV("code")},{X("code")},{PREV("bt")},">0")>0),0,{X("bt")}))')
                f["B"] = f'=N({X("bonus")})*IF({B_SCALED}="No",1,N({X("avg")})/10)'
                f["key"] = f'=IF({X("scored")}=0,"",{pilot}&"|"&{X("code")}&"|"&{X("dir")}&"|"&IF({X("rv")}=1,"R",""))'
            elif g == "SPORT":
                f["typ"] = f'=IF({ok_m},IF({idx(MAN_STYPE)}="","Off-list",{idx(MAN_STYPE)}),"")'
                f["coef"] = f'=IF(OR({X("typ")}="List",{X("typ")}="Optional"),{idx(MAN_SCOEF)},"")'
                f["opt"] = f'=IF({X("typ")}="Optional",COUNTIF({CUM("typ")},"Optional"),0)'
                f["off"] = f'=IF(OR({X("typ")}="Off-list",{X("opt")}>1),1,0)'
                f["tu"] = f'=IF(AND({X("off")}=0,{ok_m}),IF({idx(MAN_STU)}="Yes",1,0),0)'
                f["over"] = f'=IF(AND({X("tu")}=1,COUNTIF({CUM("tu")},1)>2),1,0)'
                f["variant"] = f'=IF(AND({ok_m},{X("var")}<>""),1,0)'
                f["scored"] = f'=IF(AND({pilot}<>"",{ok_m},{X("off")}=0,{X("over")}=0),1,0)'
                f["T"] = f'=IF({X("scored")}=1,IF({X("variant")}=1,0,N({X("avg")})),0)'
                f["TC"] = f'=IF(AND({X("scored")}=1,{X("variant")}=0,N({X("avg")})>0),{X("coef")},0)'
                f["rpt"] = f'=IF({ok_m},IF({idx(MAN_SREP)}="Yes",1,0),0)'
                f["key"] = f'=IF({X("scored")}=0,"",{pilot}&"|"&{X("code")}&"|"&{X("dir")})'
            else:
                f["typ"] = f'=IF({ok_m},IF({idx(MAN_NTYPE)}="","Off-list",{idx(MAN_NTYPE)}),"")'
                f["lr"] = f'=IF(AND({ok_m},{X("typ")}<>"Off-list"),IF({idx(MAN_NLR)}="Yes",1,0),0)'
                f["variant"] = f'=IF(AND({ok_m},{X("var")}<>""),1,0)'
                f["key"] = (f'=IF(OR({pilot}="",{X("typ")}="",{X("typ")}="Off-list"),"",'
                            f'{X("code")}&"|"&IF({X("lr")}=1,{X("dir")},""))')
                if j == 0:
                    f["first"] = f'=IF({X("key")}="",0,1)'
                else:
                    f["first"] = f'=IF({X("key")}="",0,IF(COUNTIF({PREV("key")},{X("key")})=0,1,0))'
                f["counts"] = f'=IF({nm}="","",IF({X("first")}=1,IF({X("variant")}=1,0,N({X("avg")})),""))'
                prev_same = (f'COUNTIFS({PREV("code")},{X("code")},{PREV("first")},1,{PREV("counts")},">="&{X("counts")})' if j > 0 else "0")
                later_better = (f'COUNTIFS({MC[j + 1]}{R["code"]}:${MN}${R["code"]},{X("code")},{MC[j + 1]}{R["first"]}:${MN}${R["first"]},1,'
                                f'{MC[j + 1]}{R["counts"]}:${MN}${R["counts"]},">"&{X("counts")})' if j < NM - 1 else "0")
                f["best"] = f'=IF({X("first")}=0,0,IF(N({X("counts")})<=0,0,IF({prev_same}+{later_better}=0,N({X("counts")}),0)))'

            if g in ("PRO", "SPORT"):
                rep_extra = ""
                if prev_sheet is not None:
                    rep_extra = f'+COUNTIF({q(prev_sheet)}!${M1}${FIRST}:${MN}${FIRST + N_PILOTS * H - 1},{X("key")})'
                prevcount = f'COUNTIF({PREV("key")},{X("key")})' if j > 0 else "0"
                f["rep"] = f'=IF(OR({X("key")}="",{X("rpt")}=1),0,IF({prevcount}{rep_extra}>0,1,0))'
                tu_or_fl = f'{X("tu")}=1' if g == "SPORT" else f'OR({X("tu")}=1,{X("fl")}=1)'
                w = f'IF(AND({ok_m},{tu_or_fl},{later}<2),"Not allowed in last two - warning. ","")'
                if g == "PRO":
                    w += f'&IF(AND({X("code")}="Flat Stall to Infinity",{before}>0),"Must be the first manoeuvre - warning. ","")'
                f["warn"] = f'=IF({nm}="","",TRIM({w}))'

            if g == "PRO":
                f["st"] = (f'=IF({nm}="","",IF({X("m")}="","NOT RECOGNISED - check spelling or add it on Aliases",'
                           f'IF({pilot}="","No pilot name",TRIM('
                           f'IF({X("over")}<>"","Over cap: "&{X("over")}&" not scored. ","")'
                           f'&IF(AND({X("over")}="",{X("avg")}=""),"No scores - counts 0. ","")'
                           f'&IF(AND({X("over")}="",{X("avg")}<>"",N({X("avg")})=0),"Failed (0) - coef not in TC. ","")'
                           f'&IF({X("na")}<>"","Bonus n/a: "&{X("na")}&". ","")'
                           f'&IF(AND({X("bt")}>0,{X("bonus")}=0),"Bonus already given this run. ","")'
                           f'&IF({X("rep")}=1,"Repeat - C -13%. ","")'
                           f'&{X("warn")}))))')
            elif g == "SPORT":
                f["st"] = (f'=IF({nm}="","",IF({X("m")}="","NOT RECOGNISED - check spelling or add it on Aliases",'
                           f'IF({pilot}="","No pilot name",TRIM('
                           f'IF({X("typ")}="Off-list","Off-list - not scored, C -13%. ","")'
                           f'&IF({X("opt")}>1,"2nd optional - off-list, not scored, C -13%. ","")'
                           f'&IF({X("over")}=1,"Over cap: tumbling-type (max 2) - not scored. ","")'
                           f'&IF(AND({X("scored")}=1,{X("variant")}=1),"Forbidden variant - scores 0 + warning. ","")'
                           f'&IF(AND({X("scored")}=1,{X("variant")}=0,{X("avg")}=""),"No scores - counts 0. ","")'
                           f'&IF(AND({X("scored")}=1,{X("variant")}=0,{X("avg")}<>"",N({X("avg")})=0),"Failed (0) - coef not in TC. ","")'
                           f'&IF({X("rep")}=1,"Repeat - C -13%. ","")'
                           f'&{X("warn")}))))')
            else:
                f["st"] = (f'=IF({nm}="","",IF({X("m")}="","NOT RECOGNISED - check spelling or add it on Aliases",'
                           f'IF({pilot}="","No pilot name",TRIM('
                           f'IF({X("typ")}="Off-list","Off-list - not scored + warning. ","")'
                           f'&IF(AND({X("key")}<>"",{X("first")}=0),"Already done on this side this run - not scored. ","")'
                           f'&IF(AND({X("first")}=1,{X("variant")}=1),"Forbidden variant - scores 0 + warning. ","")'
                           f'&IF(AND({X("lr")}=1,{X("dir")}=""),"Side (L/R) missing. ","")'
                           f'&IF(AND({X("first")}=1,{X("variant")}=0,{X("avg")}=""),"No scores - counts 0. ","")'
                           f'&IF(AND({X("first")}=1,{X("variant")}=0,{X("avg")}<>"",N({X("avg")})=0),"Failed (0) - counts 0. ","")'
                           f'&IF(AND({X("first")}=1,{X("best")}=0,N({X("counts")})>0),"Other side scored higher - not used. ","")))))')
            f["status"] = f'=IF({nm}="","",IF({X("st")}="","OK",{X("st")}))'
            for n, formula in f.items():
                ws.cell(row=R[n], column=3 + j, value=formula)

        # ---- choreography per judge (Pro / Sport)
        # ---- run results (on the name row)
        rn = R["name"]
        blank = f'{pilot}=""'
        rc = lambda n: f"{res_col(g, n)}{rn}"
        put = lambda n, v: ws.cell(row=rn, column=CI(res_col(g, n)), value=v)
        cu = f"{C_TOT}{R['j1']}:{C_TOT}{R['j' + str(NJ)]}"
        lu = f"{LAND}{R['j1']}:{LAND}{R['j' + str(NJ)]}"
        statusr = f"${M1}${R['status']}:${MN}${R['status']}"
        common_notes = (f'&IF(COUNTIFS({statusr},"<>OK",{statusr},"?*")>0,"Check manoeuvre status. ","")'
                        f'&IF(OR({rc("Run penalty")}="{PEN[3]}",{rc("Run penalty")}="{PEN[4]}"),"Pilot DISQUALIFIED. ","")')
        pen = rc("Run penalty")
        zero = f'OR({pen}="{PEN[0]}",{pen}="{PEN[1]}",{pen}="{PEN[3]}",{pen}="{PEN[4]}")'
        reserve = f'{pen}="{PEN[2]}"'
        if g in ("PRO", "SPORT"):
            sc = f"${M1}${R['scored']}:${MN}${R['scored']}"
            put("T", f'=IF({blank},"",IF(SUM({sc})=0,0,SUM(${M1}${R["T"]}:${MN}${R["T"]})/SUM({sc})))')
            put("TC", f'=IF({blank},"",(LARGE(${M1}${R["TC"]}:${MN}${R["TC"]},1)+LARGE(${M1}${R["TC"]}:${MN}${R["TC"]},2)+LARGE(${M1}${R["TC"]}:${MN}${R["TC"]},3))/3)')
            put("C avg", f'=IF({blank},"",IF(COUNT({cu})=0,0,{sc_avg(cu)}))')
            put("Repeats", f'=IF({blank},"",SUM(${M1}${R["rep"]}:${MN}${R["rep"]}))')
            offn = "0"
            if g == "SPORT":
                put("Off-list", f'=IF({blank},"",SUM(${M1}${R["off"]}:${MN}${R["off"]}))')
                offn = rc("Off-list")
            else:
                put("B", f'=IF({blank},"",SUM(${M1}${R["B"]}:${MN}${R["B"]}))')
            put("C after deductions", f'=IF({blank},"",{rc("C avg")}*MAX(0,1-{REP}*({rc("Repeats")}+{offn})))')
            put("L", f'=IF({blank},"",IF({LAND_ON}="Yes",IF(COUNT({lu})=0,0,{sc_avg(lu)}),0))')
            tech = f'{rc("T")}*{rc("TC")}*{W_T}'
            body = f'{tech}+{rc("C after deductions")}*{W_C}'
            if g == "PRO":
                body = f'({body})*(1+{rc("B")})'
            put("RUN SCORE", f'=IF({blank},"",IF({zero},0,IF({reserve},{tech},{body}+{rc("L")}*{W_L})))')
            put("Notes", f'=IF({blank},"",TRIM(IF(COUNT({cu})=0,"No choreography score. ","")'
                         f'&IF(SUM({sc})<3,"Fewer than 3 scored manoeuvres (TC counts 0 for the missing). ","")'
                         f'{common_notes}))')
        else:
            bestr = f"${M1}${R['best']}:${MN}${R['best']}"
            put("Best", f'=IF({blank},"",LARGE({bestr},1))')
            put("2nd best", f'=IF({blank},"",LARGE({bestr},2))')
            put("Distinct scored", f'=IF({blank},"",COUNTIF({bestr},">0"))')
            put("RUN SCORE", f'=IF({blank},"",IF({zero},0,({rc("Best")}+{rc("2nd best")})/2))')
            put("Notes", f'=IF({blank},"",TRIM(IF({rc("Distinct scored")}<2,"Fewer than 2 different scored manoeuvres (missing = 0). ","")'
                         f'{common_notes}))')

        # ---- styles for the block
        last_col = res_start(g) + len(RESULT_COLS[g]) - 1
        style(ws, rn, rn, 1, 1, "label", top=True)
        ws.cell(row=rn, column=1).font = Font(name=FONT, size=12, bold=True)
        ws.cell(row=rn, column=1).alignment = center
        style(ws, rn, rn, 2, 2 + NM, "name", top=True)
        for j in range(NM):
            ws.cell(row=rn, column=3 + j).font = Font(name=FONT, size=9, color="0000FF")
        ws.row_dimensions[rn].height = 34
        style(ws, R["j1"], R[f"j{NJ}"], 2, 2, "label")
        style(ws, R["j1"], R[f"j{NJ}"], 3, 2 + NM, "input", SC_FMT)
        add_score(ws, f"{M1}{R['j1']}:{MN}{R['j' + str(NJ)]}")
        calc_vis = [n for n in vis if n not in ("name", "status") and not n.startswith("j")]
        for n in calc_vis:
            style(ws, R[n], R[n], 2, 2 + NM, "calc", {"avg": "0.00", "coef": "0.00", "bonus": "0.0%", "counts": "0.00"}.get(n))
            ws.cell(row=R[n], column=2).font = f_small
        for j in range(NM):
            ws.cell(row=R["det"], column=3 + j).font = Font(name=FONT, size=8, color="1F3A5F")
        style(ws, R["status"], R["status"], 2, 2 + NM, "warn")
        ws.cell(row=R["status"], column=2).font = f_small
        ws.row_dimensions[R["det"]].height = 24
        ws.row_dimensions[R["status"]].height = 34
        if g != "NOVICE":
            style(ws, rn, rn, CI(C_TOT), CI(LAND), "label", top=True)
            style(ws, R["j1"], R[f"j{NJ}"], CI(C_TOT), CI(LAND), "input", SC_FMT)
            for k in range(1, NJ + 1):
                ws.cell(row=R[f"j{k}"], column=CI(C_TOT)).font = Font(name=FONT, size=10, bold=True, color="0000FF")
            add_score(ws, f"{C_TOT}{R['j1']}:{LAND}{R['j' + str(NJ)]}")
        style(ws, rn, rn, res_start(g), last_col, "calc", "0.000", top=True)
        if g == "PRO":
            ws.cell(row=rn, column=CI(res_col(g, "B"))).number_format = "0.00%"
        for n in ("C avg", "C after deductions", "L", "Best", "2nd best"):
            if n in RESULT_COLS[g]:
                ws.cell(row=rn, column=CI(res_col(g, n))).number_format = "0.00"
        for n in ("Repeats", "Off-list", "Distinct scored"):
            if n in RESULT_COLS[g]:
                ws.cell(row=rn, column=CI(res_col(g, n))).number_format = "0"
        style(ws, rn, rn, CI(res_col(g, "Run penalty")), CI(res_col(g, "Run penalty")), "input", top=True)
        ws.cell(row=rn, column=CI(res_col(g, "Run penalty"))).font = Font(name=FONT, size=8, color="0000FF")
        add_list(ws, f"{res_col(g, 'Run penalty')}{rn}", PEN_LIST)
        style(ws, rn, rn, CI(res_col(g, "RUN SCORE")), CI(res_col(g, "RUN SCORE")), "key", "0.000", top=True)
        style(ws, rn, rn, CI(res_col(g, "Notes")), CI(res_col(g, "Notes")), "warn", top=True)
        add_list(ws, f"B{rn}", pilots, "Type the pilot name, or pick a name already entered (same spelling every round)", strict=False)
        style(ws, rn, rn, CI(res_col(g, "Warnings")), CI(res_col(g, "Warnings")), "input", "0.0", top=True)
        _dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        ws.add_data_validation(_dv)
        _dv.add(f"{res_col(g, 'Warnings')}{rn}")
        # helper rows: hidden + grouped
        for n in hel:
            ws.row_dimensions[R[n]].outlineLevel = 1
            ws.row_dimensions[R[n]].hidden = True
            for cc in range(2, 3 + NM):
                ws.cell(row=R[n], column=cc).font = f_grey
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.freeze_panes = f"C{FIRST}"
    ws.sheet_properties.tabColor = GROUPS[g]["color"]
    ws.sheet_view.zoomScale = 90
    return ws


# ======================================================================= Results
def build_results(g, round_sheets):
    ws = wb.create_sheet(f"{g} Results")
    gl = GROUPS[g]["label"]
    title_block(ws, f'=IF({SS}!$B$3="","",{SS}!$B$3&" - ")&"{gl} - Pilot list and overall results"', [
        f"Nothing to type here. Pilots appear automatically once their name is typed on any round sheet (max {N_PILOTS} per group; same spelling in every round).",
        "DQ comes from a 'Ground spiral - DQ' or 'Disqualified - other reason' run penalty; Warnings = sum of the 'Warnings' cells of all rounds.",
        f"TOTAL = sum of all rounds flown (up to {NR}; rounds not flown count 0) - warnings. Tie -> best single run, then second-best run; still equal -> shared place, prizes of the shared places split equally. Right: results sorted by place."])
    names = (["No.", "Pilot", "DQ", "Warnings"] + [f"Round {k}" for k in range(1, NR + 1)]
             + ["TOTAL", "Best run", "2nd run", "Ranked", "Place", "Tied", "Prize (CNY)", "Sort key", "Check"])
    widths = {"No.": 5, "Pilot": 18, "DQ": 6, "Warnings": 9, "TOTAL": 10, "Ranked": 7, "Place": 7,
              "Tied": 6, "Prize (CNY)": 11, "Sort key": 8, "Check": 30}
    C = {n: L(1 + k) for k, n in enumerate(names)}
    for k, h in enumerate(names):
        head(ws, RK_FIRST - 1, 1 + k, h, width=widths.get(h, 9), fill=(fill_head if k < 4 else fill_head2))
    ws.row_dimensions[RK_FIRST - 1].height = 30
    rng = lambda n: f"${C[n]}${RK_FIRST}:${C[n]}${RK_LAST}"
    sc_col = res_col(g, "RUN SCORE")
    pen_col = res_col(g, "Run penalty")
    H = block_height(g)
    last = FIRST + N_PILOTS * H - 1
    R1, RN = C["Round 1"], C[f"Round {NR}"]
    # hidden helper: every pilot-name cell of every round, first appearances numbered 1, 2, 3 ...
    hc0 = CI(C["Check"]) + 2 + (2 + NR + 4) + 2
    hN, hNew, hIdx = L(hc0), L(hc0 + 1), L(hc0 + 2)
    for j, h in enumerate(["all names", "new", "no."]):
        head(ws, RK_FIRST - 1, hc0 + j, h, width=12, fill=fill_head2)
    hr = RK_FIRST
    for rs in round_sheets:
        for i in range(N_PILOTS):
            src = f"{q(rs.title)}!$B${block_first(g, i)}"
            ws[f"{hN}{hr}"] = f'=IF({src}="","",{src})'
            prev = f'COUNTIF(${hN}${RK_FIRST}:{hN}{hr - 1},{hN}{hr})' if hr > RK_FIRST else "0"
            ws[f"{hNew}{hr}"] = f'=IF({hN}{hr}="",0,IF({prev}=0,1,0))'
            ws[f"{hIdx}{hr}"] = f'=IF({hNew}{hr}=1,SUM(${hNew}${RK_FIRST}:{hNew}{hr}),"")'
            hr += 1
    H_LAST = hr - 1
    for cc in (hN, hNew, hIdx):
        ws.column_dimensions.group(cc, cc, hidden=True)
    for i in range(N_PILOTS):
        r = RK_FIRST + i
        ws.cell(row=r, column=1, value=i + 1)
        ws[f"B{r}"] = f'=IFERROR(INDEX(${hN}${RK_FIRST}:${hN}${H_LAST},MATCH({i + 1},${hIdx}${RK_FIRST}:${hIdx}${H_LAST},0)),"")'
        dq_auto, checks, warns = [], [], []
        for k, rs in enumerate(round_sheets):
            S_ = q(rs.title)
            ws[f"{C[f'Round {k + 1}']}{r}"] = (f'=IF($B{r}="","",SUMIFS({S_}!${sc_col}${FIRST}:${sc_col}${last},'
                                                f'{S_}!$B${FIRST}:$B${last},$B{r}))')
            dq_auto.append(f'COUNTIFS({S_}!${pen_col}${FIRST}:${pen_col}${last},"{PEN[3]}",{S_}!$B${FIRST}:$B${last},$B{r})')
            dq_auto.append(f'COUNTIFS({S_}!${pen_col}${FIRST}:${pen_col}${last},"{PEN[4]}",{S_}!$B${FIRST}:$B${last},$B{r})')
            wc = res_col(g, "Warnings")
            warns.append(f'SUMIFS({S_}!${wc}${FIRST}:${wc}${last},{S_}!$B${FIRST}:$B${last},$B{r})')
            checks.append(f'IF(COUNTIF({S_}!$B${FIRST}:$B${last},$B{r})>1,"Entered twice in R{k + 1}. ","")')
        ws[f"C{r}"] = f'=IF($B{r}="","",IF({"+".join(dq_auto)}>0,"DQ",""))'
        ws[f"D{r}"] = f'=IF($B{r}="","",{"+".join(warns)})'
        dq = f'$C{r}="DQ"'
        runs = f"{R1}{r}:{RN}{r}"
        ws[f"{C['TOTAL']}{r}"] = f'=IF($B{r}="","",ROUND(SUM({runs})-N(D{r}),3))'
        ws[f"{C['Best run']}{r}"] = f'=IF($B{r}="","",ROUND(MAX({runs}),3))'
        ws[f"{C['2nd run']}{r}"] = f'=IF($B{r}="","",ROUND(LARGE({runs},2),3))'
        ws[f"{C['Ranked']}{r}"] = f'=IF($B{r}="",0,IF({dq},0,1))'
        T, B1, B2, RK = C["TOTAL"], C["Best run"], C["2nd run"], C["Ranked"]
        ws[f"{C['Place']}{r}"] = (f'=IF({RK}{r}=0,IF($B{r}="","","DQ"),1+COUNTIFS({rng("Ranked")},1,{rng("TOTAL")},">"&{T}{r})'
                                  f'+COUNTIFS({rng("Ranked")},1,{rng("TOTAL")},{T}{r},{rng("Best run")},">"&{B1}{r})'
                                  f'+COUNTIFS({rng("Ranked")},1,{rng("TOTAL")},{T}{r},{rng("Best run")},{B1}{r},{rng("2nd run")},">"&{B2}{r}))')
        P, TI = C["Place"], C["Tied"]
        ws[f"{TI}{r}"] = f'=IF(ISNUMBER({P}{r}),COUNTIFS({rng("Place")},{P}{r}),"")'
        ws[f"{C['Prize (CNY)']}{r}"] = (f'=IF(ISNUMBER({P}{r}),SUMIFS({PRIZE_COL[g]},{PRIZE_RANK},">="&{P}{r},{PRIZE_RANK},"<="&({P}{r}+{TI}{r}-1))/{TI}{r},"")')
        ws[f"{C['Sort key']}{r}"] = f'=IF(ISNUMBER({P}{r}),{P}{r}*1000+A{r},"")'
        ws[f"{C['Check']}{r}"] = f'=IF($B{r}="","",TRIM({"&".join(checks)}))'
    ci = lambda n: CI(C[n])
    style(ws, RK_FIRST, RK_LAST, 1, 1, "calc")
    style(ws, RK_FIRST, RK_LAST, 2, 3, "calc")
    style(ws, RK_FIRST, RK_LAST, 2, 2, "key")
    style(ws, RK_FIRST, RK_LAST, 4, 4, "calc", "0.0")
    style(ws, RK_FIRST, RK_LAST, ci("Round 1"), ci("2nd run"), "calc", "0.000")
    style(ws, RK_FIRST, RK_LAST, ci("TOTAL"), ci("TOTAL"), "key", "0.000")
    style(ws, RK_FIRST, RK_LAST, ci("Ranked"), ci("Sort key"), "calc")
    style(ws, RK_FIRST, RK_LAST, ci("Place"), ci("Place"), "key")
    style(ws, RK_FIRST, RK_LAST, ci("Prize (CNY)"), ci("Prize (CNY)"), "calc", "#,##0")
    style(ws, RK_FIRST, RK_LAST, ci("Check"), ci("Check"), "warn")
    for r in range(RK_FIRST, RK_LAST + 1):
        ws.cell(row=r, column=2).alignment = left
    for n in ("Ranked", "Sort key"):
        ws.column_dimensions.group(C[n], C[n], hidden=True)

    # published results, sorted by place
    c0 = ci("Check") + 2
    pub = (["Place", "Pilot"] + [f"Round {k}" for k in range(1, NR + 1)] + ["Warnings", "TOTAL", "Prize (CNY)", "helper"])
    src = ["Place", "Pilot"] + [f"Round {k}" for k in range(1, NR + 1)] + ["Warnings", "TOTAL", "Prize (CNY)"]
    ws.cell(row=RK_FIRST - 2, column=c0, value=f'=IF({SS}!$B$3="","",{SS}!$B$3&" - ")&"{gl} - results by place"').font = f_bold
    for k, h in enumerate(pub):
        head(ws, RK_FIRST - 1, c0 + k, h, width=(18 if h == "Pilot" else 11 if h == "Prize (CNY)" else 8), fill=fill_head2)
    hc = L(c0 + len(pub) - 1)
    for i in range(N_PILOTS):
        r = RK_FIRST + i
        ws[f"{hc}{r}"] = f'=IFERROR(SMALL({rng("Sort key")},{i + 1}),"")'
        for k, n in enumerate(src):
            ws.cell(row=r, column=c0 + k, value=f'=IF(${hc}{r}="","",INDEX({rng(n)},MATCH(${hc}{r},{rng("Sort key")},0)))')
    style(ws, RK_FIRST, RK_LAST, c0, c0 + len(pub) - 1, "calc")
    style(ws, RK_FIRST, RK_LAST, c0 + 2, c0 + 1 + NR, "calc", "0.000")
    style(ws, RK_FIRST, RK_LAST, c0 + 2 + NR, c0 + 2 + NR, "calc", "0.0")
    style(ws, RK_FIRST, RK_LAST, c0 + 3 + NR, c0 + 3 + NR, "key", "0.000")
    style(ws, RK_FIRST, RK_LAST, c0 + 4 + NR, c0 + 4 + NR, "calc", "#,##0")
    for r in range(RK_FIRST, RK_LAST + 1):
        ws.cell(row=r, column=c0 + 1).alignment = left
    ws.column_dimensions[L(c0 - 1)].width = 3
    ws.column_dimensions.group(hc, hc, hidden=True)
    ws.freeze_panes = f"C{RK_FIRST}"
    ws.sheet_properties.tabColor = GROUPS[g]["color"]
    return ws


ROUNDS = {}
RESULTS = {}
for g in GROUPS:
    ROUNDS[g] = []
    for rnd in range(1, NR + 1):
        prev = ROUNDS[g][-1].title if (rnd % 2 == 0 and g != "NOVICE") else None
        ROUNDS[g].append(build_round(g, rnd, prev_sheet=prev))
    RESULTS[g] = build_results(g, ROUNDS[g])

# ======================================================================= Guide
G = wb.create_sheet("Guide", 0)
G.column_dimensions["A"].width = 3
G.column_dimensions["B"].width = 34
G.column_dimensions["C"].width = 30
G.column_dimensions["D"].width = 70
r = 2
G.cell(row=r, column=2, value="Paragliding Aerobatics - Scoring workbook (Pro / Sport / Novice)").font = f_title
r += 2


def gh(text):
    global r
    c = G.cell(row=r, column=2, value=text)
    c.font = Font(name=FONT, size=11, bold=True, color="1F3A5F")
    G.row_dimensions[r].height = 22
    r += 1


def gt(text, kind=None):
    global r
    c = G.cell(row=r, column=2, value=text)
    G.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    c.alignment = Alignment(wrap_text=True, vertical="center")
    c.font = f_norm
    if kind:
        c.font = {"input": f_input, "name": f_name, "calc": f_norm, "key": f_bold, "warn": f_warn}[kind]
        c.fill = {"input": fill_input, "name": fill_name, "calc": fill_calc, "key": fill_key, "warn": fill_calc}[kind]
    if len(text) > 130:
        G.row_dimensions[r].height = 28
    r += 1


gh("Before each event")
gt("Settings: event name, weights, landing scored (Yes/No), repetition deduction, bonus scaling and prize money.", "input")
gh("What you type - nothing else")
gt("Pilot name  ->  manoeuvre names (with twisted / reverse / flip / L / R ... in the name, any word order)  ->  each judge's score under each manoeuvre  ->  each judge's choreography total (and landing total). Everything else is calculated.", "input")
gt(f"Up to {NR} rounds: one sheet per round ('PRO R1' ... 'PRO R{NR}'). Rounds not flown simply stay empty.")
gh("Colours")
gt("Yellow, blue text = cells you fill in (pilot name, manoeuvre names, judges' scores, choreography, run penalty).", "input")
gt("Grey = calculated, do not edit.  Red text = status / things to check.", "calc")
gt("Green, bold = run score, total, place.", "key")
gh("Steps (same for the three groups)")
gt("1. After each round, open the round sheet (e.g. 'PRO R1'). Each numbered block = one pilot, like the paper sheet.")
gt("2. Type the pilot name in the first cell of the block (any order). From the 2nd round on you can also pick it from the drop-down - use the same spelling every round. The Results sheet lists every pilot automatically.")
gt("3. Type each manoeuvre in the yellow name row, in flying order, from Manoeuvre 1. Write the variants in the name, exactly as on the paper sheet, e.g. 'twisted infinity tumbling twisted exit'.")
gt("4. Under each manoeuvre type each judge's technical score (Judge 1-5; leave unused judge rows empty). The average is calculated.")
gt("   Shorthand: you can skip the decimal point. A number above 10 is read as tenths: 47 = 4.7, 15 = 1.5, 100 = 10.0. Numbers up to 10 are taken as they are (10 = full marks, 8 = 8.0, 7.5 = 7.5). The same works for choreography and landing totals.", "input")
gt("5. Pro / Sport: type each judge's choreography TOTAL and landing TOTAL (the totals you already work out on the paper sheet). Landing only counts if Settings says 'Yes'; if it says 'No', landing can be left empty.")
gt("6. If needed: type warning deductions for this run in 'Warnings' (e.g. 0.5) and pick a run penalty (dangerous flying, reserve, ground spiral = DQ, other DQ).")
gt("7. Check the grey 'Read as' row (how each name was understood) and the red 'Status' row. Totals, places and prizes appear on the Results sheet.")
gh("How to write a manoeuvre")
gt("Manoeuvre name + any variant words, in any order. Case, hyphens, commas and brackets do not matter. Examples:")
examples = [("twisted infinity tumbling twisted exit", "Infinity Tumbling + Twisted + Twisted Exit"),
            ("misty to heli flip R", "Misty to Helicopter + Flip, right side"),
            ("rev tw joker L", "Joker + Reverse + Twisted, left side"),
            ("devil twist stall", "Stall + Devil Twist"),
            ("super stall to infinity devil twist stall", "Super Stall to Infinity + Devil Twist Stall"),
            ("misty to twisted sat", "Misty to SAT + To Twisted SAT"),
            ("SAT left", "SAT, left side (Novice: sides are scored separately)")]
for a, b in examples:
    G.cell(row=r, column=2, value=a).font = f_input
    G.cell(row=r, column=2).fill = fill_input
    G.cell(row=r, column=3, value="->  " + b).font = f_norm
    r += 1
r += 1
head(G, r, 2, "Variant (bonus)")
head(G, r, 3, "Words that are recognised")
head(G, r, 4, "Note")
r += 1
var_words = [
    ("Twisted (entry)", "twisted, tw", "Any 'twisted' that is not part of the phrases below"),
    ("Twisted Exit", "twisted exit, twist exit, te", ""),
    ("Full Twisted", "full twisted, full twist, ft", ""),
    ("Devil Twist", "devil twist, devil, dt", ""),
    ("Devil Twist Stall", "devil twist stall, dts", "On Stall (which has no DTS bonus) it is scored as Devil Twist"),
    ("Hardcore Entry", "hardcore, hard core, hc", ""),
    ("Cab Slide", "cab slide, cabslide, cs", ""),
    ("To Twisted SAT", "to twisted sat, tts", "Misty to SAT only"),
    ("Reverse", "reverse, reversed, rev", "A reverse manoeuvre is a different manoeuvre for repetition"),
    ("Flip", "flip, flipped", "'misty flip' is the manoeuvre Misty Flip, not a flip bonus"),
    ("Double Flip", "double flip, double flipped, df", ""),
    ("Side", "left, l, right, r", "Used for repetition (same manoeuvre, same side) and Novice left/right"),
]
for a, b, c in var_words:
    G.cell(row=r, column=2, value=a).font = f_norm
    G.cell(row=r, column=3, value=b).font = f_input
    G.cell(row=r, column=4, value=c).font = f_note
    for cc in (2, 3, 4):
        G.cell(row=r, column=cc).border = border
    r += 1
r += 1
gt("Every possible manoeuvre + variant combination, with its bonus %, is listed on the 'Combinations' sheet (filter by manoeuvre).")
gt("Manoeuvre names and short forms are on the 'Aliases' sheet (e.g. heli = Helicopter, inf = Infinity Tumbling, mac = Mac Twist). Add your own short forms there. Coefficients and bonus % are on 'Manoeuvres'.")
gt("A judge gives 0 when the minimum is not reached: the manoeuvre counts 0 in T and its coefficient is not used for TC.")
gh("What the workbook does automatically")
gt("PRO: T = average of all scored manoeuvres; TC = average of the 3 highest coefficients (max 2 that are >= 1.95; missing = 0); B = sum of bonus% x technical score / 10 (Settings can switch this to the full bonus %); run = (T x TC x 0.4 + C x 0.4) x (1 + B).")
gt("PRO caps per run, by flying order (extra ones are not scored at all): coef >= 1.95: 2, twisted-type: 5, reverse: 3, flip: 2, stall-to-infinity: 1, tumbling-type: 2. Tail Slide, Wingovers and Stall can be repeated, but their variant bonus is given once per run.")
gt("SPORT: no bonus; run = T x TC x 0.4 + C x 0.4 with SPORT coefficients. Variants score 0 (+ warning). Off-list manoeuvres and a 2nd optional (Cowboy/Corkscrew/Joker) are not scored and cost 13% of C each. Max 2 tumbling-type.")
gt("NOVICE: run = average of the 2 best different manoeuvres (left/right: the better side). Same manoeuvre on the same side counts once per run. Variants score 0, off-list not scored.")
gt("Repetition (PRO, SPORT): rounds are paired 1-2 and 3-4; round 5 is on its own (with 3 rounds: 1-2 together, 3 alone). Same manoeuvre on the same side again (also within a run) costs 13% of C. Twisted/flip versions are the same manoeuvre; reverse is a different one. C after deductions = C x (1 - 13% x count), minimum 0.")
gt("Landing: counted (L x 20%, Pro and Sport) only if Settings 'Landing scored this event?' = Yes; otherwise L = 0. Ground spiral = disqualification (choose 'Ground spiral - DQ').")
gt("Reserve thrown: technical part only (T x TC x 0.4). Dangerous flying / reserve not thrown: run = 0.")
gt("Ranking: total = sum of runs - warning deductions; tie-break best run, then second-best run; still equal = shared place, prizes shared.")
gh("Judges decide by hand (the workbook only flags it)")
gt("All warnings (order rules, forbidden variants, off-list in Novice, discipline) - type the deduction in the 'Warnings' cell of that pilot's run.")
gt("Mutually exclusive bonuses on one manoeuvre (e.g. Twisted + Hardcore on Tumbling) - see the Notes column on 'Manoeuvres'; the workbook adds every bonus written.")
gt("Declaring flips before take-off; X-Chopper/Misty to Tumbling in the same run as a stall-to-infinity manoeuvre.")
gh("Capacity")
gt(f"{NR} rounds, {N_PILOTS} pilots per group, {NM} manoeuvres and {NJ} judges per pilot per round. Hidden helper rows under each block can be shown with the [+] at the left.")

# ======================================================================= Example data
if EXAMPLE:
    def put_names(g, names):
        pass  # the Results pilot list is now automatic

    def put_block(g, rnd, i, pilot, moves, choreo=None, penalty=None):
        ws = ROUNDS[g][rnd - 1]
        r0 = block_first(g, i)
        ws.cell(row=r0, column=2, value=pilot)
        for j, (name, scores) in enumerate(moves):
            ws.cell(row=r0, column=3 + j, value=name)
            for k, s in enumerate(scores):
                if s is not None:
                    ws.cell(row=r0 + 1 + k, column=3 + j, value=s)
        if choreo:
            for k, cval in enumerate(choreo):
                ws.cell(row=r0 + 1 + k, column=CI(C_TOT), value=cval)
        if penalty:
            ws.cell(row=r0, column=CI(res_col(g, "Run penalty")), value=penalty)

    S["B3"] = "Example event"
    put_names("PRO", ["Pilot A", "Pilot B", "Pilot C"])
    put_block("PRO", 1, 0, "Pilot A", [
        ("twisted infinity tumbling twisted exit", [8.0, 7.5, 8.5]),
        ("misty to heli flip R", [7.0, 7.0, 7.5]),
        ("rev tw joker L", [8.5, 8.0, 8.0]),
        ("Esfera", [6.5, 7.0, 6.0]),
        ("rhythmic sat", [7.0, 7.0, 7.0]),
        ("misty to tumbling", [8.0, 8.0, 8.0]),
        ("devil twist stall", [6.0, 6.0, 6.0]),
        ("twisted stall", [7.0, 7.0, 7.0]),
    ], choreo=[7.0, 7.5, 8.5])
    put_block("PRO", 1, 1, "Pilot B", [
        ("mac twist to heli rev", [7.0, 7.0, 7.0]),
        ("SAT to heli", [0, 0, 0]),
        ("wingovers tw", [8.0, 8.0, 8.0]),
        ("helicopter L", [7.0, 7.0, 7.0]),
        ("heli L", [6.0, 6.0, 6.0]),
        ("foo bar", [5.0, 5.0, 5.0]),
    ], choreo=[6.0, 6.0, 6.0])
    put_block("PRO", 1, 2, "Pilot C", [("joker", [8, 8, 8])], choreo=[7, 7, 7], penalty=PEN[2])
    put_block("PRO", 2, 0, "Pilot A", [
        ("rev tw joker L", [8.0, 8.0, 8.0]),
        ("corkscrew R", [7.0, 7.0, 7.0]),
        ("helico to sat", [7.5, 7.5, 7.5]),
    ], choreo=[7.0, 7.0, 7.0])
    put_block("PRO", 3, 0, "Pilot A", [("rev tw joker L", [8.0, 8.0, 8.0]), ("esfera", [7, 7, 7])], choreo=[7.0, 7.0, 7.0])
    put_block("PRO", 4, 0, "Pilot A", [("joker L twisted rev", [8.0, 8.0, 8.0]), ("misty to misty", [7, 7, 7])], choreo=[7.0, 7.0, 7.0])
    put_block("PRO", 5, 0, "Pilot A", [("rev tw joker L", [8.0, 8.0, 8.0])], choreo=[7.0, 7.0, 7.0])
    ROUNDS["PRO"][1].cell(row=block_first("PRO", 0), column=CI(res_col("PRO", "Warnings")), value=0.5)
    put_block("PRO", 2, 1, "Pilot B", [("sat", [9, 9, 9])], choreo=[5, 5, 5], penalty=PEN[3])

    put_names("SPORT", ["Pilot C", "Pilot D"])
    put_block("SPORT", 1, 0, "Pilot C", [
        ("joker L", [7.0]), ("misty to heli R", [8.0]), ("cowboy L", [6.0]), ("heli L", [7.5]),
        ("tail slide", [5.0]), ("heli L", [7.0]), ("twisted misty", [8.0]),
    ], choreo=[7.0])
    put_block("SPORT", 1, 1, "Pilot D", [
        ("tumbling L", [7.0]), ("anti rhythmic R", [6.0]), ("infinity L", [8.0]), ("misty R", [0.0]),
        ("sat", [7.0]),
    ], choreo=[6.0])

    put_names("NOVICE", ["Pilot E", "Pilot F"])
    put_block("NOVICE", 1, 0, "Pilot E", [("SAT L", [8.0]), ("wingovers", [7.5]), ("tail slide", [0.0])])
    put_block("NOVICE", 1, 1, "Pilot F", [("sat left", [9.0]), ("sat right", [9.0]), ("looping L", [7.0]),
                                          ("sat L", [9.5]), ("twisted sat R", [8.0]), ("misty", [6.0])])

order = (["Guide", "Settings"]
         + [s for g in GROUPS for s in [f"{g} Results"] + [f"{g} R{k}" for k in range(1, NR + 1)]]
         + ["Combinations", "Manoeuvres", "Aliases"])
wb._sheets = [wb[n] for n in order]
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
