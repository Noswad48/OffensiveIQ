"""
Offensive IQ analysis engine.

An offensive coordinator uploads Hudl film of the NEXT OPPONENT'S DEFENSE
playing other teams. Every number describes what those other offenses saw.
Nothing here is proof a play will work for the coach's own team.
"""
from __future__ import annotations

import io
import re
from collections import Counter, defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as gcl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# Existing Hudl aliases stay. New aliases are additive.
COLUMN_ALIASES = {
    "DN":          ["DN", "DOWN", "DWN"],
    "DIST":        ["DIST", "DISTANCE", "DIS", "TO GO", "TOGO"],
    "HASH":        ["HASH", "HASH MARK"],
    "YARD LN":     ["YARD LN", "YARD LINE", "YRDLN", "YARDLINE", "YD LN", "LOS", "FIELD POS"],
    "OFF FORM":    ["OFF FORM", "OFFENSIVE FORMATION", "OFF FORMATION", "FORMATION", "FORM"],
    "OFF PLAY":    ["OFF PLAY", "PLAY", "PLAY NAME", "PLAY CALL", "CONCEPT", "PASS CONCEPT"],
    "PLAY TYPE":   ["PLAY TYPE", "RUN/PASS", "R/P", "TYPE", "RUNPASS"],
    "PLAY DIR":    ["PLAY DIR", "DIRECTION", "DIR", "PLAY DIRECTION"],
    "GN/LS":       ["GN/LS", "GAIN/LOSS", "GAIN", "YARDS", "YDS", "GN LS", "GAINLOSS"],
    "DEF FRONT":   ["DEF FRONT", "FRONT", "DEFENSIVE FRONT", "D FRONT", "DEF FRT"],
    "COVERAGE":    ["COVERAGE", "COV", "COVER", "SECONDARY", "COVERAGE CALL"],
    "BLITZ":       ["BLITZ", "PRESSURE", "BLTZ", "STUNT", "EXTRA RUSHERS"],
    "RESULT":      ["RESULT", "RES", "OUTCOME"],
    "QTR":         ["QTR", "QUARTER", "QT", "Q"],
    "PERSONNEL":   ["PERSONNEL", "PERS", "PERSONEL", "GROUPING"],
    "MOTION":      ["MOTION", "MOT"],
    "GAP":         ["GAP", "RUN GAP"],
    "PASS ZONE":   ["PASS ZONE", "PASSZONE", "THROW ZONE"],
    "PROTECTION":  ["PROTECTION", "PROT", "PASS PRO"],
}

REQUIRED_COLS = ["PLAY TYPE", "YARD LN", "DN", "DIST"]

MIN_N = 8
TELL_PCT = 60

ZONE_LIST = ["BZ", "OF", "MF", "FZ", "RZ", "GL"]
ZONE_NAMES = {
    "BZ": "Backed up (own 1-20)",
    "OF": "Coming out (own 21-49)",
    "MF": "Midfield (50 to opp 40)",
    "FZ": "Fringe (opp 39-21)",
    "RZ": "Red zone (opp 20-11)",
    "GL": "Goal line (opp 10 and in)",
}

DD_BUCKETS = [
    ("1st & 10", lambda p: p["dn"] == 1 and p["dist"] >= 8),
    ("1st & short", lambda p: p["dn"] == 1 and p["dist"] < 8),
    ("2nd & short (1-3)", lambda p: p["dn"] == 2 and p["dist"] <= 3),
    ("2nd & medium (4-6)", lambda p: p["dn"] == 2 and 4 <= p["dist"] <= 6),
    ("2nd & long (7+)", lambda p: p["dn"] == 2 and p["dist"] >= 7),
    ("3rd & short (1-3)", lambda p: p["dn"] == 3 and p["dist"] <= 3),
    ("3rd & medium (4-6)", lambda p: p["dn"] == 3 and 4 <= p["dist"] <= 6),
    ("3rd & long (7+)", lambda p: p["dn"] == 3 and p["dist"] >= 7),
    ("4th down", lambda p: p["dn"] == 4),
]

CALL_SHEET_ROWS = [
    ("Openers", None),
    ("1st & 10", lambda p: p["dn"] == 1 and p["dist"] >= 8),
    ("2nd & short (1-3)", lambda p: p["dn"] == 2 and p["dist"] <= 3),
    ("2nd & medium (4-6)", lambda p: p["dn"] == 2 and 4 <= p["dist"] <= 6),
    ("2nd & long (7+)", lambda p: p["dn"] == 2 and p["dist"] >= 7),
    ("3rd & short (1-3)", lambda p: p["dn"] == 3 and p["dist"] <= 3),
    ("3rd & medium (4-6)", lambda p: p["dn"] == 3 and 4 <= p["dist"] <= 6),
    ("3rd & long (7+)", lambda p: p["dn"] == 3 and p["dist"] >= 7),
    ("Red zone", lambda p: p["zone"] == "RZ"),
    ("Goal line", lambda p: p["zone"] == "GL"),
    ("Backed up", lambda p: p["zone"] == "BZ"),
    ("Shot plays", lambda p: p["dist"] >= 7 and p["zone"] in ("OF", "MF", "FZ")),
    ("Versus pressure", lambda p: p.get("blitzed") is True),
]

HOW_TO_READ = (
    "How to read this: this film is the next opponent's defense playing other teams. "
    "Yards and success belong to those other offenses, not to us. "
    "Offense won the down means a run or pass gained enough to stay on schedule: "
    "4+ yards on 1st & 10, half the distance on 2nd, a first down on 3rd or 4th. "
    "A touchdown always counts. A big play is a 10+ yard run or a 15+ yard pass. "
    "Green means this defense gave up yards or the offense won the down often. "
    "Red is a warning: they held up, or they bring pressure. "
    "Every percentage shows its count. Fewer than 8 snaps is a small sample — do not call a tendency from it."
)

OFFENSE_WON_HELP = (
    "Offense won the down means a run or pass gained enough yardage to stay on schedule: "
    "4+ yards on 1st & 10, half the distance on 2nd, a first down on 3rd/4th. "
    "A touchdown always counts."
)

GENERAL_IDEAS = {
    "Cover 3": "General idea, not from this film: vs Cover 3, offenses often use flood, smash, or curl-flat to stretch the three deep defenders.",
    "Cover 2": "General idea, not from this film: vs Cover 2, offenses often attack the hole between the corner and the safety, or run at the alley.",
    "Cover 4": "General idea, not from this film: vs Cover 4, offenses often run the ball or throw the seams between the four deep defenders.",
    "Cover 1": "General idea, not from this film: vs man coverage, offenses often use motion, rubs, and isolation routes.",
    "Cover 0": "General idea, not from this film: vs Cover 0, offenses often throw hot or max-protect and take a shot.",
    "pressure": "General idea, not from this film: vs pressure, offenses often use screens, draws, quick game, or max protection.",
}

NO_PRESSURE_TAGS = {
    "0", "0.0", "NO", "N", "NONE", "NO BLITZ", "NO PRESSURE", "NOBLITZ",
    "FALSE", "OFF", "BASE", "NO STUNT",
}
RUN_TYPES = {"RUN", "R", "RUSH"}
PASS_TYPES = {"PASS", "P", "PLAY ACTION", "PLAYACTION", "PA", "SCREEN", "PLAY-ACTION"}
RPO_TYPES = {"RPO"}
SKIP_TYPES = {
    "PUNT", "KICKOFF", "KO", "FG", "FIELD GOAL", "PAT", "XP", "EXTRA POINT",
    "TIMEOUT", "PENALTY", "KNEEL", "SPIKE", "ONSIDE",
}


def _normalize(s):
    s = "".join(ch for ch in str(s).upper().strip() if ch.isalnum() or ch == " ").strip()
    if s.startswith("OS "):
        s = s[3:].strip()
    return s


def map_columns(df):
    """Rename incoming columns to standard names. Returns (df, matched, missing)."""
    df = df.copy()
    norm_incoming = {_normalize(c): c for c in df.columns}
    rename, matched = {}, {}
    for standard, aliases in COLUMN_ALIASES.items():
        fallback = None
        for alias in aliases:
            na = _normalize(alias)
            if na in norm_incoming:
                original = norm_incoming[na]
                if fallback is None:
                    fallback = original
                has_data = (
                    df[original]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .str.lower()
                    .replace({"nan": "", "none": "", "nat": "", "<na>": ""})
                    .ne("")
                    .any()
                )
                if has_data:
                    rename[original] = standard
                    matched[standard] = original
                    break
        else:
            if fallback is not None:
                rename[fallback] = standard
                matched[standard] = fallback
    for standard, source in matched.items():
        if standard in df.columns and standard != source:
            df = df.drop(columns=[standard])
    df = df.rename(columns=rename)
    df = df.loc[:, ~df.columns.duplicated()]
    missing = [s for s in COLUMN_ALIASES if s not in matched]
    return df, matched, missing


def check_required(matched):
    return [c for c in REQUIRED_COLS if c not in matched]


def _clean(v) -> str:
    if v is None:
        return ""
    try:
        if v != v:
            return ""
    except Exception:
        pass
    s = str(v).strip()
    return "" if s.lower() in ("", "nan", "nat", "<na>") else s


def _num(v, default=0.0):
    try:
        f = float(v)
        if f != f:
            return default
        return f
    except (TypeError, ValueError):
        return default


def pct(n, d):
    return round(n / d * 100) if d > 0 else 0


def pct_phrase(n, d):
    if not d:
        return "—"
    return f"{pct(n, d)}% ({n} of {d})"


def parse_yard_line(raw):
    """Return a signed yard line: negative = own side, positive = opponent side.

    Accepts Hudl numbers plus common coach formats: +35, -20, OWN 25, OPP 35, 50.
    """
    if raw is None:
        return None
    try:
        if raw != raw:
            return None
    except Exception:
        pass
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return float(raw)
    s = str(raw).strip().upper()
    if not s or s in ("NAN", "NONE"):
        return None
    s = s.replace("YARD LINE", "").replace("YARDLINE", "").replace("YD LN", "").strip()
    if s in ("MIDFIELD", "MID", "50", "+50", "-50"):
        return 50.0
    m = re.match(r"^(OWN|OUR|O)\s*([0-9]+(?:\.[0-9]+)?)$", s)
    if m:
        return -abs(float(m.group(2)))
    m = re.match(r"^(OPP|OPPONENT|THEIR|D)\s*([0-9]+(?:\.[0-9]+)?)$", s)
    if m:
        return abs(float(m.group(2)))
    m = re.match(r"^([+-]?[0-9]+(?:\.[0-9]+)?)$", s)
    if m:
        return float(m.group(1))
    try:
        return float(s)
    except ValueError:
        return None


def get_zone(y):
    y = parse_yard_line(y)
    if y is None:
        return None
    try:
        if y <= -1 and y >= -20:
            return "BZ"
        if y <= -21 and y >= -49:
            return "OF"
        if y >= 40 and y <= 50:
            return "MF"
        if y >= 21 and y <= 39:
            return "FZ"
        if y >= 11 and y <= 20:
            return "RZ"
        if y >= 1 and y <= 10:
            return "GL"
    except Exception:
        pass
    return None


def is_success(dn, dist, gain, zone, yard_ln, is_td):
    """Success = TD (auto), or gained enough yards for the down.
    Goal line/inside 10: measure yards needed to reach end zone.
    Else: 1st >=40%, 2nd >=50%, 3rd/4th = convert (100%)."""
    if is_td:
        return True
    try:
        dn = int(dn)
        dist = float(dist)
        gain = float(gain)
    except Exception:
        return None
    if zone == "GL":
        try:
            to_goal = parse_yard_line(yard_ln)
            if to_goal is not None and to_goal > 0:
                dist = to_goal
        except Exception:
            pass
    if dist <= 0:
        dist = 10
    if dn == 1:
        return gain >= 0.40 * dist
    if dn == 2:
        return gain >= 0.50 * dist
    if dn >= 3:
        return gain >= dist
    return None


def normalize_hash(raw):
    s = _clean(raw).upper()
    if not s:
        return ""
    if s in ("L", "LEFT", "LT", "LFT", "LH"):
        return "L"
    if s in ("R", "RIGHT", "RT", "RH"):
        return "R"
    if s in ("M", "MID", "MIDDLE", "C", "CENTER", "MH"):
        return "M"
    return s


def classify_play_type(raw):
    """Return (kind, skip_reason). kind is Run, Pass, RPO, or None if skipped."""
    s = _clean(raw).upper().replace("_", " ").replace("-", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if s in RUN_TYPES:
        return "Run", None
    if s in PASS_TYPES:
        return "Pass", None
    if s in RPO_TYPES:
        return "RPO", None
    if not s:
        return None, "blank PLAY TYPE"
    if s in SKIP_TYPES:
        return None, f"not a run or pass ({_clean(raw)})"
    return None, f"PLAY TYPE not recognized ({_clean(raw)})"


def read_blitz(raw):
    """Return (blitzed, label, tagged).

    blitzed is True, False, or None if untagged.
    Blank is untagged, not confirmed no pressure.
    Explicit no-pressure tags (0, No, No Blitz, None) stay no pressure.
    """
    s = _clean(raw)
    if not s:
        return None, "Not tagged", False
    key = s.upper()
    if key in NO_PRESSURE_TAGS:
        return False, "No pressure", True
    try:
        n = float(s)
        if n <= 0:
            return False, "No pressure", True
        extra = int(n) if n == int(n) else n
        label = f"{extra} extra rusher" + ("s" if extra != 1 else "")
        return True, label, True
    except ValueError:
        return True, s, True


def formation_family(name):
    """Group only when the tagged name itself says 2x2, trips, empty, or TE.
    Never guess a structure from an unfamiliar name."""
    s = _clean(name)
    if not s:
        return None
    u = s.upper()
    if re.search(r"2\s*[X×]\s*2", u) or u in ("2X2", "2 X 2"):
        return "2x2"
    if "TRIP" in u or re.search(r"3\s*[X×]\s*1", u):
        return "3x1 / trips"
    if "EMPTY" in u:
        return "Empty"
    if re.search(r"\bTE\b", u) or "TIGHT" in u:
        return "Tight end set"
    return None


def personnel_family(name):
    s = _clean(name)
    if not s:
        return None
    digits = re.sub(r"[^0-9]", "", s)
    if digits in ("12", "13", "21", "22", "23"):
        return "Tight end personnel (12/13/21/22/23)"
    if digits in ("10", "11", "20"):
        return "Spread personnel (10/11/20)"
    return None


def motion_bucket(raw):
    s = _clean(raw)
    if not s:
        return "Motion not tagged"
    if s.upper() in ("NO", "NONE", "N", "0", "NO MOTION"):
        return "No motion"
    return s


def load_plays(df):
    """Parse mapped rows. Returns (plays, info)."""
    plays = []
    skipped = []
    skip_counts = Counter()
    for idx, row in df.iterrows():
        kind, reason = classify_play_type(row.get("PLAY TYPE", ""))
        if kind is None:
            skip_counts[reason] += 1
            skipped.append({"row": int(idx) + 2, "reason": reason})
            continue
        yl_raw = row.get("YARD LN", "")
        zone = get_zone(yl_raw)
        if not zone:
            reason = "yard line missing or not readable"
            skip_counts[reason] += 1
            skipped.append({"row": int(idx) + 2, "reason": reason})
            continue
        dn_v = int(_num(row.get("DN", 0)))
        dist_v = _num(row.get("DIST", 0))
        gain_v = _num(row.get("GN/LS", 0))
        result = _clean(row.get("RESULT", ""))
        is_td = ("TD" in result.upper()) or ("TOUCHDOWN" in result.upper())
        succ = is_success(dn_v, dist_v, gain_v, zone, yl_raw, is_td)
        expl = (gain_v >= 10) if kind == "Run" else (gain_v >= 15)
        blitzed, blitz_lbl, blitz_tagged = read_blitz(row.get("BLITZ", ""))
        plays.append({
            "row": int(idx) + 2,
            "zone": zone,
            "dn": dn_v,
            "dist": dist_v,
            "hash": normalize_hash(row.get("HASH", "")),
            "form": _clean(row.get("OFF FORM", "")),
            "play": _clean(row.get("OFF PLAY", "")),
            "dir": _clean(row.get("PLAY DIR", "")),
            "rp": kind,
            "gnls": gain_v,
            "front": _clean(row.get("DEF FRONT", "")),
            "cov": _clean(row.get("COVERAGE", "")),
            "blitz": blitz_lbl,
            "blitzed": blitzed,
            "blitz_tagged": blitz_tagged,
            "result": result,
            "succ": succ,
            "expl": expl,
            "td": is_td,
            "qtr": _clean(row.get("QTR", "")),
            "yard_ln": parse_yard_line(yl_raw),
            "yard_raw": _clean(yl_raw),
            "pers": _clean(row.get("PERSONNEL", "")),
            "motion": _clean(row.get("MOTION", "")),
            "gap": _clean(row.get("GAP", "")),
            "pass_zone": _clean(row.get("PASS ZONE", "")),
            "prot": _clean(row.get("PROTECTION", "")),
            "family": formation_family(row.get("OFF FORM", "")),
            "pers_family": personnel_family(row.get("PERSONNEL", "")),
            "motion_bucket": motion_bucket(row.get("MOTION", "")),
        })
    info = {
        "raw_rows": int(len(df)),
        "loaded": len(plays),
        "skipped": len(skipped),
        "skip_counts": dict(skip_counts),
        "skipped_rows": skipped[:40],
    }
    return plays, info


def _filled(plays, key):
    return [p for p in plays if _clean(p.get(key))]


def _succ_rate(plays):
    v = [p for p in plays if p.get("succ") is not None]
    if not v:
        return None
    return round(sum(1 for p in v if p["succ"]) / len(v) * 100)


def _won_count(plays):
    v = [p for p in plays if p.get("succ") is not None]
    return sum(1 for p in v if p["succ"]), len(v)


def _expl_rate(plays):
    if not plays:
        return None
    return round(sum(1 for p in plays if p.get("expl")) / len(plays) * 100)


def _ypp(plays):
    if not plays:
        return None
    return round(sum(p["gnls"] for p in plays) / len(plays), 1)


def summarize(plays):
    n = len(plays)
    won, won_n = _won_count(plays)
    return {
        "n": n,
        "ypp": _ypp(plays),
        "success": _succ_rate(plays),
        "won": won,
        "won_n": won_n,
        "explosive": _expl_rate(plays),
        "big": sum(1 for p in plays if p.get("expl")),
        "small": n < MIN_N,
        "run_n": sum(1 for p in plays if p["rp"] == "Run"),
        "pass_n": sum(1 for p in plays if p["rp"] == "Pass"),
        "rpo_n": sum(1 for p in plays if p["rp"] == "RPO"),
    }


def top_counts(plays, key, n=3, skip_blank=True):
    vals = []
    for p in plays:
        v = _clean(p.get(key, ""))
        if skip_blank and not v:
            continue
        if v in ("Not tagged",):
            continue
        vals.append(v)
    if not vals:
        return []
    return [{"v": v, "n": c, "of": len(vals)} for v, c in Counter(vals).most_common(n)]


def top_phrase(plays, key):
    tops = top_counts(plays, key, 1)
    if not tops:
        return "—"
    t = tops[0]
    return f"{t['v']}, {t['n']} of {t['of']}"


def pressure_stats(plays):
    tagged = [p for p in plays if p.get("blitzed") is not None]
    untagged = [p for p in plays if p.get("blitzed") is None]
    pressed = [p for p in tagged if p.get("blitzed") is True]
    no_p = [p for p in tagged if p.get("blitzed") is False]
    return {
        "n": len(plays),
        "tagged": len(tagged),
        "untagged": len(untagged),
        "pressed": len(pressed),
        "no_pressure": len(no_p),
        "rate_tagged": pct(len(pressed), len(tagged)) if tagged else None,
        "rate_blank_as_no": pct(len(pressed), len(plays)) if plays else None,
        "phrase": (
            "BLITZ was not tagged"
            if not tagged
            else pct_phrase(len(pressed), len(tagged))
        ),
    }


def situation_row(plays, label):
    s = summarize(plays)
    pr = pressure_stats(plays)
    s.update({
        "name": label,
        "front": top_phrase(plays, "front"),
        "cov": top_phrase(plays, "cov"),
        "front_top": (top_counts(plays, "front", 1) or [{"v": "—", "n": 0, "of": 0}])[0],
        "cov_top": (top_counts(plays, "cov", 1) or [{"v": "—", "n": 0, "of": 0}])[0],
        "pressure": pr,
        "fronts": top_counts(plays, "front", 3),
        "covs": top_counts(plays, "cov", 3),
        "pressures": top_counts([p for p in plays if p.get("blitzed") is True], "blitz", 3),
    })
    return s


def _group_rows(plays, key, min_n=0):
    groups = defaultdict(list)
    for p in plays:
        val = _clean(p.get(key, ""))
        if not val or val == "Not tagged":
            continue
        groups[val].append(p)
    rows = []
    for name, lst in groups.items():
        row = summarize(lst)
        row["name"] = name
        row["pressure"] = pressure_stats(lst)
        rows.append(row)
    rows.sort(key=lambda r: (-r["n"], r["name"]))
    if min_n:
        rows = [r for r in rows if r["n"] >= min_n]
    return rows


def _best_against(plays, look_key, item_key, min_n=3):
    """What other offenses gained most against each defensive look."""
    looks = defaultdict(list)
    for p in plays:
        look = _clean(p.get(look_key, ""))
        if look:
            looks[look].append(p)
    out = []
    for look, lst in looks.items():
        items = defaultdict(list)
        for p in lst:
            item = _clean(p.get(item_key, ""))
            if item:
                items[item].append(p)
        ranked = []
        for item, g in items.items():
            if len(g) < min_n:
                continue
            ranked.append({
                "look": look,
                "item": item,
                "n": len(g),
                "ypp": _ypp(g),
                "success": _succ_rate(g),
                "won": _won_count(g)[0],
                "won_n": _won_count(g)[1],
                "explosive": _expl_rate(g),
                "big": sum(1 for p in g if p.get("expl")),
            })
        ranked.sort(key=lambda r: (-(r["ypp"] or -999), -r["n"]))
        out.append({"look": look, "n": len(lst), "best": ranked[:5], "summary": summarize(lst)})
    out.sort(key=lambda r: -r["n"])
    return out


def predictability(plays):
    tells = []
    situations = list(DD_BUCKETS) + [
        ("Red zone", lambda p: p["zone"] == "RZ"),
        ("Goal line", lambda p: p["zone"] == "GL"),
        ("Backed up", lambda p: p["zone"] == "BZ"),
    ]
    for label, fn in situations:
        lst = [p for p in plays if fn(p)]
        if len(lst) < MIN_N:
            continue
        for key, kind in (("front", "front"), ("cov", "coverage"), ("blitz", "pressure")):
            if key == "blitz":
                pool = [p for p in lst if p.get("blitzed") is True]
                tagged = [p for p in lst if p.get("blitzed") is not None]
                if len(tagged) >= MIN_N and pct(len(pool), len(tagged)) >= TELL_PCT:
                    tells.append({
                        "situation": label,
                        "call": "Pressure",
                        "kind": "pressure",
                        "top_n": len(pool),
                        "n": len(tagged),
                        "phrase": f"{label}: pressure, {len(pool)} of {len(tagged)} tagged snaps.",
                    })
                continue
            tops = top_counts(lst, key, 1)
            if not tops:
                continue
            t = tops[0]
            if t["of"] >= MIN_N and pct(t["n"], t["of"]) >= TELL_PCT:
                tells.append({
                    "situation": label,
                    "call": t["v"],
                    "kind": kind,
                    "top_n": t["n"],
                    "n": t["of"],
                    "phrase": f"{label}: {t['v']}, {t['n']} of {t['of']} times.",
                })
    tells.sort(key=lambda t: (-(t["top_n"] / t["n"]), -t["n"]))
    return tells


def tag_coverage(plays, matched=None):
    matched = matched or {}
    return {
        "front": bool(_filled(plays, "front")),
        "coverage": bool(_filled(plays, "cov")),
        "blitz": any(p.get("blitz_tagged") for p in plays),
        "form": bool(_filled(plays, "form")),
        "pers": bool(_filled(plays, "pers")),
        "motion": any(p.get("motion") for p in plays),
        "play": bool(_filled(plays, "play")),
        "dir": bool(_filled(plays, "dir")),
        "hash": bool(_filled(plays, "hash")),
        "gap": bool(_filled(plays, "gap")),
        "pass_zone": bool(_filled(plays, "pass_zone")),
        "prot": bool(_filled(plays, "prot")),
        "front_col": "DEF FRONT" in matched if matched else bool(_filled(plays, "front")),
        "cov_col": "COVERAGE" in matched if matched else bool(_filled(plays, "cov")),
        "blitz_col": "BLITZ" in matched if matched else any(p.get("blitz_tagged") for p in plays),
    }


def missing_tag_notes(tags):
    notes = []
    if not tags["front"]:
        notes.append("DEF FRONT is not tagged. Front reports need that column. FRONT also works.")
    if not tags["coverage"]:
        notes.append("COVERAGE is not tagged. Coverage reports need that column. COV also works.")
    if not tags["blitz"]:
        notes.append(
            "BLITZ is not tagged. Pressure reports need that column. "
            "If your staff leaves BLITZ blank to mean no pressure, tag 0 or No on those snaps so blanks are not treated as unknown."
        )
    if not tags["form"]:
        notes.append("OFF FORM is not tagged. Formation reports need the names you use in Hudl.")
    if not tags["pers"]:
        notes.append("PERSONNEL is not tagged. Personnel reports need that column.")
    if not tags["motion"]:
        notes.append("MOTION is not tagged. Motion reports need that column.")
    if not tags["play"]:
        notes.append("OFF PLAY is not tagged. Concept reports need the play name.")
    return notes


def takeaways(plays, tags):
    lines = []
    if len(plays) < MIN_N:
        return [f"Only {len(plays)} snaps made it into this report. That is too few to call a tendency. Watch the film log and tag more plays."]
    if tags["front"]:
        t = top_counts(plays, "front", 1)
        if t:
            lines.append(f"Base front is {t[0]['v']}: {t[0]['n']} of {t[0]['of']} tagged snaps.")
    if tags["coverage"]:
        t = top_counts(plays, "cov", 1)
        if t:
            lines.append(f"Base coverage is {t[0]['v']}: {t[0]['n']} of {t[0]['of']} tagged snaps.")
    pr = pressure_stats(plays)
    if pr["tagged"]:
        extra = ""
        if pr["untagged"]:
            extra = f" {pr['untagged']} snaps have no BLITZ tag. If blank means no pressure for your staff, the rate is {pr['rate_blank_as_no']}% ({pr['pressed']} of {pr['n']})."
        lines.append(f"They brought pressure on {pr['phrase']} tagged snaps.{extra}")
    third = [p for p in plays if p["dn"] == 3 and p["dist"] >= 7]
    if len(third) >= MIN_N and tags["coverage"]:
        t = top_counts(third, "cov", 1)
        if t and pct(t[0]["n"], t[0]["of"]) >= TELL_PCT:
            lines.append(f"3rd & long (7+): {t[0]['v']}, {t[0]['n']} of {t[0]['of']} times.")
    cov_rows = _group_rows(plays, "cov")
    hurt = [r for r in cov_rows if r["n"] >= MIN_N and r["ypp"] is not None]
    if hurt:
        worst = max(hurt, key=lambda r: r["ypp"])
        lines.append(
            f"Other offenses gained the most against {worst['name']}: {worst['ypp']} yards a play on {worst['n']} snaps."
        )
    return lines[:5]


def call_sheet_rows(plays, tags):
    rows = []
    for label, fn in CALL_SHEET_ROWS:
        if fn is None:
            rows.append({
                "name": label,
                "n": 0,
                "they_show": "Write your openers here. Use the 1st & 10 look as a starting point.",
                "idea": "",
                "general": "",
                "blank": True,
            })
            continue
        lst = [p for p in plays if fn(p)]
        sit = situation_row(lst, label)
        they = []
        if lst:
            they.append(f"{len(lst)} snaps")
            if tags["front"] and sit["front"] != "—":
                they.append(f"front {sit['front']}")
            if tags["coverage"] and sit["cov"] != "—":
                they.append(f"coverage {sit['cov']}")
            if sit["pressure"]["tagged"]:
                they.append(f"pressure {sit['pressure']['phrase']}")
            elif not tags["blitz"]:
                they.append("pressure not tagged")
        else:
            they.append("No snaps in this spot on this film.")
        idea = ""
        general = ""
        if len(lst) >= MIN_N:
            # Film-tied idea: best concept or formation with a count
            concepts = _group_rows([p for p in lst if p.get("play")], "play")
            concepts = [c for c in concepts if c["n"] >= MIN_N and c["ypp"] is not None]
            if concepts:
                best = max(concepts, key=lambda r: (r["ypp"], r["n"]))
                idea = (
                    f"Idea to consider, from this film: other offenses gained {best['ypp']} yards a play "
                    f"with {best['name']} ({best['n']} snaps) in this spot. That is not proof it will work for us."
                )
            else:
                idea = "No concept had 8 or more snaps in this spot. Do not hang a call on a handful of plays."
            cov = sit["cov_top"]["v"] if sit["cov_top"]["n"] else ""
            if cov in GENERAL_IDEAS:
                general = GENERAL_IDEAS[cov]
            if sit["pressure"]["rate_tagged"] and sit["pressure"]["rate_tagged"] >= 40:
                general = (general + " " if general else "") + GENERAL_IDEAS["pressure"]
        elif lst:
            idea = "Small sample. Do not hang a call on this count alone."
        rows.append({
            "name": label,
            "n": len(lst),
            "they_show": "; ".join(they),
            "idea": idea,
            "general": general.strip(),
            "blank": False,
            "small": len(lst) < MIN_N,
            "sit": sit,
        })
    return rows


def build_report(plays, load_info=None, matched=None, opp="", week="", date=""):
    load_info = load_info or {"raw_rows": len(plays), "loaded": len(plays), "skipped": 0, "skip_counts": {}}
    tags = tag_coverage(plays, matched)
    situations = [situation_row([p for p in plays if fn(p)], label) for label, fn in DD_BUCKETS]
    zones = [situation_row([p for p in plays if p["zone"] == z], ZONE_NAMES[z]) for z in ZONE_LIST]
    hashes = []
    for h, label in (("L", "Left hash"), ("M", "Middle hash"), ("R", "Right hash")):
        hashes.append(situation_row([p for p in plays if p["hash"] == h], label))
    forms = [situation_row(g, name) for name, g in _named_groups(plays, "form")]
    families = [situation_row(g, name) for name, g in _named_groups(plays, "family")]
    pers = [situation_row(g, name) for name, g in _named_groups(plays, "pers")]
    pers_fam = [situation_row(g, name) for name, g in _named_groups(plays, "pers_family")]
    motion = [situation_row(g, name) for name, g in _named_groups(plays, "motion_bucket")]
    report = {
        "opp": opp or "Opponent",
        "week": week or "",
        "date": date or "",
        "plays": plays,
        "load": load_info,
        "tags": tags,
        "notes": missing_tag_notes(tags),
        "overview": summarize(plays),
        "pressure": pressure_stats(plays),
        "situations": situations,
        "zones": zones,
        "hashes": hashes,
        "forms": forms,
        "families": families,
        "pers": pers,
        "pers_fam": pers_fam,
        "motion": motion,
        "fronts": _group_rows(plays, "front"),
        "coverages": _group_rows(plays, "cov"),
        "pressures": _group_rows([p for p in plays if p.get("blitzed") is True], "blitz"),
        "hurt_front_concept": _best_against(plays, "front", "play"),
        "hurt_cov_concept": _best_against(plays, "cov", "play"),
        "hurt_front_form": _best_against(plays, "front", "form"),
        "hurt_cov_form": _best_against(plays, "cov", "form"),
        "hurt_front_dir": _best_against([p for p in plays if p["rp"] == "Run"], "front", "dir"),
        "tells": predictability(plays),
        "takeaways": takeaways(plays, tags),
        "call_sheet": call_sheet_rows(plays, tags),
        "short_field": {
            "RZ": situation_row([p for p in plays if p["zone"] == "RZ"], "Red zone"),
            "GL": situation_row([p for p in plays if p["zone"] == "GL"], "Goal line"),
            "BZ": situation_row([p for p in plays if p["zone"] == "BZ"], "Backed up"),
        },
    }
    return report


def _named_groups(plays, key):
    groups = defaultdict(list)
    for p in plays:
        val = p.get(key)
        if not val:
            continue
        groups[str(val)].append(p)
    return sorted(groups.items(), key=lambda kv: (-len(kv[1]), kv[0]))


def analyze_dataframe(df, opp="", week="", date=""):
    df, matched, missing = map_columns(df)
    plays, info = load_plays(df)
    report = build_report(plays, info, matched, opp, week, date)
    report["matched"] = matched
    report["missing"] = missing
    return report


# ── Excel ─────────────────────────────────────────────────────
FN = "Arial"
CW = "FFFFFFFF"
CL = "FFF5F5F5"
CB = "FF16213E"
CBl = "FF1A5276"
CTe = "FF0E7060"
CR = "FFC0392B"
CGOOD = "FFC6EFCE"
CBAD = "FFFFC7CE"
CGRAY = "FFD9D9D9"
CYEL = "FFFFF2CC"
CDG = "FF555555"


def _fil(c):
    return PatternFill("solid", fgColor=c)


def _bdr():
    s = Side(style="thin", color="FFB0B0B0")
    return Border(left=s, right=s, top=s, bottom=s)


def _sc(ws, r, c, val="", bold=False, sz=11, fc="FF000000", bg=None, h="center", wrap=True):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = Font(name=FN, bold=bold, size=sz, color=fc)
    if bg:
        cell.fill = _fil(bg)
    cell.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    cell.border = _bdr()
    return cell


def _banner(ws, r, txt, nc, bg=CB, fc=CW, sz=16, ht=28):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
    c = ws.cell(row=r, column=1, value=txt)
    c.font = Font(name=FN, bold=True, size=sz, color=fc)
    c.fill = _fil(bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = ht
    return c


def _note(ws, r, txt, nc, sz=10, ht=32, bg="FFF0F0F0"):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
    c = ws.cell(row=r, column=1, value=txt)
    c.font = Font(name=FN, size=sz, italic=True, color=CDG)
    c.fill = _fil(bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = ht
    return c


def _widths(ws, lst):
    for i, w in enumerate(lst, 1):
        ws.column_dimensions[gcl(i)].width = w


def _print_setup(ws, fit_height=0, freeze="A4", landscape=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID if landscape else ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = freeze
    ws.page_setup.horizontalCentered = True
    ws.oddFooter.left.text = "Green = good for us as the offense    Red = warning"
    ws.oddFooter.right.text = "Offensive IQ  ·  film of their defense vs other teams"


def _prod_bg(row):
    if not row or row.get("n", 0) < MIN_N or row.get("success") is None:
        return CGRAY if row and 0 < row.get("n", 0) < MIN_N else None
    if row["success"] >= 55 or (row.get("ypp") or 0) >= 6.5:
        return CGOOD
    if row["success"] <= 40 or (row.get("ypp") is not None and row["ypp"] <= 3.5):
        return CBAD
    return None


def _warn_bg(rate, n):
    if n < MIN_N or rate is None:
        return CGRAY if 0 < n < MIN_N else None
    if rate >= 40:
        return CBAD
    return None


def _hdr_row(ws, r, headers, bg=CB):
    for i, h in enumerate(headers, 1):
        _sc(ws, r, i, h, bold=True, sz=10, fc=CW, bg=bg)
    ws.row_dimensions[r].height = 22


def _sit_table(ws, r, rows, title):
    nc = 8
    _banner(ws, r, title, nc, bg=CBl, sz=13, ht=22)
    r += 1
    _hdr_row(ws, r, ["Situation", "Snaps", "Front", "Coverage", "Pressure", "Yards / play", "Offense won the down", "Big plays"])
    r += 1
    for i, row in enumerate(rows):
        bg = CL if i % 2 == 0 else CW
        prod = _prod_bg(row)
        pr = row.get("pressure") or {}
        warn = _warn_bg(pr.get("rate_tagged"), pr.get("tagged") or 0)
        small = "  · small sample" if row.get("n", 0) and row["n"] < MIN_N else ""
        vals = [
            row["name"] + small,
            row["n"],
            row.get("front", "—"),
            row.get("cov", "—"),
            pr.get("phrase", "—"),
            "—" if row.get("ypp") is None else row["ypp"],
            "—" if row.get("success") is None else f"{row['success']}% ({row['won']} of {row['won_n']})",
            "—" if row.get("explosive") is None else f"{row['explosive']}% ({row['big']} of {row['n']})",
        ]
        for c, v in enumerate(vals, 1):
            cell_bg = bg
            if c in (6, 7, 8) and prod:
                cell_bg = prod
            if c == 5 and warn:
                cell_bg = warn
            _sc(ws, r, c, v, sz=10, bg=cell_bg, h="left" if c in (1, 3, 4, 5) else "center")
        ws.row_dimensions[r].height = 24
        r += 1
    return r + 1


def build_excel(report) -> bytes:
    wb = Workbook()
    plays = report["plays"]
    opp = report["opp"]
    week = report["week"]
    date = report["date"]

    # 1. Summary
    ws = wb.active
    ws.title = "1. Game Plan Summary"
    nc = 8
    _widths(ws, [28, 16, 22, 22, 20, 16, 22, 18])
    _banner(ws, 1, f"OFFENSIVE IQ  ·  GAME PLAN SUMMARY  ·  {opp}", nc, sz=18, ht=32)
    meta = "  ·  ".join(x for x in [f"Week {week}" if week else "", date, f"{report['overview']['n']} snaps from other offenses"] if x)
    _note(ws, 2, meta + "   Start here. Print landscape.", nc, sz=11, ht=20, bg="FFEAF2F8")
    _note(ws, 3, HOW_TO_READ, nc, sz=10, ht=78)
    r = 4
    ov = report["overview"]
    pr = report["pressure"]
    tags = report["tags"]
    facts = [
        ("Snaps used", str(ov["n"])),
        ("Rows skipped", f"{report['load'].get('skipped', 0)} of {report['load'].get('raw_rows', ov['n'])}"),
        ("Base front", top_phrase(plays, "front") if tags["front"] else "Tag DEF FRONT"),
        ("Base coverage", top_phrase(plays, "cov") if tags["coverage"] else "Tag COVERAGE"),
        ("Pressure", pr["phrase"] if pr["tagged"] else "Tag BLITZ"),
        ("Yards / play given up", "—" if ov["ypp"] is None else str(ov["ypp"])),
        ("Offense won the down", "—" if ov["success"] is None else f"{ov['success']}% ({ov['won']} of {ov['won_n']})"),
        ("Big plays given up", f"{ov['explosive']}% ({ov['big']} of {ov['n']})" if ov["n"] else "—"),
    ]
    _banner(ws, r, "WHO THEY ARE", nc, bg=CTe, sz=13, ht=22)
    r += 1
    for i, (lbl, val) in enumerate(facts):
        col = 1 if i < 4 else 5
        rr = r + (i % 4)
        _sc(ws, rr, col, lbl, bold=True, sz=10, fc=CW, bg=CB, h="left")
        _sc(ws, rr, col + 1, val, sz=11, bg=CL, h="left")
        ws.merge_cells(start_row=rr, start_column=col + 1, end_row=rr, end_column=col + 3)
        ws.row_dimensions[rr].height = 22
    r += 5
    _banner(ws, r, "THINGS TO KNOW", nc, bg=CR, sz=13, ht=22)
    r += 1
    takes = report["takeaways"] or ["Not enough tagged film to write takeaways."]
    for t in takes:
        _note(ws, r, t, nc, sz=12, ht=24, bg="FFFFF8E7")
        r += 1
    if report["notes"]:
        _banner(ws, r, "TAGGING NOTES", nc, bg=CBl, sz=13, ht=22)
        r += 1
        for n in report["notes"]:
            _note(ws, r, n, nc, sz=10, ht=22)
            r += 1
    if report["load"].get("skip_counts"):
        bits = [f"{k}: {v}" for k, v in report["load"]["skip_counts"].items()]
        _note(ws, r, "Skipped rows — " + "; ".join(bits), nc, sz=10, ht=28, bg=CYEL)
        r += 1
    r += 1
    r = _sit_table(ws, r, [s for s in report["situations"] if s["n"]], "WHAT YOU WILL SEE BY DOWN AND DISTANCE")
    _print_setup(ws, fit_height=1, freeze="A4")
    ws.sheet_properties.tabColor = "0E7060"
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.print_title_rows = "1:3"

    # 2. Situations
    ws = wb.create_sheet("2. Situations")
    _widths(ws, [28, 12, 24, 24, 22, 14, 24, 18])
    r = 1
    _banner(ws, r, "SITUATIONS  ·  front, coverage, and pressure with counts", 8, sz=16, ht=30)
    r = 2
    _note(ws, r, "Use this sheet for 1st & 10, 2nd down, and 3rd down. " + HOW_TO_READ, 8, ht=44)
    r = 4
    r = _sit_table(ws, r, report["situations"], "DOWN AND DISTANCE")
    r = _sit_table(ws, r, report["zones"], "FIELD SPOT")
    r = _sit_table(ws, r, report["hashes"], "HASH")
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "1A5276"

    # 3. Formations
    ws = wb.create_sheet("3. Formations")
    _widths(ws, [32, 12, 24, 24, 22, 14, 24, 18])
    _banner(ws, 1, "FORMATIONS, PERSONNEL, AND MOTION", 8, sz=16, ht=30)
    _note(ws, 2, "Names are exactly what you tagged. A family row appears only when the tag itself says 2x2, trips, empty, or TE. Unfamiliar names are never guessed.", 8, ht=36)
    r = 4
    if report["families"]:
        r = _sit_table(ws, r, report["families"], "TAGGED FAMILIES (only when the name says so)")
    if report["forms"]:
        r = _sit_table(ws, r, report["forms"], "EVERY FORMATION NAME YOU TAGGED")
    else:
        _note(ws, r, "OFF FORM is not tagged. Formation reports need the names you use in Hudl.", 8)
        r += 2
    if report["pers"]:
        r = _sit_table(ws, r, report["pers"], "PERSONNEL")
        if report["pers_fam"]:
            r = _sit_table(ws, r, report["pers_fam"], "PERSONNEL FAMILIES")
    else:
        _note(ws, r, "PERSONNEL is not tagged. This section needs that column.", 8)
        r += 2
    if tags["motion"]:
        r = _sit_table(ws, r, report["motion"], "MOTION")
    else:
        _note(ws, r, "MOTION is not tagged. This section needs that column. Blank is treated as not tagged, not as no motion.", 8)
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "7D6608"

    # 4. Pressure
    ws = wb.create_sheet("4. Pressure")
    _widths(ws, [28, 12, 24, 24, 22, 14, 24, 18])
    _banner(ws, 1, "PRESSURE  ·  when and from where they bring it", 8, sz=16, ht=30)
    pr = report["pressure"]
    if not pr["tagged"]:
        _note(ws, 2, "BLITZ is not tagged. This sheet needs that column. PRESSURE also works. If blank means no pressure for your staff, tag 0 or No.", 8, ht=36)
    else:
        extra = ""
        if pr["untagged"]:
            extra = (
                f" {pr['untagged']} snaps are untagged. Tagged pressure rate: {pr['phrase']}. "
                f"If your staff leaves BLITZ blank to mean no pressure, the rate is {pr['rate_blank_as_no']}% ({pr['pressed']} of {pr['n']})."
            )
        _note(ws, 2, f"Pressure on tagged snaps: {pr['phrase']}.{extra}", 8, ht=40)
    r = 4
    r = _sit_table(ws, r, report["situations"], "PRESSURE BY DOWN AND DISTANCE")
    r = _sit_table(ws, r, report["zones"], "PRESSURE BY FIELD SPOT")
    r = _sit_table(ws, r, report["hashes"], "PRESSURE BY HASH")
    if report["forms"]:
        r = _sit_table(ws, r, report["forms"], "PRESSURE BY FORMATION")
    if report["pressures"]:
        _banner(ws, r, "NAMED PRESSURES", 8, bg=CBl, sz=13, ht=22)
        r += 1
        _hdr_row(ws, r, ["Pressure", "Snaps", "Yards / play", "Offense won the down", "Big plays", "", "", ""])
        r += 1
        for row in report["pressures"]:
            bg = _prod_bg(row) or CW
            vals = [row["name"], row["n"], row["ypp"], f"{row['success']}% ({row['won']} of {row['won_n']})" if row["success"] is not None else "—",
                    f"{row['explosive']}% ({row['big']} of {row['n']})", "", "", ""]
            for c, v in enumerate(vals, 1):
                _sc(ws, r, c, v, sz=10, bg=bg, h="left" if c == 1 else "center")
            r += 1
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "4A235A"

    # 5. Short field
    ws = wb.create_sheet("5. Red Zone Goal Line")
    _widths(ws, [28, 12, 24, 24, 22, 14, 24, 18])
    _banner(ws, 1, "RED ZONE, GOAL LINE, AND BACKED UP", 8, sz=16, ht=30)
    _note(ws, 2, "These are the spots where one bad series swings the game. Counts are on every line.", 8, ht=24)
    r = 4
    r = _sit_table(ws, r, [report["short_field"]["RZ"], report["short_field"]["GL"], report["short_field"]["BZ"]], "SHORT FIELD LOOKS")
    for key, title in (("RZ", "RED ZONE BY DOWN"), ("GL", "GOAL LINE BY DOWN"), ("BZ", "BACKED UP BY DOWN")):
        rows = []
        for label, fn in DD_BUCKETS:
            lst = [p for p in plays if p["zone"] == key and fn(p)]
            if lst:
                rows.append(situation_row(lst, label))
        if rows:
            r = _sit_table(ws, r, rows, title)
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "C0392B"

    # 6. What hurt them
    ws = wb.create_sheet("6. What Hurt Them")
    _widths(ws, [22, 24, 12, 14, 24, 16, 28, 18])
    _banner(ws, 1, "WHAT HAS HURT THEM  ·  other offenses, not us", 8, sz=16, ht=30)
    _note(ws, 2, "Green means those other offenses gained yards. This is not proof the same call will work for us. Need OFF PLAY, OFF FORM, or PLAY DIR plus the defensive tag.", 8, ht=36)
    r = 4

    def write_hurt(r, blocks, title, item_label):
        _banner(ws, r, title, 8, bg=CTe, sz=13, ht=22)
        r += 1
        _hdr_row(ws, r, ["Their look", item_label, "Snaps", "Yards / play", "Offense won the down", "Big plays", "Note", ""])
        r += 1
        wrote = False
        for block in blocks:
            for item in block["best"]:
                wrote = True
                fake = {"n": item["n"], "success": item["success"], "ypp": item["ypp"]}
                bg = _prod_bg(fake) or CW
                note = "Small sample" if item["n"] < MIN_N else "Other offenses on this film"
                vals = [
                    block["look"], item["item"], item["n"], item["ypp"],
                    f"{item['success']}% ({item['won']} of {item['won_n']})" if item["success"] is not None else "—",
                    f"{item['explosive']}% ({item['big']} of {item['n']})",
                    note, "",
                ]
                for c, v in enumerate(vals, 1):
                    _sc(ws, r, c, v, sz=10, bg=bg, h="left" if c in (1, 2, 7) else "center")
                r += 1
        if not wrote:
            _note(ws, r, "Not enough tagged plays to rank what hurt them. Tag the play name and the defensive look.", 8)
            r += 2
        return r + 1

    r = write_hurt(r, report["hurt_cov_concept"], "PASS AND RUN CONCEPTS VS COVERAGE", "Concept")
    r = write_hurt(r, report["hurt_front_concept"], "CONCEPTS VS FRONT", "Concept")
    r = write_hurt(r, report["hurt_cov_form"], "FORMATIONS VS COVERAGE", "Formation")
    r = write_hurt(r, report["hurt_front_form"], "FORMATIONS VS FRONT", "Formation")
    r = write_hurt(r, report["hurt_front_dir"], "RUN DIRECTION VS FRONT", "Direction")
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "0E7060"

    # 7. Predictable
    ws = wb.create_sheet("7. Predictable Looks")
    _widths(ws, [70, 18, 16, 16, 16, 16, 16, 16])
    _banner(ws, 1, "WHAT THEY ARE PREDICTABLE ON", 8, sz=16, ht=30)
    _note(ws, 2, "A look is listed only when it showed up at least 6 of 10 times on 8 or more snaps. Example: 3rd & long (7+): Cover 3, 8 of 10 times.", 8, ht=32)
    r = 4
    _hdr_row(ws, r, ["What the film shows", "Call", "Count", "", "", "", "", ""])
    r += 1
    if report["tells"]:
        for t in report["tells"]:
            _sc(ws, r, 1, t["phrase"], sz=12, bg=CBAD, h="left")
            _sc(ws, r, 2, t["call"], sz=11, bg=CBAD, h="left")
            _sc(ws, r, 3, f"{t['top_n']} of {t['n']}", sz=11, bg=CBAD)
            for c in range(4, 9):
                _sc(ws, r, c, "", bg=CBAD)
            ws.row_dimensions[r].height = 24
            r += 1
    else:
        _note(ws, r, "No front, coverage, or pressure showed up 6 of 10 times on 8 or more snaps. Tag more film, or they are multiple.", 8)
    _print_setup(ws, fit_height=0, freeze="A4")
    ws.sheet_properties.tabColor = "C0392B"

    # 8. Call sheet
    ws = wb.create_sheet("8. OC Call Sheet")
    _widths(ws, [24, 10, 42, 28, 28, 22, 22, 22])
    _banner(ws, 1, "OC CALL SHEET  ·  they show this  ·  yellow is your call", 8, sz=16, ht=30)
    _note(ws, 2, "Left side is from this film. Yellow boxes are blank on purpose. Any idea is labeled. Film ideas are not proof a play will work for us. General ideas are not findings from this film.", 8, ht=36)
    r = 4
    _hdr_row(ws, r, ["Situation", "Snaps", "What they tend to show", "Idea from this film", "General idea", "Your run", "Your pass", "Your note"])
    r += 1
    for row in report["call_sheet"]:
        _sc(ws, r, 1, row["name"], bold=True, sz=10, fc=CW, bg=CTe, h="left")
        _sc(ws, r, 2, row["n"] if row["n"] else "", sz=10, bg=CL)
        _sc(ws, r, 3, row["they_show"], sz=9, bg=CL, h="left")
        _sc(ws, r, 4, row["idea"], sz=9, bg="FFEAF2F8", h="left")
        _sc(ws, r, 5, row["general"], sz=9, bg="FFFFF8E7", h="left")
        for c in range(6, 9):
            _sc(ws, r, c, "", bg=CYEL)
        ws.row_dimensions[r].height = 62
        r += 1
    _print_setup(ws, fit_height=1, freeze="A5")
    ws.sheet_properties.tabColor = "0E7060"

    # 9. Film log
    ws = wb.create_sheet("9. Film Log")
    cols = ["Row", "QTR", "DN", "DIST", "HASH", "YARD LN", "ZONE", "OFF FORM", "PERSONNEL", "MOTION",
            "OFF PLAY", "PLAY DIR", "PLAY TYPE", "GN/LS", "RESULT", "DEF FRONT", "COVERAGE", "BLITZ",
            "GAP", "PASS ZONE", "PROTECTION"]
    _widths(ws, [8, 8, 8, 8, 8, 10, 8, 16, 12, 12, 16, 10, 10, 8, 12, 14, 14, 16, 8, 10, 12])
    _banner(ws, 1, "FILM LOG  ·  every snap that made the report", len(cols), sz=14, ht=26)
    _hdr_row(ws, 2, cols)
    for i, p in enumerate(plays):
        rr = i + 3
        vals = [p["row"], p["qtr"], p["dn"], p["dist"], p["hash"], p["yard_ln"], p["zone"], p["form"], p["pers"],
                p["motion"], p["play"], p["dir"], p["rp"], p["gnls"], p["result"], p["front"], p["cov"], p["blitz"],
                p["gap"], p["pass_zone"], p["prot"]]
        bg = CL if i % 2 == 0 else CW
        for c, v in enumerate(vals, 1):
            _sc(ws, rr, c, v, sz=9, bg=bg, h="left" if c in (8, 11, 16, 17, 18) else "center")
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1A5276"

    # 10. How to read
    ws = wb.create_sheet("10. How to Read")
    _widths(ws, [36, 70, 20, 20, 20, 20, 20, 20])
    _banner(ws, 1, "HOW TO READ THIS AND WHERE THE OLD TABS WENT", 8, sz=16, ht=30)
    _note(ws, 2, HOW_TO_READ, 8, ht=56)
    r = 4
    _hdr_row(ws, r, ["Old tab", "Where it lives now", "", "", "", "", "", ""])
    r += 1
    mapping = [
        ("1. Film Log", "9. Film Log, now with quarter, yard line, personnel, motion, gap, pass zone, and protection"),
        ("2. Zone x Situation", "2. Situations, field spot and down/distance"),
        ("3. Defensive Fronts", "1. Game Plan Summary and 2. Situations"),
        ("4. Coverages", "1. Game Plan Summary and 2. Situations"),
        ("5. Blitzes", "4. Pressure"),
        ("6. Front Matchups", "6. What Hurt Them"),
        ("7. Coverage Matchups", "6. What Hurt Them"),
        ("8. Blitz Matchups", "4. Pressure and 6. What Hurt Them"),
        ("9. Pressure Summary", "4. Pressure"),
        ("10. Hash Tendencies", "2. Situations and 4. Pressure, now showing how they line up by hash"),
        ("11. Down & Distance", "2. Situations"),
        ("12. Situational Summary", "2. Situations"),
        ("13. OC Call Sheet Builder", "8. OC Call Sheet"),
        ("14. Coordinator Summary", "1. Game Plan Summary, now first"),
    ]
    for old, new in mapping:
        _sc(ws, r, 1, old, sz=10, bg=CL, h="left")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        _sc(ws, r, 2, new, sz=10, bg=CW, h="left")
        r += 1
    r += 1
    _banner(ws, r, "WHAT TO TAG IN HUDL", 8, bg=CBl, sz=13, ht=22)
    r += 1
    tags_needed = [
        ("Must have", "PLAY TYPE, YARD LN, DN, DIST, GN/LS"),
        ("Who they are", "DEF FRONT, COVERAGE, BLITZ"),
        ("Formations", "OFF FORM, using your own names"),
        ("Personnel and motion", "PERSONNEL, MOTION"),
        ("What hurt them", "OFF PLAY, PLAY DIR"),
        ("Nice to have", "HASH, QTR, RESULT, GAP, PASS ZONE, PROTECTION"),
        ("Pressure blanks", "If blank means no pressure, tag 0 or No. A blank is treated as not tagged."),
        ("Play type", "Run or Pass. Play action and screen count as pass. RPO is kept as RPO. Punts and kicks are skipped and counted."),
    ]
    for a, b in tags_needed:
        _sc(ws, r, 1, a, bold=True, sz=10, bg=CL, h="left")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        _sc(ws, r, 2, b, sz=10, bg=CW, h="left")
        r += 1
    _print_setup(ws, fit_height=1, freeze="A4")
    ws.sheet_properties.tabColor = "16213E"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_html(report) -> str:
    ov = report["overview"]
    pr = report["pressure"]
    tags = report["tags"]
    opp = report["opp"]

    def esc(s):
        return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))

    takes = "".join(f"<li>{esc(t)}</li>" for t in report["takeaways"])
    notes = "".join(f"<li>{esc(t)}</li>" for t in report["notes"])
    skip = ""
    if report["load"].get("skip_counts"):
        skip = "<p><strong>Skipped rows:</strong> " + esc("; ".join(f"{k}: {v}" for k, v in report["load"]["skip_counts"].items())) + "</p>"

    def sit_rows(rows):
        html = []
        for row in rows:
            if not row.get("n"):
                continue
            prs = row.get("pressure") or {}
            html.append(
                "<tr>"
                f"<td>{esc(row['name'])}{' · small sample' if row['n'] < MIN_N else ''}</td>"
                f"<td>{row['n']}</td>"
                f"<td>{esc(row.get('front', '—'))}</td>"
                f"<td>{esc(row.get('cov', '—'))}</td>"
                f"<td>{esc(prs.get('phrase', '—'))}</td>"
                f"<td>{'—' if row.get('ypp') is None else row['ypp']}</td>"
                f"<td>{'—' if row.get('success') is None else str(row['success']) + '% (' + str(row['won']) + ' of ' + str(row['won_n']) + ')'}</td>"
                "</tr>"
            )
        return "".join(html)

    tells = "".join(f"<li>{esc(t['phrase'])}</li>" for t in report["tells"]) or "<li>No look showed up 6 of 10 times on 8 or more snaps.</li>"
    calls = "".join(
        f"<tr><td>{esc(r['name'])}</td><td>{r['n'] or ''}</td><td>{esc(r['they_show'])}</td><td>{esc(r['idea'])}</td><td>{esc(r['general'])}</td></tr>"
        for r in report["call_sheet"]
    )
    forms = sit_rows(report["forms"]) or "<tr><td colspan='7'>Tag OFF FORM to fill this section.</td></tr>"

    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>OffensiveIQ — {esc(opp)}</title>
<style>
body{{font-family:Georgia,serif;background:#f7f4ee;color:#1b1b1b;margin:0;}}
.wrap{{max-width:1100px;margin:0 auto;padding:28px;}}
h1{{font-size:32px;margin:0 0 6px;}}
h2{{margin-top:28px;border-bottom:2px solid #1a5276;padding-bottom:4px;}}
.meta{{color:#555;}}
.cards{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:16px 0;}}
.card{{background:#fff;border:1px solid #ddd;padding:12px;}}
.card .lbl{{font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:#555;}}
.card .val{{font-size:22px;font-weight:700;}}
table{{width:100%;border-collapse:collapse;background:#fff;margin:10px 0 18px;}}
th,td{{border:1px solid #ddd;padding:7px 8px;text-align:left;font-size:14px;}}
th{{background:#16213e;color:#fff;}}
.note{{background:#fff8e7;padding:10px 12px;border-left:4px solid #c9a227;}}
.good{{color:#0e7060;}}
</style></head><body><div class="wrap">
<p class="meta">Offensive IQ · film of their defense vs other teams</p>
<h1>{esc(opp)} — game plan report</h1>
<p class="meta">{esc(report.get('week') and 'Week ' + str(report['week']) or '')} {esc(report.get('date') or '')} · {ov['n']} snaps used</p>
<div class="note">{esc(HOW_TO_READ)}</div>
<div class="cards">
  <div class="card"><div class="lbl">Snaps used</div><div class="val">{ov['n']}</div></div>
  <div class="card"><div class="lbl">Base front</div><div class="val">{esc(top_phrase(report['plays'], 'front') if tags['front'] else 'Tag DEF FRONT')}</div></div>
  <div class="card"><div class="lbl">Base coverage</div><div class="val">{esc(top_phrase(report['plays'], 'cov') if tags['coverage'] else 'Tag COVERAGE')}</div></div>
  <div class="card"><div class="lbl">Pressure</div><div class="val">{esc(pr['phrase'] if pr['tagged'] else 'Tag BLITZ')}</div></div>
</div>
<h2>Things to know</h2>
<ul>{takes}</ul>
{skip}
{"<h2>Tagging notes</h2><ul>" + notes + "</ul>" if notes else ""}
<h2>Situations</h2>
<table><tr><th>Situation</th><th>Snaps</th><th>Front</th><th>Coverage</th><th>Pressure</th><th>Yards / play</th><th>Offense won the down</th></tr>
{sit_rows(report['situations'])}</table>
<h2>Formations</h2>
<table><tr><th>Formation</th><th>Snaps</th><th>Front</th><th>Coverage</th><th>Pressure</th><th>Yards / play</th><th>Offense won the down</th></tr>
{forms}</table>
<h2>Red zone, goal line, backed up</h2>
<table><tr><th>Spot</th><th>Snaps</th><th>Front</th><th>Coverage</th><th>Pressure</th><th>Yards / play</th><th>Offense won the down</th></tr>
{sit_rows([report['short_field']['RZ'], report['short_field']['GL'], report['short_field']['BZ']])}</table>
<h2>Predictable looks</h2>
<ul>{tells}</ul>
<h2>Call sheet starter</h2>
<table><tr><th>Situation</th><th>Snaps</th><th>What they tend to show</th><th>Idea from this film</th><th>General idea</th></tr>
{calls}</table>
<p class="meta">Green in the workbook means this defense gave up yards. Red is a warning. Yards belong to the other offenses on this film.</p>
</div></body></html>"""


# ── PowerPoint ────────────────────────────────────────────────
P_NAVY = RGBColor(0x16, 0x21, 0x3E)
P_RED = RGBColor(0xC0, 0x39, 0x2B)
P_BLUE = RGBColor(0x1A, 0x52, 0x76)
P_TEAL = RGBColor(0x0E, 0x70, 0x60)
P_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
P_LGRAY = RGBColor(0xF2, 0xF2, 0xF2)
P_DGRAY = RGBColor(0x55, 0x55, 0x55)
P_BLACK = RGBColor(0x11, 0x11, 0x11)
PW, PH = Inches(13.333), Inches(7.5)


def _p_slide(prs, bg=P_WHITE):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    r = s.shapes.add_shape(1, 0, 0, PW, PH)
    r.fill.solid()
    r.fill.fore_color.rgb = bg
    r.line.fill.background()
    r.shadow.inherit = False
    sp = r._element
    sp.getparent().remove(sp)
    s.shapes._spTree.insert(2, sp)
    return s


def _p_text(slide, x, y, w, h, text, size=14, color=P_BLACK, bold=False, align=PP_ALIGN.LEFT,
            font="Calibri", anchor=MSO_ANCHOR.TOP, italic=False):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font
    return tb


def _p_table(slide, x, y, w, rows, col_widths, font_size=11, row_h=Inches(0.34)):
    gt = slide.shapes.add_table(len(rows), len(rows[0]), x, y, w, row_h * len(rows)).table
    gt.first_row = False
    gt.horz_banding = False
    for ci, cw in enumerate(col_widths):
        gt.columns[ci].width = cw
    for ri, rowvals in enumerate(rows):
        gt.rows[ri].height = row_h
        for ci, (val, opts) in enumerate(rowvals):
            cell = gt.cell(ri, ci)
            cell.margin_left = Pt(4)
            cell.margin_right = Pt(4)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = opts.get("bg", P_WHITE if ri % 2 else P_LGRAY)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = opts.get("align", PP_ALIGN.LEFT)
            run = p.add_run()
            run.text = str(val)
            run.font.size = Pt(opts.get("size", font_size))
            run.font.bold = opts.get("bold", False)
            run.font.color.rgb = opts.get("fc", P_BLACK)
            run.font.name = "Calibri"
    return gt


def build_pptx(report, primary_hex="#1A5276", accent_hex="#C9A227"):
    def _hex2rgb(h):
        h = h.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    def _lum(h):
        h = h.lstrip("#")
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return (0.299 * r + 0.587 * g + 0.114 * b) / 255

    PRIMARY = _hex2rgb(primary_hex)
    ACCENT = _hex2rgb(accent_hex)
    ON_PRIMARY = P_WHITE if _lum(primary_hex) < 0.55 else P_BLACK
    ACCENT_ON_PRIMARY = ACCENT if _lum(accent_hex) > 0.35 else P_WHITE

    prs = Presentation()
    prs.slide_width = PW
    prs.slide_height = PH
    opp = report["opp"]
    ov = report["overview"]
    pr = report["pressure"]
    tags = report["tags"]

    s = _p_slide(prs, PRIMARY)
    _p_text(s, Inches(0.8), Inches(2.2), Inches(11.7), Inches(1.0),
            "OFFENSIVE GAME PLAN", 40, ON_PRIMARY, bold=True, align=PP_ALIGN.CENTER, font="Cambria")
    _p_text(s, Inches(0.8), Inches(3.3), Inches(11.7), Inches(0.8),
            opp.upper(), 30, ACCENT_ON_PRIMARY, bold=True, align=PP_ALIGN.CENTER, font="Cambria")
    sub = "  ·  ".join(x for x in [f"Week {report['week']}" if report["week"] else "", report["date"], f"{ov['n']} snaps from other offenses"] if x)
    _p_text(s, Inches(0.8), Inches(4.3), Inches(11.7), Inches(0.5), sub, 16, RGBColor(0xCA, 0xDC, 0xFC), align=PP_ALIGN.CENTER)
    _p_text(s, Inches(0.8), Inches(6.6), Inches(11.7), Inches(0.5),
            "Film of their defense vs other teams. Not proof a play will work for us.", 12,
            RGBColor(0xCA, 0xDC, 0xFC), align=PP_ALIGN.CENTER, italic=True)

    s = _p_slide(prs)
    _p_text(s, Inches(0.5), Inches(0.3), Inches(12), Inches(0.6), "WHO THEY ARE", 32, PRIMARY, bold=True, font="Cambria")
    facts = [
        ("SNAPS", str(ov["n"])),
        ("BASE FRONT", top_phrase(report["plays"], "front") if tags["front"] else "Tag DEF FRONT"),
        ("BASE COVERAGE", top_phrase(report["plays"], "cov") if tags["coverage"] else "Tag COVERAGE"),
        ("PRESSURE", pr["phrase"] if pr["tagged"] else "Tag BLITZ"),
    ]
    for i, (lbl, val) in enumerate(facts):
        x = Inches(0.5 + i * 3.2)
        _p_text(s, x, Inches(1.1), Inches(3.0), Inches(0.3), lbl, 12, P_DGRAY, bold=True)
        _p_text(s, x, Inches(1.4), Inches(3.0), Inches(0.8), val, 16, P_BLACK, bold=True)
    y = Inches(2.4)
    _p_text(s, Inches(0.5), y, Inches(12), Inches(0.4), "THINGS TO KNOW", 18, P_RED, bold=True)
    y = Inches(2.9)
    for t in report["takeaways"][:5]:
        _p_text(s, Inches(0.6), y, Inches(12), Inches(0.55), t, 16, P_BLACK)
        y += Inches(0.55)
    _p_text(s, Inches(0.5), Inches(6.9), Inches(12), Inches(0.35), HOW_TO_READ[:180] + "…", 10, P_DGRAY, italic=True)

    def table_slide(title, rows, headers):
        sl = _p_slide(prs)
        _p_text(sl, Inches(0.5), Inches(0.3), Inches(12), Inches(0.5), title, 28, PRIMARY, bold=True, font="Cambria")
        data = [[(h, {"bg": PRIMARY, "fc": P_WHITE, "bold": True, "size": 11}) for h in headers]]
        for i, row in enumerate(rows[:10]):
            bg = P_LGRAY if i % 2 == 0 else P_WHITE
            data.append([(c, {"bg": bg, "size": 11}) for c in row])
        if len(data) == 1:
            _p_text(sl, Inches(0.5), Inches(1.5), Inches(12), Inches(0.4), "Not enough tagged snaps for this slide.", 14, P_DGRAY, italic=True)
        else:
            widths = [Inches(12.3 / len(headers))] * len(headers)
            _p_table(sl, Inches(0.5), Inches(1.0), Inches(12.3), data, widths, row_h=Inches(0.42))
        _p_text(sl, Inches(0.5), Inches(7.05), Inches(12), Inches(0.3),
                "Counts are on every line. Small sample = fewer than 8 snaps.", 10, P_DGRAY, italic=True)

    sit_rows = []
    for row in report["situations"]:
        if not row["n"]:
            continue
        sit_rows.append([
            row["name"] + (" *" if row["n"] < MIN_N else ""),
            str(row["n"]),
            row.get("front", "—"),
            row.get("cov", "—"),
            (row.get("pressure") or {}).get("phrase", "—"),
        ])
    table_slide("WHAT YOU WILL SEE", sit_rows, ["Situation", "Snaps", "Front", "Coverage", "Pressure"])

    form_rows = []
    for row in report["forms"][:10]:
        form_rows.append([
            row["name"] + (" *" if row["n"] < MIN_N else ""),
            str(row["n"]),
            row.get("front", "—"),
            row.get("cov", "—"),
            (row.get("pressure") or {}).get("phrase", "—"),
        ])
    table_slide("FORMATIONS THEY SAW", form_rows, ["Formation", "Snaps", "Front", "Coverage", "Pressure"])

    press_rows = []
    for row in report["situations"]:
        if not row["n"]:
            continue
        press_rows.append([
            row["name"],
            str(row["n"]),
            (row.get("pressure") or {}).get("phrase", "—"),
            ", ".join(f"{x['v']} ({x['n']})" for x in row.get("pressures") or []) or "—",
        ])
    table_slide("WHEN THEY BRING PRESSURE", press_rows, ["Situation", "Snaps", "Pressure", "Named pressures"])

    short_rows = []
    for row in (report["short_field"]["RZ"], report["short_field"]["GL"], report["short_field"]["BZ"]):
        short_rows.append([
            row["name"], str(row["n"]), row.get("front", "—"), row.get("cov", "—"),
            (row.get("pressure") or {}).get("phrase", "—"),
        ])
    table_slide("RED ZONE, GOAL LINE, BACKED UP", short_rows, ["Spot", "Snaps", "Front", "Coverage", "Pressure"])

    s = _p_slide(prs)
    _p_text(s, Inches(0.5), Inches(0.3), Inches(12), Inches(0.5), "PREDICTABLE LOOKS", 28, PRIMARY, bold=True, font="Cambria")
    y = Inches(1.1)
    tells = report["tells"][:8]
    if not tells:
        _p_text(s, Inches(0.5), y, Inches(12), Inches(0.5), "No look showed up 6 of 10 times on 8 or more snaps.", 16, P_DGRAY, italic=True)
    for t in tells:
        _p_text(s, Inches(0.6), y, Inches(12), Inches(0.5), t["phrase"], 18, P_BLACK, bold=True)
        y += Inches(0.55)
    _p_text(s, Inches(0.5), Inches(6.9), Inches(12), Inches(0.3),
            "Example wording: 3rd & long (7+): Cover 3, 8 of 10 times.", 11, P_DGRAY, italic=True)

    s = _p_slide(prs, PRIMARY)
    _p_text(s, Inches(0.5), Inches(0.3), Inches(12), Inches(0.5), "CALL SHEET STARTER", 28, ACCENT_ON_PRIMARY, bold=True, font="Cambria")
    y = Inches(1.0)
    for row in report["call_sheet"][:8]:
        line = f"{row['name']}: {row['they_show']}"
        _p_text(s, Inches(0.6), y, Inches(12), Inches(0.55), line[:140], 14, ON_PRIMARY)
        y += Inches(0.55)
    _p_text(s, Inches(0.5), Inches(6.8), Inches(12), Inches(0.4),
            "Fill in your own calls. Film ideas are not proof a play will work for us.", 12, ACCENT_ON_PRIMARY, italic=True)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()
