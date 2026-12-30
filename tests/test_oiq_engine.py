"""Calculation tests for Offensive IQ."""
import io

import pandas as pd
import pytest

import oiq_engine as oiq


def _row(**kwargs):
    base = {
        "DN": 1,
        "DIST": 10,
        "HASH": "L",
        "YARD LN": -35,
        "OFF FORM": "2x2",
        "OFF PLAY": "Inside Zone",
        "PLAY TYPE": "Run",
        "PLAY DIR": "L",
        "GN/LS": 4,
        "RESULT": "Rush",
        "DEF FRONT": "4-3 Over",
        "COVERAGE": "Cover 3",
        "BLITZ": "0",
        "QTR": 1,
        "PERSONNEL": "11",
        "MOTION": "",
        "GAP": "A",
        "PASS ZONE": "",
        "PROTECTION": "",
    }
    base.update(kwargs)
    return base


def test_success_formula_matches_existing_rules():
    assert oiq.is_success(1, 10, 4, "OF", -35, False) is True
    assert oiq.is_success(1, 10, 3, "OF", -35, False) is False
    assert oiq.is_success(2, 8, 4, "OF", -35, False) is False
    assert oiq.is_success(2, 8, 5, "OF", -35, False) is True
    assert oiq.is_success(2, 10, 5, "OF", -35, False) is False
    assert oiq.is_success(2, 10, 6, "OF", -35, False) is True
    assert oiq.is_success(2, 5, 3, "OF", -35, False) is True
    assert oiq.is_success(2, 7, 4, "OF", -35, False) is False
    assert oiq.is_success(2, 7, 5, "OF", -35, False) is True
    assert oiq.is_success(3, 5, 5, "OF", -35, False) is True
    assert oiq.is_success(3, 5, 4, "OF", -35, False) is False
    assert oiq.is_success(1, 10, 0, "GL", 4, True) is True
    # Goal line uses yards to the end zone, not the listed distance.
    assert oiq.is_success(3, 8, 4, "GL", 4, False) is True
    assert oiq.is_success(2, 2, 4, "GL", 8, False) is True
    assert oiq.is_success(3, 1, 1, "GL", 5, False) is True
    assert oiq.is_success(2, 10, 2, "GL", 4, False) is False
    assert oiq.is_success(2, 10, 3, "GL", 4, False) is True
    assert oiq.is_success(1, 10, 4, "GL", 8, False) is True


def test_blitz_blank_and_no_tags_mean_no_pressure():
    assert oiq.read_blitz("No") == (False, "No pressure", True)
    assert oiq.read_blitz("No Blitz") == (False, "No pressure", True)
    assert oiq.read_blitz("0") == (False, "No pressure", True)
    assert oiq.read_blitz("") == (False, "No pressure", True)
    assert oiq.read_blitz("None") == (False, "No pressure", True)
    assert oiq.read_blitz("1")[0] is True
    assert oiq.read_blitz("MIKE A")[0] is True
    assert oiq.read_blitz("2")[1] == "2 extra rushers"


def test_yard_line_formats():
    assert oiq.get_zone(-12) == "BZ"
    assert oiq.get_zone("-12") == "BZ"
    assert oiq.get_zone("+35") == "FZ"
    assert oiq.get_zone("OWN 25") == "OF"
    assert oiq.get_zone("OPP 15") == "RZ"
    assert oiq.get_zone("OPP 8") == "GL"
    assert oiq.get_zone("50") == "MF"
    assert oiq.get_zone("midfield") == "MF"
    assert oiq.get_zone("") is None
    assert oiq.get_zone("nope") is None


def test_play_type_aliases_and_skips():
    assert oiq.classify_play_type("Play Action")[0] == "Pass"
    assert oiq.classify_play_type("Screen")[0] == "Pass"
    assert oiq.classify_play_type("PA")[0] == "Pass"
    assert oiq.classify_play_type("RPO")[0] == "RPO"
    assert oiq.classify_play_type("Punt")[0] is None
    assert oiq.classify_play_type("Kickoff")[0] is None


def test_aliases_and_os_prefix_still_work():
    df = pd.DataFrame([{
        "DOWN": 1, "DISTANCE": 10, "YARD LINE": -30, "RUN/PASS": "Pass",
        "GAIN": 12, "FRONT": "4-2-5", "COV": "Cover 3", "PRESSURE": "No",
        "FORMATION": "Trips", "PLAY NAME": "Mesh",
    }])
    mapped, matched, missing = oiq.map_columns(df)
    assert matched["DN"] == "DOWN"
    assert matched["PLAY TYPE"] == "RUN/PASS"
    plays, info = oiq.load_plays(mapped)
    assert len(plays) == 1
    assert plays[0]["front"] == "4-2-5"
    assert plays[0]["blitzed"] is False

    df2 = pd.DataFrame([{"OS DN": 2, "OS DIST": 6, "OS YARD LN": 18, "OS PLAY TYPE": "Run", "OS GN/LS": 3}])
    mapped2, matched2, _ = oiq.map_columns(df2)
    assert "DN" in matched2
    plays2, _ = oiq.load_plays(mapped2)
    assert len(plays2) == 1
    assert plays2[0]["zone"] == "RZ"


def test_skipped_rows_are_counted():
    rows = [
        _row(),
        _row(**{"PLAY TYPE": "Punt", "YARD LN": -40}),
        _row(**{"PLAY TYPE": "Run", "YARD LN": ""}),
        _row(**{"PLAY TYPE": "RPO", "GN/LS": 9}),
        _row(**{"PLAY TYPE": "Play Action", "GN/LS": 11}),
    ]
    plays, info = oiq.load_plays(pd.DataFrame(rows))
    assert info["raw_rows"] == 5
    assert info["loaded"] == 3
    assert info["skipped"] == 2
    assert any("Punt" in k or "not a run or pass" in k for k in info["skip_counts"])
    assert "yard line missing or not readable" in info["skip_counts"]
    assert {p["rp"] for p in plays} == {"Run", "RPO", "Pass"}


def test_pressure_rate_counts_blank_as_no_pressure():
    rows = [
        _row(BLITZ="No"),
        _row(BLITZ="0"),
        _row(BLITZ="MIKE A"),
        _row(BLITZ=""),
        _row(BLITZ=""),
    ]
    plays, _ = oiq.load_plays(pd.DataFrame(rows))
    pr = oiq.pressure_stats(plays, available=True)
    assert pr["pressed"] == 1
    assert pr["n"] == 5
    assert pr["rate_tagged"] == 20
    assert pr["phrase"] == "20% (1 of 5)"
    assert "untagged" not in pr["phrase"]


def test_third_and_long_tell_and_counts():
    rows = []
    for i in range(10):
        rows.append(_row(DN=3, DIST=9, COVERAGE="Cover 3" if i < 8 else "Cover 1", BLITZ="No"))
    plays, _ = oiq.load_plays(pd.DataFrame(rows))
    tells = oiq.predictability(plays)
    phrases = [t["phrase"] for t in tells]
    assert any("3rd & long (7+): Cover 3, 8 of 10 times." == p for p in phrases)


def test_small_sample_does_not_create_a_tell():
    rows = [_row(DN=3, DIST=9, COVERAGE="Cover 3") for _ in range(5)]
    plays, _ = oiq.load_plays(pd.DataFrame(rows))
    assert oiq.predictability(plays) == []


def test_formation_family_does_not_guess_unfamiliar_names():
    assert oiq.formation_family("2x2") == "2x2"
    assert oiq.formation_family("3x1 Trips") == "3x1 / trips"
    assert oiq.formation_family("Empty") == "Empty"
    assert oiq.formation_family("Ace TE") == "Tight end set"
    assert oiq.formation_family("Doubles") is None
    assert oiq.formation_family("I-Form") is None


def test_report_outputs_agree_on_pressure_and_snaps():
    rows = []
    for i in range(12):
        rows.append(_row(BLITZ="No" if i < 9 else "FIRE ZONE", COVERAGE="Cover 3", DN=1, DIST=10))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "Oct 3")
    assert report["overview"]["n"] == 12
    assert report["pressure"]["pressed"] == 3
    assert report["pressure"]["tagged"] == 12
    xlsx = oiq.build_excel(report)
    html = oiq.build_html(report)
    pptx = oiq.build_pptx(report)
    assert xlsx[:2] == b"PK"
    assert "3 of 12" in html
    assert "Lincoln" in html
    assert pptx[:2] == b"PK"

    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(xlsx))
    assert wb.sheetnames[0] == "1. Game Plan Summary"
    summary = wb["1. Game Plan Summary"]
    text = " ".join(str(c.value) for row in summary.iter_rows(max_row=20, max_col=8) for c in row if c.value)
    assert "3 of 12" in text
    assert "77%" not in text


def _output_text(report):
    from openpyxl import load_workbook
    from pptx import Presentation

    chunks = [oiq.build_html(report)]
    wb = load_workbook(io.BytesIO(oiq.build_excel(report)))
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            chunks.extend(str(v) for v in row if v is not None)
    prs = Presentation(io.BytesIO(oiq.build_pptx(report)))
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                chunks.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    chunks.extend(cell.text for cell in row.cells)
    chunks.extend(report.get("takeaways") or [])
    return "\n".join(chunks).lower()


def test_outputs_contain_no_advice_language():
    rows = []
    for i in range(16):
        rows.append(_row(
            DN=3 if i < 8 else 1,
            DIST=2 if i < 8 else 10,
            BLITZ="MIKE A" if i < 8 else "No",
            **{"OFF FORM": "Empty" if i < 8 else "2x2", "OFF PLAY": "Screen", "PLAY TYPE": "Pass", "GN/LS": 16 if i % 4 == 0 else 6},
        ))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "Oct 3")
    text = _output_text(report)
    for phrase in oiq.ADVICE_PHRASES:
        assert phrase not in text, phrase
    assert "your run calls" in text


def test_empty_situation_says_no_snaps():
    rows = [_row(DN=1, DIST=10) for _ in range(8)]
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    short = [s for s in report["situations"] if s["name"] == "1st & short"][0]
    assert short["n"] == 0
    assert short["pressure"]["phrase"] == "No snaps"
    assert "blitz was not tagged" not in short["pressure"]["phrase"].lower()


def test_findings_rank_pressure_away_from_normal():
    rows = []
    # 24 ordinary snaps, pressure on 6
    for i in range(24):
        rows.append(_row(BLITZ="MIKE A" if i < 6 else "No", **{"OFF FORM": "2x2"}))
    # 12 empty snaps, pressure on 9
    for i in range(12):
        rows.append(_row(BLITZ="MIKE A" if i < 9 else "No", **{"OFF FORM": "Empty"}))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    joined = " ".join(report["takeaways"])
    assert "Empty: pressure on 9 of 12" in joined
    assert "overall pressure" in joined.lower()
    assert not any(line.startswith("Base front") for line in report["takeaways"])
    assert not any(line.startswith("Base coverage") for line in report["takeaways"])


def test_success_plays_need_four_calls_and_explosives_are_listed():
    rows = [_row(**{"OFF PLAY": "Mesh", "PLAY TYPE": "Pass", "GN/LS": 18, "PASS ZONE": "3"}) for _ in range(4)]
    rows += [_row(**{"OFF PLAY": "Screen", "PLAY TYPE": "Pass", "GN/LS": 2}) for _ in range(3)]
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    names = [r["name"] for r in report["success_plays"]]
    assert "Mesh" in names
    assert "Screen" not in names
    assert report["success_plays"][0]["n"] >= 4
    assert len(report["explosives"]) == 4
    assert report["explosives"][0]["play"] == "Mesh"
    assert report["shots"]["tagged"] is True
    assert report["shots"]["rows"][0]["zone"] == "3"


def test_versus_pressure_does_not_show_a_100_percent_rate():
    rows = [_row(BLITZ="MIKE A") for _ in range(8)] + [_row(BLITZ="No") for _ in range(8)]
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    row = [r for r in report["call_sheet"] if r["name"] == "Versus pressure"][0]
    assert "100%" not in row["pressure"]
    assert "8 pressure snaps" == row["pressure"]


def test_file_with_no_blitz_tags_does_not_report_zero_percent():
    rows = [_row(BLITZ="") for _ in range(8)]
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    assert report["pressure_ok"] is False
    assert report["pressure_note"] == "No blitzes are tagged in this file"
    html = oiq.build_html(report).lower()
    assert html.count("no blitzes are tagged in this file") == 1
    text = _output_text(report)
    assert "pressure on 0 of" not in text
    assert "0% (0 of 8)" not in html or "big plays" in html
    assert report["pressure"]["phrase"] == "—"
    assert "untagged" not in text
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(oiq.build_excel(report)))
    summary = " ".join(str(v) for row in wb["1. Game Plan Summary"].iter_rows(values_only=True) for v in row if v).lower()
    assert summary.count("no blitzes are tagged in this file") == 1

    bare = pd.DataFrame([{k: v for k, v in _row().items() if k != "BLITZ"} for _ in range(8)])
    report2 = oiq.analyze_dataframe(bare, "Lincoln", "5", "")
    assert report2["pressure_ok"] is False
    assert "No blitzes are tagged in this file" in oiq.build_html(report2)


def test_one_game_with_no_blitz_tags_is_named():
    rows = []
    for i in range(8):
        rows.append(_row(BLITZ="MIKE A" if i < 3 else "", GAME="Central"))
    for _ in range(8):
        rows.append(_row(BLITZ="", GAME="Lincoln"))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Scout", "5", "")
    assert report["pressure_ok"] is True
    assert report["game_notes"] == ["Lincoln: no blitzes are tagged in this game."]
    assert "Lincoln: no blitzes are tagged in this game." in oiq.build_html(report)


def test_pressure_and_coverage_tells_rank_above_goal_line_front():
    rows = []
    for i in range(20):
        rows.append(_row(BLITZ="MIKE A" if i < 4 else "No", **{"YARD LN": -30, "OFF FORM": "2x2"}))
    for i in range(12):
        rows.append(_row(BLITZ="MIKE A" if i < 9 else "No", **{"OFF FORM": "Empty", "YARD LN": -30}))
    for i in range(10):
        rows.append(_row(BLITZ="No", **{"YARD LN": 5, "DEF FRONT": "Goal Line", "OFF FORM": "I-Form"}))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    texts = report["takeaways"]
    empty_i = next(i for i, t in enumerate(texts) if t.startswith("Empty: pressure"))
    goal_lines = [i for i, t in enumerate(texts) if t.startswith("Goal line") and "Goal Line" in t]
    assert not goal_lines or empty_i < goal_lines[0]
    assert texts[0].startswith("Empty: pressure")


def test_shot_plays_are_explosive_passes_not_every_long_yardage_snap():
    rows = [
        _row(**{"PLAY TYPE": "Pass", "GN/LS": 18, "DIST": 10, "YARD LN": -30}),
        _row(**{"PLAY TYPE": "Run", "GN/LS": 4, "DIST": 10, "YARD LN": -30}),
        _row(**{"PLAY TYPE": "Pass", "GN/LS": 8, "DIST": 10, "YARD LN": -30}),
    ]
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    shot = [r for r in report["call_sheet"] if r["name"] == "Big pass plays (15+)"][0]
    assert shot["n"] == 1


def test_findings_drop_the_same_snaps_and_fill_the_next_slot():
    rows = []
    for i in range(51):
        rows.append(_row(
            COVERAGE="Cover 1" if i < 36 else "Cover 3",
            PERSONNEL="12",
            **{"OFF FORM": "Ace TE", "YARD LN": -30},
        ))
    for i in range(20):
        rows.append(_row(COVERAGE="Cover 3", PERSONNEL="11", **{"OFF FORM": "2x2", "YARD LN": -30}))
    report = oiq.analyze_dataframe(pd.DataFrame(rows), "Lincoln", "5", "")
    texts = report["takeaways"]
    ace = [t for t in texts if t.startswith("Ace TE:") and "Cover 1" in t]
    tight = [t for t in texts if t.startswith("Tight end set:") and "Cover 1" in t]
    assert len(ace) + len(tight) == 1


def test_down_distance_pressure_is_not_divided_by_all_plays():
    rows = [_row(DN=1, DIST=10, BLITZ="No") for _ in range(8)]
    rows += [_row(DN=3, DIST=8, BLITZ="MIKE A") for _ in range(4)]
    plays, _ = oiq.load_plays(pd.DataFrame(rows))
    third = [p for p in plays if p["dn"] == 3]
    pr = oiq.pressure_stats(third)
    assert pr["rate_tagged"] == 100
    assert pr["phrase"] == "100% (4 of 4)"
