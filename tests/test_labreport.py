"""Lab reports: experiment cover, full-page screenshots, observation header, stored lab profile, humanize lint,
screenshot consistency and arithmetic checks, and the lab questions added to the plan-first workflow."""

import shutil

import docx
import pytest
from PIL import Image, ImageDraw

from kdocs_mcp import humanize, labreport, observations, server


@pytest.fixture(autouse=True)
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("KDOCS_MCP_HOME", str(tmp_path / "home"))
    monkeypatch.setenv("KDOCS_MCP_REQUIRE_PLAN", "0")
    server.set_profile(name="A B C Student", reg_no="D/ENG/EE/25/0000", output_dir=str(tmp_path / "out"),
                       course="Electrical and Electronics Engineering", stream="EE", group="07",
                       partners=["P. One", "Q.R. Two"])
    return tmp_path


LAB_SHEET = """\
Department of Electrical and Electronic Engineering
Module code and name : EE2283 – Renewable Energy Systems
Name of the lab class : Design of Wind Power Systems
Duration : 3h
Scope of the lab class : By the end of this practical work, a student should be able to:
i. To design a grid-tied wind power system using SAM software.
1 Laboratory Session
1.1 Wind Resource Assessment
Step 1: Choose a site.
1.2 SAM Simulation
1.2.1 Creating the Project in SAM
Step 1: Open SAM.
1.2.2 Estimating Energy Generation
Step 1: Run the simulation.
2 Observations
2.1.1 Characteristics of the Site
Site Location
Average Wind Speed
2.1.2 Energy Generation Results
Annual Energy Production
Capacity Factor
3 Discussion
• Compare on-grid and off-grid wind power systems.
• Discuss the difference between HAWT and VAWT
turbines.
- End of the lab sheet -
"""

REFERENCE = """\
EXPERIMENT NO. : 02
WIND POWER SYSTEMS
NAME OF THE INSTRUCTOR:       RANK & NAME : X.Y. FRIEND

MR A B C PERERA SVC NO.              : D/ENG/EE/25/0008
NAME OF PARTNERS                     COURSE            : EE
1. A. B. GROUP              : 03
2. C. D. DATE OF PERFORMANCE: 28/10/2026
3. E. F. DATE OF SUBMISSION     : 07/12/2026
AIM
APPARATUS
THEORY
PROCEDURE
OBSERVATION SHEET
CALCULATION
DISCUSSION
CONCLUSION
"""


def _shot(path, size=(1200, 900), text="7,062 kWh"):
    im = Image.new("RGB", (size[0] + 200, size[1] + 200), "white")
    d = ImageDraw.Draw(im)
    d.rectangle([100, 100, 100 + size[0], 100 + size[1]], outline="black", width=4)
    d.text((150, 150), text, fill="black")
    im.save(path)
    return path


def _body(shot="results.png", cf="16.1", extra=""):
    return f"""# Aim

- To design a wind power system for a selected site using SAM.

# Apparatus

- Software: SAM

<!-- pagebreak -->

# Theory

## 1. Power in the wind

The power in the wind is $P = \\frac{{1}}{{2}}\\rho A v^{{3}}$.

# Procedure

## Wind resource assessment

- The site was opened in the Global Wind Atlas.

# Observation Sheet

```fields
Date: 28/10/2026
Name: A B C Student
SVC number: D/ENG/EE/25/0000
Stream: EE
Instructor name: Mr A.B.C. Perera
Practical name: Design of Wind Power Systems
```

| Parameter | Value |
|---|---|
| Annual energy production | 7,062 kWh |
| Capacity factor | {cf} % |

Table: Energy results {{#tbl:obs1}}

SAM predicted 7,062 kWh in year 1, with a capacity factor of {cf} % (@fig:res).

![SAM results](%s){{#fig:res width=full}}

# Calculation

## Capacity factor

$$CF = \\frac{{7{{,}}062}}{{5 \\times 8760}} \\times 100\\,\\% = 16.12\\,\\%$$

# Discussion

**1. Compare on-grid and off-grid wind power systems.**

An on-grid system exports its surplus to the grid, while an off-grid system stores it in batteries.{extra}

# Conclusion

- SAM predicted 7,062 kWh per year.
""".replace("%s", shot)


# --------------------------------------------------------------------------- profile and cover


def test_profile_stores_lab_cover_details():
    p = server.get_profile()
    assert p["course"] == "Electrical and Electronics Engineering" and p["group"] == "07"
    assert p["partners"] == ["P. One", "Q.R. Two"] and p["stream"] == "EE"


def test_experiment_cover_and_observation_fields(home):
    res = server.create_document(template="lab_report", title="Design of Wind Power Systems", body_markdown=_body(shot="x.png"),
                                 module="EE2283 – Renewable Energy Systems", cover_style="experiment", experiment_no="2",
                                 instructor="Mr A.B.C. Perera", performance_date="28/10/2026",
                                 submission_date="11/12/2026", filename="cov")
    d = docx.Document(res["docx"])
    texts = [p.text for p in d.paragraphs]
    assert any(t.startswith("EXPERIMENT NO.") and t.endswith(": 02") for t in texts)
    title = next(p for p in d.paragraphs if p.text == "DESIGN OF WIND POWER SYSTEMS")
    assert title.runs[0].underline
    cover = d.tables[0]
    cells = [c.text for row in cover.rows for c in row.cells]
    for want in ("NAME OF THE INSTRUCTOR:", "MR A.B.C. PERERA", "1. P. ONE", "2. Q.R. TWO", ": A B C STUDENT",
                 ": D/ENG/EE/25/0000", ": ELECTRICAL AND ELECTRONICS ENGINEERING", ": 07", ": 28/10/2026", ": 11/12/2026"):
        assert want in cells, want
    assert 'w:val="nil"' in cover._tbl.tblPr.xml  # borderless
    assert "Intake" not in " ".join(texts)  # the experiment cover has no intake line, so none is asked for
    assert not any("missing intake" in w for w in res["warnings"])
    assert "Date\t: 28/10/2026" in texts and "Practical name\t: Design of Wind Power Systems" in texts


def test_full_page_figures_lift_the_half_page_cap(home):
    _shot(home / "tall.png", size=(1000, 1300))
    md = "# Aim\n\n- Test.\n\n# Observation\n\n![A tall screenshot](tall.png){#fig:t width=full}\n\nSee @fig:t.\n"
    kw = dict(template="lab_report", title="T", body_markdown=md, assets_dir=str(home), page_size="a4")
    small = server.create_document(filename="half", **kw)
    big = server.create_document(filename="full", full_page_figures=True, **kw)
    h = lambda r: max(s.height for s in docx.Document(r["docx"]).inline_shapes) / 914400
    assert h(small) <= 5.0 and h(big) > 8.0
    capped = server.create_document(filename="cap", full_page_figures=True,
                                    **{**kw, "body_markdown": md.replace("width=full", "width=full max_height_cm=12")})
    assert abs(h(capped) - 12 / 2.54) < 0.05


# --------------------------------------------------------------------------- humanize lint


def test_humanize_lint_flags_strong_tells_and_passes_plain_prose():
    bad = ("This is not just a turbine, but a statement. It is worth noting that the inverter plays a crucial role "
           "\u2014 always. Overall, the system worked, highlighting its value.")
    r = humanize.lint(bad)
    rules = r["summary"]["by_rule"]
    assert r["summary"]["verdict"] == "rewrite"
    for rule in ("not-x-but-y", "run-up", "dash", "closer", "ing-tail"):
        assert rule in rules, rule
    good = "The turbine produced 7,062 kWh in the first year. The capacity factor was 16.1 %, which is low for a 5 kW machine."
    assert humanize.lint(good)["summary"]["verdict"] == "clean"
    # numbers, maths, code and question lines are not prose
    assert humanize.lint("**1. Compare A and B.**\n\n$$a - b$$\n\n```\nx -- y\n```\n")["summary"]["verdict"] == "clean"


# --------------------------------------------------------------------------- observations


def test_calculation_check_recomputes_equations():
    ok = "$$E = 0.41 \\times 8760 = 3{,}592\\ \\text{kWh}$$\n$$A = \\frac{\\pi \\times 5.50^{2}}{4} = 23.76\\ \\text{m}^2$$"
    assert observations.check_calculations(ok) == []
    stale = "$$CF = \\frac{7{,}860}{5 \\times 8760} \\times 100\\,\\% = 16.1\\,\\%$$"
    issues = observations.check_calculations(stale)
    assert issues and issues[0]["severity"] == "error"
    conv = "$$P = 1344\\ \\text{W} = 1.34\\ \\text{kW}$$\n$$r = 0.7816 = 78.16\\,\\%$$"
    assert observations.check_calculations(conv) == []


def test_fact_check_finds_stale_and_contradicting_values(home):
    facts = [{"name": "Capacity factor", "value": "16.1", "unit": "%", "source": "results.png"},
             {"name": "Annual energy production", "value": "7,062", "unit": "kWh", "source": "results.png"},
             {"name": "Turbine model", "value": "Evance R9000"}]
    good = observations.check(_body(), facts)
    msgs = " ".join(i["message"] for i in good["issues"])
    assert good["summary"]["errors"] == 1 and "Evance R9000" in msgs  # the model is never named
    stale = observations.check(_body(cf="17.9"), facts[:2], superseded=[{"value": "17.9", "unit": "%"}])
    assert stale["summary"]["errors"] >= 1
    assert any("earlier run" in i["message"] for i in stale["issues"])
    assert any(i["severity"] == "warning" and "17.9" in i["message"] for i in stale["issues"])


# --------------------------------------------------------------------------- lab sheet and reference parsing


def test_parse_lab_sheet_and_reference():
    sheet = labreport.parse_lab_sheet(LAB_SHEET)
    assert sheet["module"] == "EE2283 – Renewable Energy Systems"
    assert sheet["title"] == "Design of Wind Power Systems"
    assert [a["number"] for a in sheet["activities"]] == ["1.1", "1.2", "1.2.1", "1.2.2"]
    assert [t["heading"] for t in sheet["observation_tables"]] == ["Characteristics of the Site", "Energy Generation Results"]
    assert sheet["observation_tables"][1]["rows"] == ["Annual Energy Production", "Capacity Factor"]
    assert sheet["questions"] == ["Compare on-grid and off-grid wind power systems.",
                                  "Discuss the difference between HAWT and VAWT turbines."]
    ref = labreport.parse_reference(REFERENCE)
    assert ref["experiment_no"] == "02" and ref["instructor"] == "Mr A.B.C. Perera"
    assert ref["performance_date"] == "28/10/2026" and ref["sections"][0] == "AIM"


# --------------------------------------------------------------------------- lab reports in the plan-first flow


def _call(name, args):
    import json

    import anyio

    res = anyio.run(server.mcp.call_tool, name, args)
    return json.loads(res.content[0].text)


def test_lab_plan_asks_learned_questions_then_hands_out_the_outline(home, monkeypatch):
    monkeypatch.delenv("KDOCS_MCP_REQUIRE_PLAN", raising=False)  # the real, gated behaviour
    (home / "in").mkdir()
    (home / "in" / "sheet.txt").write_text(LAB_SHEET, encoding="utf-8")
    (home / "in" / "ref.txt").write_text(REFERENCE, encoding="utf-8")
    shots = home / "in" / "shots"
    shots.mkdir()
    _shot(shots / "Results.png")
    start = _call("start_assignment", {"request": "Write my wind power lab report", "template": "lab_report",
                                       "brief_path": str(home / "in" / "sheet.txt"),
                                       "reference_report": str(home / "in" / "ref.txt"), "observations": [str(shots)]})
    lab = start["lab"]
    assert lab["details_to_confirm"]["instructor"] == "Mr A.B.C. Perera"
    assert lab["screenshots"][0]["file"] == "results.png"
    ids = [q["id"] for q in lab["questions"]]
    for want in ("reference_details", "submission_date", "profile", "observations_complete", "discussion", "layout"):
        assert want in ids, want
    assert all(q["why"] for q in lab["questions"])
    assert any(q.startswith("From your friend's report") for q in start["open_questions"])
    assert "Weibull" in lab["screenshot_checklist"] and "LAB REPORT" in start["instruction"]
    assert "Cover: standard" in start["checklist"] and "**experiment**" in start["checklist"]
    # nothing is written before the plan is approved
    body = _body()
    assert "No approved plan" in server.create_document(template="lab_report", title="T", body_markdown=body,
                                                        plan_id=start["plan_id"])["error"]
    pid = start["plan_id"]
    server.save_plan(pid, steps=["Read screenshots", "Write", "Check", "Export"],
                     answers={"lab_reference_details": "yes", "experiment_no": "02", "notes": "none"},
                     sections=["Aim", "Theory", "Observation Sheet", "Discussion", "Conclusion"], input_sections=[])
    ok = server.approve_plan(pid, "yes go ahead")
    outline = ok["lab_outline"]
    assert "Instructor name: Mr A.B.C. Perera" in outline and "**1. Compare on-grid and off-grid wind power systems.**" in outline
    assert "Ask before you write" in ok["lab_rules"]
    res = server.create_document(template="lab_report", title="Design of Wind Power Systems", body_markdown=body,
                                 plan_id=pid)
    assert "error" not in res, res
    d = docx.Document(res["docx"])
    assert any(p.text.startswith("EXPERIMENT NO.") and p.text.endswith(": 02") for p in d.paragraphs)
    cells = [c.text for row in d.tables[0].rows for c in row.cells]
    assert "MR A.B.C. PERERA" in cells and "1. P. ONE" in cells
    assert d.sections[0].page_width.cm == pytest.approx(21.0, abs=0.1)  # A4 from the lab defaults


def test_check_document_reports_ai_tells_and_wrong_arithmetic(home):
    md = _body() + "\n$$E = 0.41 \\times 8760 = 4{,}000\\ \\text{kWh}$$\n\nIt is worth noting that this worked.\n"
    res = server.create_document(template="lab_report", title="T", body_markdown=md.replace("results.png", "x.png"), filename="chk")
    rep = server.check_document(res["docx"])
    msgs = " ".join(i["message"] for i in rep["issues"])
    assert "Sounds AI-written (run-up)" in msgs and "works out to 3591.6" in msgs
    assert rep["summary"]["ready_to_submit"] is False


def test_plain_lab_report_without_lab_files_keeps_the_old_checklist(home):
    start = _call("start_assignment", {"request": "Lab 4 report", "template": "lab_report"})
    assert "lab" not in start and "Title of the assignment" in " ".join(start["open_questions"])
