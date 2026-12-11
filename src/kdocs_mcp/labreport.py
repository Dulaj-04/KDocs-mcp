"""Lab reports inside the plan-first workflow: what start_assignment learns from a lab sheet, a friend's
finished report and the student's screenshots, the questions it adds to the checklist because of that, and
the outline handed over once the plan is approved.

- parse_lab_sheet: module, title, aim, activities, observation tables, discussion questions, and the steps
  where the student chose or estimated something.
- parse_reference: experiment no., instructor, dates and section order of the friend's report.
- collect_observations: copy screenshots (and rendered, trimmed PDF pages) into the report's assets folder.
- clarifying_questions: questions to ask before writing, each tied to a lesson from the Solar PV and Wind Power
  reports, with a proposed answer.
- skeleton: the report outline in the student's layout with the confirmed details filled in.

LAB_RULES and SCREENSHOT_CHECKLIST are the lessons themselves (docs/lab-report-learnings.md).
"""

from __future__ import annotations

import datetime as dt
import json
import re
import shutil
from pathlib import Path

from . import ingest
from .profile import Profile

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
TODO = "[TBD]"  # check_document flags it, so nothing unfinished can be submitted

LAB_RULES = """\
# Writing a KDU lab report from a lab sheet, a reference report and screenshots

Source roles
- Lab sheet: the task. Its procedure steps, observation tables and discussion questions decide the content.
  Answer every discussion question, written out in full in bold, in the order of the lab sheet.
- Reference report (a friend's finished report): structure and layout only, plus the instructor's name, the
  experiment number and the date of performance once the student confirms them. Never copy its wording, data,
  figures or results. Write fresh text from the student's own data.
- Student profile: name, SVC no., course, group and partners come from get_profile. Confirm, don't re-ask.
- Submission date: the day the report is delivered (today) unless the student gives another.
- Ask before you write. Everything the checklist questions settle (cover details, missing values, choices and
  estimates, mismatches between screenshots) is answered by the student first, in one round of questions.
- Observations (screenshots, exported PDFs): the only source of results. Every number in the Observation
  Sheet, Calculation, Discussion and Conclusion must come from them or be worked out from them.

Reading the screenshots
- Open and read every screenshot yourself before writing. Record each value you read as a fact
  {name, value, unit, source}; check_observations uses the list before export.
- Read values off graphs with care (the gridlines, not the nearest label) and say "about" for read-off values.
  State a range ("about 13 to 14 m/s") when the curve does not pin one value.
- If the student re-runs a simulation, every value from the old run is superseded: list the old values in
  superseded_values so nothing stale survives.
- Cross-check values that depend on each other. For example a Weibull k and mean speed imply a power
  density that should match the wind atlas; percentage losses applied in series combine as
  1 - (1-a)(1-b)..., not a + b + ...; a capacity factor must equal E / (P_rated x 8760).
- Missing data is asked for, never invented. If the student cannot give it, keep [TBD] (check_document
  will not pass it) or use an assumption the student agreed to.
  A sensible assumption (a house load, a site elevation) must be named as an assumption in the text and in
  the reply to the student.

Layout (the KDU experiment layout the student prefers, as in the reference report)
- Cover: experiment no. top right, the title in large underlined capitals, then a borderless table with the
  instructor and partners on the left and rank & name, SVC no., course, group and both dates on the right.
  cover_style "experiment" does this from the profile and the confirmed details; no build script is needed.
- Aim (bullets) and Apparatus (hardware and software) on the first body page.
- Theory in numbered parts (## 1. ..., ## 2. ...), each with its equations as display maths.
- Procedure under ## sub-headings that follow the lab sheet's activities, as past-tense bullet points.
- Observation Sheet: the ```fields header (filled in), then the lab sheet's tables as | Parameter | Value |
  with the unit written in the value ("7,062 kWh", "5.50 m"), then the screenshots, each on its own page
  at full width (width=full), with one or two sentences saying what it shows and the numbers read from it.
  Crop away software headers, footers and empty space before placing a screenshot (edit_image).
- Calculation: one ## sub-heading per result, each a display equation with the numbers substituted and the
  result with its unit. Keep enough digits that the arithmetic checks out.
- Discussion: each question in bold (**1. question text**), then the answer. Use a comparison table where the
  question asks to compare. Bring in the student's own numbers.
- Conclusion: bullet points with the main numbers.
- Put <!-- pagebreak --> before Theory, Procedure, Observation Sheet, Calculation, Discussion and Conclusion.

Voice
- Neutral, first-hand, past tense passive: "The site was opened in the Global Wind Atlas", "SAM predicted".
- No "the screenshot shows" or "the notes say": describe the subject and cite the figure (@fig:x).
- Finish with the humanize pass (get_humanizer_guide); check_document then reports any strong tell left.

Before the PDF
- check_observations with every value read from the screenshots (and any superseded values from earlier runs),
  check_document, check_similarity against the reference report, layout_check (look at the contact sheet).
- In the reply, name the details taken from the reference report, every assumption, and anything still missing.
"""


# --------------------------------------------------------------------------- reading the lab sheet

_FIELD = r"\s*[:\-–]\s*"


def _grab(text: str, label: str) -> str:
    m = re.search(rf"{label}{_FIELD}(.+)", text, re.I)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def _clean_dash(s: str) -> str:
    return re.sub(r"\s*[–—]\s*", " – ", s).strip()


def parse_lab_sheet(text: str) -> dict:
    """Module, title, aim, activities (procedure headings), observation tables and discussion questions."""
    out: dict = {"module": "", "title": "", "aim": [], "activities": [], "observation_tables": [],
                 "observation_fields": [], "questions": [], "choice_steps": []}
    out["module"] = _clean_dash(_grab(text, r"Module code and name"))
    out["title"] = _grab(text, r"Name of the lab class") or _grab(text, r"(?:Title|Practical|Experiment)\s*(?:name)?")
    scope = re.search(r"Scope of the lab class\s*:?(.*?)(?:\n\s*\d+\s+Laboratory|\n\s*1\.1\b)", text, re.I | re.S)
    if scope:
        body = re.sub(r"By the end of this practical work, a student should be able to:?", "", scope.group(1), flags=re.I)
        items = re.split(r"\n\s*(?:[ivx]+\.|•|-)\s+", "\n" + body.strip())
        out["aim"] = [re.sub(r"\s+", " ", re.sub(r"\s+-\s*", "-", i)).strip().rstrip(".") for i in items if i.strip()]

    lines = [ln.strip() for ln in text.splitlines()]
    page_noise = re.compile(r"^(revised on|page \d+ of \d+)", re.I)
    lines = [ln for ln in lines if ln and not page_noise.match(ln)]

    # Activities: "1.1 Wind Resource Assessment", "1.2.1 Creating the Project in SAM", "1.1 Activity 01: Site ..."
    for ln in lines:
        m = re.match(r"^(\d+\.\d+(?:\.\d+)?)\s+([A-Z][^.]{3,90})$", ln)
        if m and not re.match(r"^\d+(\.\d+)*\s+(Observations?|Discussion)", ln, re.I):
            head = re.sub(r"^Activity\s*\d+\s*:\s*", "", m.group(2)).strip().rstrip(":")
            out["activities"].append({"number": m.group(1), "heading": _clean_dash(head)})

    # Steps where the student chose, estimated or assumed something: the report needs their answer, not a guess.
    for m in re.finditer(r"Step\s*\d+\s*:\s*(.+?)(?=\n\s*Step\s*\d+\s*:|\n\s*\d+(?:\.\d+)+\s|\n\s*\d+\s+[A-Z]|\Z)", text, re.S):
        step = re.sub(r"\s+", " ", re.sub(r"Revised on\s*:?.*?(?:Page \d+ of \d+|$)", " ", m.group(1), flags=re.I | re.S)).strip()
        if re.search(r"\b(?:choose|select a suitable|select a|estimate|assum\w*|your hometown|if your instructor assigns)\b",
                     step, re.I) and not re.match(r"(?:record|cross-check|open|generate|save|run)\b", step, re.I):
            out["choice_steps"].append(step[:300])
    if out["activities"]:
        top = out["activities"][0]["number"].split(".")[0]
        out["activities"] = [a for a in out["activities"] if a["number"].split(".")[0] == top]
    # Observation part: everything after "Observations" / "OBSERVATION SHEET" up to the discussion
    start = next((i for i, ln in enumerate(lines) if re.match(r"^(\d+\s+)?observations?(\s+sheet)?$", ln, re.I)), None)
    disc = next((i for i, ln in enumerate(lines) if re.match(r"^(\d+\s+)?(report and )?discussion(\s+points)?\s*:?$", ln, re.I)), None)
    if start is not None:
        end = disc if disc is not None and disc > start else len(lines)
        end = next((i for i in range(start + 1, end) if re.match(r"^-?\s*end of the lab sheet", lines[i], re.I)), end)
        table = None
        seg = lines[start + 1:end]
        for k, ln in enumerate(seg):
            nxt = seg[k + 1] if k + 1 < len(seg) else ""
            if re.match(r"^(parameter\s+value(\s+units?)?)$", ln, re.I):
                continue
            fm = re.match(r"^(Name of the Practical|Name of the Student|Registration Number|SVC (?:no|number)\.?|Stream|"
                          r"Instructor(?:/Lecturer)? Name|Date)\s*:?\s*$", ln, re.I)
            if fm:
                out["observation_fields"].append(fm.group(1))
                continue
            hm = re.match(r"^(\d+(?:\.\d+)+\s+)?([A-Z][^:]{2,70})$", ln)
            is_head = bool(hm) and len(ln.split()) <= 9 and (bool(hm.group(1)) or re.match(r"^parameter\s+value", nxt, re.I))
            if is_head:
                hm = re.match(r"^(?:\d+(?:\.\d+)+\s+)?(.*)$", ln)
                table = {"heading": hm.group(1).strip(), "rows": []}
                out["observation_tables"].append(table)
                continue
            if table is not None:
                row = re.sub(r"\s{2,}.*$", "", ln).strip()
                if table["rows"] and (row[:1].islower() or row.startswith("(")):
                    table["rows"][-1] += " " + row  # a parameter name wrapped onto the next line
                elif row:
                    table["rows"].append(row)
    # Discussion questions: bullets (or numbered lines) after the discussion heading
    if disc is not None:
        q: list[str] = []
        for ln in lines[disc + 1:]:
            if re.match(r"^-?\s*end of the lab sheet", ln, re.I) or re.match(r"^observation sheet$", ln, re.I):
                break
            m = re.match(r"^(?:[•·\-*]|\d+[.)]|[a-h][.)])\s*(.+)$", ln)
            if m:
                q.append(m.group(1).strip())
            elif q:
                q[-1] += " " + ln
        out["questions"] = [re.sub(r"\s+", " ", re.sub(r"(\w) -(\w)", r"\1-\2", x)).strip() for x in q]
    if not out["questions"]:
        out["questions"] = [qq["text"] for qq in ingest.parse_brief(text).questions]
    return out


# --------------------------------------------------------------------------- reading the reference report

def _initials(name: str) -> str:
    """'MR A B C PERERA' -> 'Mr A.B.C. Perera'."""
    words = name.split()
    title = ""
    if words and words[0].rstrip(".").upper() in ("MR", "MRS", "MS", "DR", "PROF", "ENG", "LT", "CAPT", "MAJ"):
        title, words = words[0].rstrip(".").title(), words[1:]
    inits, rest = [], []
    for w in words:
        if not rest and (re.fullmatch(r"[A-Z]\.?", w) or re.fullmatch(r"(?:[A-Z]\.){2,}", w)):
            inits += [c for c in w if c.isalpha()]
        else:
            rest.append(w.title() if w.isupper() else w)
    out = ("".join(f"{c}." for c in inits) + " " + " ".join(rest)).strip()
    return f"{title} {out}".strip()


def parse_reference(text: str) -> dict:
    """Experiment no., instructor and dates from a finished report's cover, and its main section order."""
    out = {"experiment_no": "", "instructor": "", "performance_date": "", "submission_date": "", "sections": []}
    m = re.search(r"EXPERIMENT\s*NO\.?\s*:?\s*(\d{1,2})", text, re.I)
    if m:
        out["experiment_no"] = m.group(1).zfill(2)
    m = re.search(r"NAME OF THE INSTRUCTOR\s*:?[^\n]*\n\s*\n?\s*([^\n]+)", text, re.I)
    if m:
        raw = re.split(r"\s{2,}|\bSVC\b|\bRANK\b|:", m.group(1))[0].strip()
        if raw and not re.match(r"RANK|NAME", raw, re.I):
            out["instructor"] = _initials(raw)
    for key, label in (("performance_date", "DATE OF PERFORMANCE"), ("submission_date", "DATE OF SUBMISSION")):
        m = re.search(label + r"\s*:?\s*(\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4})", text, re.I)
        if m:
            out[key] = m.group(1).replace(".", "/").replace("-", "/")
    known = ("aim", "objective", "apparatus", "equipment", "theory", "introduction", "procedure", "methodology",
             "observation", "result", "calculation", "discussion", "conclusion", "reference")
    seen = []
    for ln in text.splitlines():
        s = ln.strip().rstrip(":")
        if 2 < len(s) < 40 and any(s.lower().startswith(k) for k in known) and s.lower() not in [x.lower() for x in seen]:
            if len(s.split()) <= 4:
                seen.append(s)
    out["sections"] = seen
    return out


# --------------------------------------------------------------------------- observations

def _trim(path: Path, pad: int = 12) -> None:
    from PIL import Image, ImageChops

    with Image.open(path) as im:
        rgb = im.convert("RGB")
        bg = Image.new("RGB", rgb.size, (255, 255, 255))
        diff = ImageChops.difference(rgb, bg).convert("L").point(lambda v: 255 if v > 18 else 0)
        box = diff.getbbox()
        if box and (box[2] - box[0]) * (box[3] - box[1]) < rgb.size[0] * rgb.size[1] * 0.97:
            l, t, r, b = box
            rgb.crop((max(0, l - pad), max(0, t - pad), min(rgb.size[0], r + pad), min(rgb.size[1], b + pad))).save(path)


def _slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")[:50] or "image"


def collect_observations(sources: list[str], assets: Path) -> tuple[list[dict], list[str]]:
    """Copy images (and the pages of PDFs, rendered at 200 dpi and trimmed) into the assets folder."""
    from PIL import Image

    assets.mkdir(parents=True, exist_ok=True)
    files: list[Path] = []
    notes: list[str] = []
    for s in sources or []:
        p = Path(s).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.suffix.lower() in IMAGE_EXT | {".pdf"})
        elif p.is_file():
            files.append(p)
        else:
            notes.append(f"Not found: {s}")
    out: list[dict] = []
    used: set[str] = {f.name for f in assets.iterdir()} if assets.is_dir() else set()

    def unique(stem: str, ext: str) -> Path:
        name, k = f"{stem}{ext}", 2
        while name in used:
            name, k = f"{stem}-{k}{ext}", k + 1
        used.add(name)
        return assets / name

    for f in files:
        ext = f.suffix.lower()
        if ext == ".pdf":
            import fitz  # pymupdf

            with fitz.open(str(f)) as pdf:
                for i, page in enumerate(pdf, 1):
                    target = unique(f"{_slug(f.stem)}-p{i}", ".png")
                    page.get_pixmap(dpi=200).save(str(target))
                    _trim(target)
                    out.append({"file": target.name, "from": f"{f.name} page {i}"})
        elif ext in IMAGE_EXT:
            target = unique(_slug(f.stem), ext if ext != ".jpeg" else ".jpg")
            if f.resolve() != target.resolve():
                shutil.copy2(f, target)
            out.append({"file": target.name, "from": f.name})
    for o in out:
        try:
            with Image.open(assets / o["file"]) as im:
                o["width_px"], o["height_px"] = im.size
        except Exception:
            pass
    return out, notes


# --------------------------------------------------------------------------- skeleton

def skeleton(lab: dict, profile: Profile) -> str:
    """The report in the student's preferred layout, with the known details filled in and [TBD] where the
    AI has to write or read a value."""
    d, sheet = lab.get("details") or {}, lab.get("sheet") or {}
    title = d.get("title") or sheet.get("title") or "Lab report"
    aim = sheet.get("aim") or []
    acts = sheet.get("activities") or []
    md: list[str] = ["# Aim", ""]
    md += [f"- {a[0].upper() + a[1:]}." for a in aim] or [f"- {TODO}"]
    md += ["", "# Apparatus", "", f"- Hardware: {TODO}", f"- Software: {TODO}", "", "<!-- pagebreak -->", "",
           "# Theory", "", f"## 1. {TODO}", "", TODO, "", "<!-- pagebreak -->", "", "# Procedure", ""]
    tops = [a for a in acts if a["number"].count(".") == 1] or acts
    subs = {a["number"]: [b for b in acts if b["number"].startswith(a["number"] + ".")] for a in tops}
    for a in tops:
        md += [f"## {a['heading']}", ""]
        for b in subs.get(a["number"], []):
            md += [f"- {b['heading']}: {TODO}"]
        if not subs.get(a["number"]):
            md += [f"- {TODO}"]
        md += [""]
    if not tops:
        md += [f"## {TODO}", "", f"- {TODO}", ""]
    md += ["<!-- pagebreak -->", "", "# Observation Sheet", "", "```fields"]
    md += [f"Date: {d.get('performance_date') or TODO}", f"Name: {profile.name or TODO}",
           f"SVC number: {profile.reg_no or TODO}", f"Stream: {profile.stream or TODO}",
           f"Instructor name: {d.get('instructor') or TODO}", f"Practical name: {title}", "```", ""]
    for i, t in enumerate(sheet.get("observation_tables") or [], 1):
        md += ["| Parameter | Value |", "|---|---|"] + [f"| {r} | {TODO} |" for r in t["rows"]]
        md += ["", f"Table: {t['heading']} {{#tbl:obs{i}}}", ""]
    if not sheet.get("observation_tables"):
        md += ["| Parameter | Value |", "|---|---|", f"| {TODO} | {TODO} |", "", "Table: Observations {#tbl:obs}", ""]
    for o in lab.get("observations") or []:
        md += ["<!-- pagebreak -->", "", f"{TODO} (what this screenshot shows and the values read from it, citing @fig:{_slug(Path(o['file']).stem)})", "",
               f"![{TODO}]({o['file']}){{#fig:{_slug(Path(o['file']).stem)} width=full}}", ""]
    md += ["<!-- pagebreak -->", "", "# Calculation", "", f"## {TODO}", "", f"$$ {TODO} $$", "",
           "<!-- pagebreak -->", "", "# Discussion", ""]
    for i, q in enumerate(sheet.get("questions") or [], 1):
        q = q.rstrip()
        md += [f"**{i}. {q if q.endswith(('?', '.')) else q + '.'}**", "", TODO, ""]
    if not sheet.get("questions"):
        md += [f"**1. {TODO}**", "", TODO, ""]
    md += ["<!-- pagebreak -->", "", "# Conclusion", "", f"- {TODO}", "", "# References", ""]
    return "\n".join(md)


# --------------------------------------------------------------------------- questions before writing

def clarifying_questions(lab: dict, profile: Profile, notes: list[str]) -> list[dict]:
    """The questions to put to the student before anything is written. Each comes from a lesson of the
    Solar PV and Wind Power reports (why) and carries a proposed answer, so the student can reply 'yes' to most."""
    qs: list[dict] = []
    d, sheet, obs = lab.get("details") or {}, lab.get("sheet") or {}, lab.get("observations") or []

    def ask(qid: str, question: str, why: str, proposed: str = "") -> None:
        qs.append({"id": qid, "question": question, "why": why, "proposed": proposed})

    if lab.get("reference_report"):
        bits = [f"{k}: {v}" for k, v in (("instructor", d.get("instructor")), ("experiment no.", d.get("experiment_no")),
                                         ("date of performance", d.get("performance_date"))) if v]
        ask("reference_details",
            "From your friend's report I would take only " + (", ".join(bits) or "nothing (none of these were found)")
            + ". Should I use these on your cover and observation sheet?",
            "The friend's report is used for layout, instructor and dates only, and only when you say so (solar report).",
            "Yes, use them.")
    for key, label in (("instructor", "the instructor's name"), ("experiment_no", "the experiment number"),
                       ("performance_date", "the date you did the practical")):
        if not d.get(key):
            ask(key, f"What is {label}?", "It goes on the cover; it was not in the lab sheet or the reference report.")
    ask("submission_date", f"Is the submission date {d.get('submission_date')}?",
        "The submission date is the day the report is handed in unless you say otherwise (wind report).", "Yes.")
    missing = [lbl for f, lbl in (("name", "name"), ("reg_no", "SVC number"), ("course", "course"), ("group", "group"),
                                   ("stream", "stream"), ("partners", "lab partners")) if not getattr(profile, f)]
    if missing:
        ask("profile", "I don't have your " + ", ".join(missing) + " yet. What are they? (I'll save them for next time.)",
            "Cover details are stored once in your profile (solar report).")
    else:
        ask("profile", f"Same cover details as last time: group {profile.group}, partners "
            + ", ".join(profile.partners) + "?", "Partners and group can change between practicals.", "Yes.")
    if not obs:
        ask("observations", "Please send your observations: the screenshots or exported PDF from the software, and any "
            "readings you wrote down.", "Every result in the report must come from your own data (both reports).")
    else:
        ask("observations_complete", "I have " + str(len(obs)) + " screenshot(s). The lab sheet asks for: "
            + "; ".join(f"{t['heading']} ({', '.join(t['rows'])})" for t in sheet.get("observation_tables") or [])
            + ". Is anything missing, or did you note any of these values outside the screenshots?",
            "A missing value is asked for, never invented (the wind report first went out with a borrowed site).",
            "I'll list any value I can't find in the screenshots after reading them.")
    steps = sheet.get("choice_steps") or []
    if steps:
        listed = " ".join(f"({chr(97 + i)}) {st}" for i, st in enumerate(steps[:6]))
        ask("choices", f"The lab sheet leaves these choices or estimates to you: {listed} What did you use for each? "
            "For any you didn't note, should I make a reasonable assumption and say so in the report?",
            "Choices and estimates are yours; an assumption must be named as one (the off-grid house load, wind report).",
            "Use what the screenshots show; assume the rest and mark it as an assumption.")
    if sheet.get("questions"):
        ask("discussion", f"The lab sheet has {len(sheet['questions'])} discussion questions. Did your instructor add, drop "
            "or reword any, or set a word or page limit?", "Every question is answered in order, written out in bold (solar report).",
            "No changes, no limit.")
    ask("layout", "Same layout as your last reports (experiment cover, Observation Sheet with each screenshot on its own "
        "page at full width, questions in bold, bullet conclusion)?", "Your review comments on the solar report set this layout.", "Yes.")
    for n in notes:
        ask(f"file_{len(qs)}", f"{n}. Can you send it again?", "A file could not be read.")
    return qs


SCREENSHOT_CHECKLIST = """After reading the screenshots, and BEFORE writing, add your own questions to the list (save_lab_answers
extra_questions) for anything that would otherwise be a guess:
- a value the lab sheet asks for that no screenshot shows (site elevation, roof size, coordinates...);
- a value you can only read roughly off a graph (rated speed, a rose sector): say what you read and ask;
- inputs that disagree with each other: e.g. the Weibull k and mean speed in SAM should give the Wind Atlas
  power density (k = 2 gave 108 W/m2 against 84 W/m2; k = 2.7 matched); string sizing against the inverter
  limits; a PNom ratio outside the range the lab sheet gives;
- software defaults the student may not have meant to keep (losses, availability, k = 2);
- screenshots from more than one run (old and new results), and which one is final;
- totals that depend on method (losses applied in series give 12.1 %, not the 12.7 % sum).
"""


# --------------------------------------------------------------------------- leftovers

def leftovers(markdown: str) -> list[str]:
    """Unfinished parts of the outline still in the body."""
    out = []
    for n, line in enumerate(markdown.splitlines(), 1):
        if TODO in line or re.search(r"\[(?:insert|add|todo|tbd|placeholder)[^\]]*\]", line, re.I):
            out.append(f"line {n}: {line.strip()[:90]}")
    return out
