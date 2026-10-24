"""Regenerate the README images with KDocs MCP's own drawing tools.

    uv run python docs/make_images.py

Page renders need LibreOffice (soffice) and pdftoppm (poppler) on PATH. Every document uses a
placeholder student.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "docs" / "images"
WORK = Path(tempfile.mkdtemp())
os.environ["KDOCS_MCP_HOME"] = str(WORK / "home")

from kdocs_mcp import server  # noqa: E402
from kdocs_mcp.diagrams import render_circuit, render_flowchart  # noqa: E402
from kdocs_mcp.plots import make_plot  # noqa: E402

server.set_profile(name="A B C Student", reg_no="D/ENG/EE/25/0000", intake="42", output_dir=str(WORK / "out"))
BG = (246, 247, 249)


def font(size: int, bold: bool = False):
    for name in (("LiberationSerif-Bold.ttf" if bold else "LiberationSerif-Regular.ttf"), "DejaVuSerif.ttf"):
        for base in ("/usr/share/fonts/truetype/liberation", "/usr/share/fonts/truetype/dejavu", "C:/Windows/Fonts"):
            p = Path(base) / name
            if p.is_file():
                return ImageFont.truetype(str(p), size)
    return ImageFont.load_default()


def card(img: Image.Image, w: int, label: str = "") -> Image.Image:
    img = img.convert("RGB")
    h = int(img.height * w / img.width)
    img = img.resize((w, h), Image.LANCZOS)
    pad, lab_h = 14, (34 if label else 0)
    c = Image.new("RGB", (w + 2 * pad, h + 2 * pad + lab_h), BG)
    sh = Image.new("RGBA", c.size, (0, 0, 0, 0))
    ImageDraw.Draw(sh).rectangle([pad + 4, pad + 5, pad + w + 4, pad + h + 5], fill=(0, 0, 0, 60))
    c.paste(sh.filter(ImageFilter.GaussianBlur(5)), (0, 0), sh.filter(ImageFilter.GaussianBlur(5)))
    c.paste(img, (pad, pad))
    d = ImageDraw.Draw(c)
    d.rectangle([pad, pad, pad + w - 1, pad + h - 1], outline=(205, 205, 205))
    if label:
        f = font(19)
        tw = d.textlength(label, font=f)
        d.text(((c.width - tw) / 2, pad + h + 8), label, fill=(40, 40, 40), font=f)
    return c


def row(images: list[Image.Image], gap: int = 18) -> Image.Image:
    W = sum(i.width for i in images) + gap * (len(images) + 1)
    H = max(i.height for i in images) + 2 * gap
    out = Image.new("RGB", (W, H), BG)
    x = gap
    for i in images:
        out.paste(i, (x, gap + (H - 2 * gap - i.height) // 2))
        x += i.width + gap
    return out


def grid(images: list[Image.Image], cols: int) -> Image.Image:
    rows = [row(images[i : i + cols]) for i in range(0, len(images), cols)]
    W = max(r.width for r in rows)
    out = Image.new("RGB", (W, sum(r.height for r in rows)), BG)
    y = 0
    for r in rows:
        out.paste(r, ((W - r.width) // 2, y))
        y += r.height
    return out


def pages(docx: str, prefix: str) -> list[Path]:
    pdf = server.export_pdf(docx, force=True)["pdf"]
    subprocess.run(["pdftoppm", "-r", "110", "-png", pdf, str(WORK / prefix)], check=True)
    return sorted(WORK.glob(f"{prefix}-*.png"))


def save(img: Image.Image, name: str) -> None:
    img.save(OUT / name, optimize=True)
    print("wrote", OUT / name)


# --------------------------------------------------------------------------- how it works


def architecture() -> None:
    render_flowchart(
        """flowchart LR
          S([You]) -->|chat| AI[Claude / ChatGPT<br>Desktop]
          AI -->|MCP tool calls| M[KDocs MCP<br>server]
          IN[/Brief, notes,<br>data, photos/] --> M
          M --> P[Plan +<br>checklist]
          M --> B[Builder:<br>house style]
          B --> D[/Word .docx<br>+ PDF/]
        """,
        WORK / "arch.png",
    )
    save(card(Image.open(WORK / "arch.png"), 1200), "architecture.png")


def workflow() -> None:
    render_flowchart(
        """flowchart TD
          A([You describe the task]) --> B[Requirements checklist<br>+ defaults to confirm]
          B --> C[All questions asked<br>in one message]
          C --> D[Rough plan]
          D --> E{You approve<br>the plan?}
          E -- No --> D
          E -- Yes --> F[Next step: your input first<br>for ticked sections, then write]
          F --> G{Check-in:<br>happy with it?}
          G -- Change --> F
          G -- Next step --> H[Figures reviewed<br>and approved by you]
          H --> I[Pre-submission check]
          I --> J([Word + PDF])
        """,
        WORK / "flow.png",
    )
    save(card(Image.open(WORK / "flow.png"), 620), "workflow.png")


def live_editing() -> None:
    render_flowchart(
        """flowchart TD
          A([You ask for a change]) --> B{Is the document<br>open in Word?}
          B -- Yes --> C[Build a fresh copy<br>in the background]
          C --> D[Swap only the changed<br>section into Word]
          D --> E[Word renumbers fields<br>and saves]
          E --> F([Your hand edits kept])
          B -- No --> G{Edited by hand<br>since it was built?}
          G -- No --> H([Rebuild the .docx])
          G -- Yes --> I[Ask you first:<br>open in Word, or discard?]
        """,
        WORK / "live.png",
    )
    save(card(Image.open(WORK / "live.png"), 620), "live-editing.png")


# --------------------------------------------------------------------------- galleries


def plots() -> None:
    specs = {
        "Formula: 50 Hz voltage and current": {
            "x_label": "Time (ms)", "y_label": "Amplitude (V, A)",
            "series": [
                {"label": "$v(t)$", "expr": "325*sin(2*pi*50*t/1000)", "var": "t", "range": [0, 40]},
                {"label": "$i(t)$ × 100", "expr": "250*sin(2*pi*50*t/1000 - pi/6)", "var": "t", "range": [0, 40], "style": "--"},
            ],
        },
        "Log axis: RC low-pass response": {
            "x_label": "Frequency (Hz)", "y_label": "Gain (dB)", "xscale": "log",
            "series": [{"label": "$f_c$ = 1 kHz", "expr": "-10*log10(1 + (f/1000)^2)", "var": "f", "range": [10, 100000], "spacing": "log"}],
            "vlines": [{"x": 1000, "label": "−3 dB point"}],
        },
        "Bar chart: iterations to converge": {
            "type": "bar", "categories": ["Gauss–Seidel", "Fast decoupled", "Newton–Raphson"],
            "y_label": "Iterations", "series": [{"y": [38, 9, 3]}],
        },
        "Measured data with a fitted line": {
            "x_label": "Current (mA)", "y_label": "Voltage (V)",
            "series": [
                {"label": "Measured", "type": "scatter", "x": [1, 2, 3, 4, 5, 6], "y": [0.98, 2.05, 2.96, 4.1, 4.95, 6.02]},
                {"label": "$V = IR$, R = 1 kΩ", "expr": "x", "var": "x", "range": [0, 6.5], "style": "--"},
            ],
        },
    }
    imgs = []
    for i, (label, spec) in enumerate(specs.items()):
        path = WORK / f"plot{i}.png"
        make_plot({**spec, "width": 5.2}, path)
        imgs.append(card(Image.open(path), 560, label))
    save(grid(imgs, 2), "gallery-plots.png")


def circuits() -> None:
    items = {
        "RC low-pass filter": [
            {"type": "vsource", "dir": "up", "label": "$V_{in}$", "id": "vs"},
            {"type": "resistor", "dir": "right", "label": "$R$", "value": "1 kΩ"},
            {"type": "dot", "id": "n1"},
            {"type": "capacitor", "dir": "down", "label": "$C$", "value": "160 nF"},
            {"type": "line", "to": "vs.start"},
            {"type": "line", "at": "n1.center", "dir": "right", "len": 0.6, "label": "$V_{out}$", "label_loc": "right"},
            {"type": "ground", "at": "vs.start"},
        ],
        "Inverting amplifier": [
            {"type": "opamp", "id": "op"},
            {"type": "line", "at": "op.in1", "dir": "left", "len": 0.5},
            {"type": "dot", "id": "inv"},
            {"type": "resistor", "dir": "left", "label": "$R_{in}$", "value": "10 kΩ"},
            {"type": "line", "at": "inv.center", "dir": "up", "len": 0.75},
            {"type": "resistor", "dir": "right", "tox": "op.out", "label": "$R_f$", "value": "100 kΩ"},
            {"type": "line", "toy": "op.out", "dir": "down"},
            {"type": "line", "at": "op.in2", "dir": "left", "len": 0.3},
            {"type": "ground"},
            {"type": "line", "at": "op.out", "dir": "right", "len": 0.5, "label": "$V_{out}$", "label_loc": "right"},
        ],
        "LED with series resistor": [
            {"type": "battery", "dir": "up", "label": "5 V", "id": "b"},
            {"type": "switch", "dir": "right", "label": "S1"},
            {"type": "resistor", "dir": "right", "label": "$R_1$", "value": "330 Ω"},
            {"type": "led", "dir": "down", "label": "D1"},
            {"type": "line", "to": "b.start"},
            {"type": "ground", "at": "b.start"},
        ],
        "Logic: NAND followed by NOT": [
            {"type": "nand", "id": "g1", "label": "G1"},
            {"type": "line", "at": "g1.out", "dir": "right", "len": 0.4},
            {"type": "not", "label": "G2"},
        ],
    }
    imgs = []
    for i, (label, els) in enumerate(items.items()):
        path = WORK / f"circ{i}.png"
        render_circuit(els, path)
        imgs.append(card(Image.open(path), 360, label))
    save(grid(imgs, 4), "gallery-circuits.png")


def diagrams() -> None:
    flows = {
        "Flowchart (top-down)": """flowchart TD
            S([Start]) --> I[Initialise I2C]
            I --> A[Try next address]
            A --> Q{Device<br>answers?}
            Q -- No --> A
            Q -- Yes --> L[Write text to LCD]
            L --> E([End])""",
        "Feedback control loop": """flowchart LR
            R[Reference] --> E((Σ))
            E --> C[Controller] --> P[Plant] --> Y[Output]
            P --> H[Sensor]
            H -->|feedback| E""",
    }
    imgs = []
    for i, (label, text) in enumerate(flows.items()):
        path = WORK / f"diag{i}.png"
        render_flowchart(text, path)
        imgs.append(card(Image.open(path), 420 if i == 0 else 760, label))
    save(row(imgs), "gallery-diagrams.png")


# --------------------------------------------------------------------------- document features


def equations() -> None:
    res = server.create_document(
        template="assignment", title="Equations", filename="equations",
        body_markdown=(ROOT / "examples" / "equations.md").read_text(encoding="utf-8"), skip_planning=True,
    )
    page = Image.open(pages(res["docx"], "eq")[1])
    # Stop above the aligned derivation: LibreOffice (used for these renders) cannot draw Word's
    # alignment marks, although Word itself shows them correctly.
    top = page.crop((30, 55, page.width - 30, int(page.height * 0.37)))
    save(card(top, 900), "equations.png")


def tables_and_borders() -> None:
    body = """# Compare the two DAC types.

| Parameter | Binary weighted DAC | R-2R ladder DAC |
|---|---|---|
| Resistor values | $n$ different values | Only $R$ and $2R$ |
| Accuracy | Poor above about 8 bits | Good |
| Cost | Higher for many bits | Lower |
"""
    crops = []
    for style in ("grid", "shaded"):
        res = server.create_document(template="assignment", title="T", filename=f"tab_{style}", body_markdown=body,
                                     table_style=style, skip_planning=True)
        p = Image.open(pages(res["docx"], f"tab{style}")[1])
        crops.append(card(p.crop((50, 55, p.width - 50, 360)), 600,
                          "Default: plain Word table" if style == "grid" else 'Optional: table_style="shaded"'))
    save(row(crops), "tables.png")

    thumbs = []
    for w, st, label in ((0.5, "single", "0.5 pt single (default)"), (1.5, "single", "1.5 pt single"),
                         (3, "double", "3 pt double"), (2.25, "thick-thin", "2.25 pt thick-thin")):
        res = server.create_document(template="assignment", title="Sample", filename=f"b{w}{st}", body_markdown="# Q\n\nAnswer text.\n",
                                     border_width_pt=w, border_style=st, skip_planning=True)
        thumbs.append(card(Image.open(pages(res["docx"], f"b{w}{st}".replace(".", "_"))[0]), 230, label))
    save(row(thumbs), "page-borders.png")


SAMPLE_REFS = [
    {"key": "razavi1995", "type": "book", "authors": ["Behzad Razavi"], "title": "Principles of Data Conversion System Design",
     "publisher": "IEEE Press", "address": "New York, NY, USA", "year": 1995},
    {"key": "sedra2015", "type": "book", "authors": ["Adel S. Sedra", "Kenneth C. Smith"], "title": "Microelectronic Circuits",
     "edition": 7, "publisher": "Oxford Univ. Press", "address": "New York, NY, USA", "year": 2015},
    {"key": "kester2005", "type": "book", "authors": ["Walt Kester"], "title": "The Data Conversion Handbook",
     "publisher": "Newnes", "address": "Burlington, MA, USA", "year": 2005},
]


def sample_pages() -> None:
    refs = SAMPLE_REFS
    res = server.create_document(
        template="assignment", title="Assignment on Digital to Analog Conversion Techniques", filename="sample",
        module="ET2013 – Analog Electronics", submission_date="17/05/2026", references=refs, skip_planning=True,
        body_markdown=(ROOT / "examples" / "full_assignment.md").read_text(encoding="utf-8"),
    )
    imgs = [Image.open(p_) for p_ in pages(res["docx"], "sample")]
    save(row([card(i, 430) for i in imgs[:3]], gap=20), "sample-pages.png")
    for name, img in zip(("cover", "question-1", "question-2", "references"), imgs):
        save(card(img, 620), f"page-{name}.png")
    figs = sorted(Path(res["figures_folder"]).glob("*.png"))
    h = 300
    strip = [Image.open(f).convert("RGB") for f in figs]
    strip = [f.resize((int(f.width * h / f.height), h), Image.LANCZOS) for f in strip]
    save(row(strip, gap=40), "generated-figures.png")


def image_rows() -> None:
    """Three photos-like images imported into the library, renamed, and placed side by side."""
    os.environ["KDOCS_MCP_IMAGES"] = str(WORK / "Downloads" / "KDocs Images")
    raw = WORK / "phone"
    raw.mkdir(exist_ok=True)
    make_plot({"x_label": "Time (ms)", "y_label": "Voltage (V)", "width": 4.2,
               "series": [{"expr": "5*sin(2*pi*t/10)", "var": "t", "range": [0, 20]}]}, raw / "IMG_2041.png")
    make_plot({"x_label": "Time (ms)", "y_label": "Voltage (V)", "width": 4.2,
               "series": [{"expr": "2.5*sin(2*pi*t/10)", "var": "t", "range": [0, 20]}]}, raw / "IMG_2042.png")
    make_plot({"x_label": "Time (ms)", "y_label": "Voltage (V)", "width": 4.2,
               "series": [{"expr": "1.2*sin(2*pi*t/10)", "var": "t", "range": [0, 20]}]}, raw / "IMG_2043.png")
    server.import_images([str(raw)], names=["scope-5v-input", "scope-2v5-stage-1", "scope-1v2-output"], project="lab-4")
    md = """# Observations

The signal was halved at each stage (@fig:stages).

![(a) Input](scope-5v-input.png){#fig:stages caption="Waveform at each stage of the attenuator"} ![(b) Stage 1](scope-2v5-stage-1.png) ![(c) Output](scope-1v2-output.png)
"""
    res = server.create_document(template="assignment", title="Image layout", filename="imgrow", skip_planning=True, body_markdown=md)
    page = Image.open(pages(res["docx"], "imgrow")[1])
    w, h = page.size
    save(card(page.crop((0, int(h * 0.05), w, int(h * 0.42))), 760), "image-rows.png")


def image_workflow() -> None:
    render_flowchart(
        """flowchart TD
          A[/Your images in<br>a Downloads folder/] --> B[Look at each one<br>name + one-line description]
          B --> C{Does it do a job<br>the words cannot?}
          C -- No --> D([Left out,<br>you are told why])
          C -- Yes --> E[Match to the section<br>that talks about it]
          E --> F[Size it:<br>readable, not oversized]
          F --> G[You approve<br>the placement plan]
          G --> H[Placed after the<br>paragraph that introduces it]
          H --> I([Small text<br>under the image])
        """,
        WORK / "imgflow.png",
    )
    save(card(Image.open(WORK / "imgflow.png"), 520), "image-workflow.png")


def image_confirmation() -> None:
    render_flowchart(
        """flowchart TD
          A[Match images to sections] --> B[Group related images<br>into side-by-side rows]
          B --> C[Order each section:<br>text order, then numbered names]
          C --> D[Check size, crowding<br>and likely page gaps]
          D --> E[Preview shown to you:<br>order, positions, sizes]
          E --> F{You agree?}
          F -- Change something --> C
          F -- Yes --> G[Images placed]
          G --> H([Report rebuilt,<br>or updated live in Word])
        """,
        WORK / "imgconfirm.png",
    )
    save(card(Image.open(WORK / "imgconfirm.png"), 520), "image-confirmation.png")


def _nameplate(path: Path) -> Path:
    """A made-up motor nameplate (placeholder data) so the README can show a profile."""
    im = Image.new("RGB", (1500, 1000), (214, 216, 220))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([20, 20, 1480, 980], 30, outline=(90, 90, 90), width=10)
    head, body = font(64, bold=True), font(46)
    d.text((70, 60), "3~ INDUCTION MOTOR", fill=(30, 30, 30), font=head)
    rows = ["TYPE  AB-500   POLES 10", "1120 kW    6600 V    50 Hz", "134 A    594 r/min    S1",
            "INS. CL. F    IP55    PF 0.77", "BEARINGS 6330 / 6334"]
    for k, r in enumerate(rows):
        d.text((70, 200 + k * 140), r, fill=(40, 40, 40), font=body)
    im.save(path)
    return path


def profile_example() -> None:
    os.environ["KDOCS_MCP_IMAGES"] = str(WORK / "Downloads" / "KDocs Images")
    plate = _nameplate(WORK / "plate.jpg")
    motor = _labelled((1600, 1200), (196, 210, 226), "Installed motor\n(photo)", "motor.jpg")
    panel = _labelled((1600, 1200), (226, 214, 198), "Feeder panel\n(photo)", "panel.jpg")
    server.import_images([str(plate), str(motor), str(panel)], names=["cw-motor-nameplate", "bfp-motor", "bfp-feeder-panel"])
    md = """# Industrial Motor Applications

## Main cooling water pump motor (10-pole, 1120 kW)

```profile
label: cw
caption: Main cooling water pump motor
data:
  - Type: three-phase squirrel-cage induction motor
  - Rated output: 1120 kW
  - Supply: 6.6 kV, 50 Hz, 134 A
  - Speed: 594 rpm (10 poles)
  - Duty and insulation: S1, class F, IP55
images:
  - file: cw-motor-nameplate.jpg
    caption: Nameplate
```

As @fig:cw shows, this is a 10-pole machine, so it runs at about 594 rpm with a high torque. That suits a
large, slow cooling water pump, and the plant runs three of them.

## Boiler feed pump motor (2-pole, 2300 kW)

```profile
label: bfp
caption: Boiler feed pump motor and its feeder
data:
  - Rated output: 2300 kW
  - Supply: 6.6 kV, 50 Hz, 228 A
  - Speed: 2975 rpm (2 poles)
images:
  - file: bfp-motor.jpg
    caption: Motor with its air-water cooler
  - file: bfp-feeder-panel.jpg
    caption: Feeder panel
```
"""
    res = server.create_document(template="assignment", title="Profiles", filename="profiles", skip_planning=True, body_markdown=md)
    page = Image.open(pages(res["docx"], "profiles")[1])
    w, h = page.size
    save(card(page.crop((0, int(h * 0.04), w, int(h * 0.93))), 700), "equipment-profile.png")


def review_round() -> None:
    render_flowchart(
        """flowchart TD
          A([You review the PDF]) --> B[Comments per section<br>in chat or on the PDF]
          B --> C[Recorded and held:<br>nothing changes yet]
          C --> D{You say go?}
          D -- Not yet --> B
          D -- Go --> E[All edits proposed<br>together, as a preview]
          E --> F{You agree?}
          F -- Change --> E
          F -- Yes --> G[One rebuild,<br>old file kept as v1, v2...]
          G --> H[Layout check +<br>contact sheet]
          H --> I([Next review round<br>or submit])
        """,
        WORK / "review.png",
    )
    save(card(Image.open(WORK / "review.png"), 520), "review-round.png")


def contact_sheet_example() -> None:
    """The sample assignment as a contact sheet, as layout_check produces it."""
    from kdocs_mcp import layout

    res = server.create_document(
        template="assignment", title="Assignment on Digital to Analog Conversion Techniques", filename="sheet",
        module="ET2013 - Analog Electronics", submission_date="17/05/2026", skip_planning=True, references=SAMPLE_REFS,
        body_markdown=(ROOT / "examples" / "full_assignment.md").read_text(encoding="utf-8"),
    )
    pdf = server.export_pdf(res["docx"], force=True)["pdf"]
    sheet = layout.contact_sheet(Path(pdf), WORK / "sheet.png", cols=5, width_px=260)
    save(card(Image.open(sheet), 1100), "contact-sheet.png")


def photo_fix() -> None:
    """A sideways nameplate photo with lots of background, then rotated and cropped by edit_image."""
    os.environ["KDOCS_MCP_IMAGES"] = str(WORK / "Downloads" / "KDocs Images")
    plate = Image.open(_nameplate(WORK / "plate_src.jpg"))
    canvas = Image.new("RGB", (plate.width + 900, plate.height + 700), (120, 128, 118))
    canvas.paste(plate, (450, 350))
    sideways = canvas.rotate(90, expand=True)
    raw = WORK / "IMG_2087.jpg"
    sideways.save(raw)
    server.import_images([str(raw)], names=["motor-nameplate"])
    fixed = server.edit_image("motor-nameplate.jpg", rotate=90, crop=[18, 20, 18, 20], save_as="motor-nameplate-upright")
    before = card(Image.open(raw), 300, "Before: sideways, mostly background")
    after = card(Image.open(fixed["path"]), 420, "After: upright and cropped")
    save(row([before, after], gap=40), "photo-fix.png")


def brief_format() -> None:
    """The same page in the house style and in a brief's format (A4, 2 cm, Times New Roman 12, single)."""
    md = (ROOT / "examples" / "full_assignment.md").read_text(encoding="utf-8")
    common = dict(template="assignment", title="Assignment on Digital to Analog Conversion Techniques",
                  module="ET2013 - Analog Electronics", submission_date="17/05/2026", skip_planning=True,
                  references=SAMPLE_REFS, body_markdown=md)
    house = server.create_document(filename="house", **common)
    brief = server.create_document(filename="brief", page_size="a4", margins_cm=2, body_font="Times New Roman",
                                   body_size_pt=12, line_spacing=1.0, **common)
    a = Image.open(pages(house["docx"], "house")[1])
    b = Image.open(pages(brief["docx"], "brief")[1])
    save(row([card(a, 400, "House style (Letter, 1.15 spacing)"),
              card(b, 400, "Brief: A4, 2 cm, Times New Roman 12, single")], gap=30), "brief-format.png")


def _labelled(size, colour, text, name):
    im = Image.new("RGB", size, colour)
    d = ImageDraw.Draw(im)
    d.rectangle([6, 6, size[0] - 7, size[1] - 7], outline=(60, 60, 60), width=max(4, size[0] // 200))
    f = font(max(24, size[0] // 18), bold=True)
    for k, line in enumerate(text.split("\n")):
        tw = d.textlength(line, font=f)
        d.text(((size[0] - tw) / 2, size[1] / 2 - f.size + k * f.size * 1.3), line, fill=(40, 40, 40), font=f)
    path = WORK / name
    im.save(path)
    return path


def image_sizing() -> None:
    """Four kinds of image, shown as the report would size them."""
    os.environ["KDOCS_MCP_IMAGES"] = str(WORK / "Downloads" / "KDocs Images")
    files = {
        "photo": _labelled((4000, 3000), (205, 220, 238), "Landscape photo\n4000 x 3000 px", "photo.jpg"),
        "shot": _labelled((1920, 1080), (232, 244, 214), "Screenshot\n1920 x 1080 px", "shot.png"),
        "phone": _labelled((3000, 4000), (250, 224, 205), "Portrait photo\n3000 x 4000 px", "phone.jpg"),
        "tiny": _labelled((300, 200), (250, 214, 228), "Tiny\n300 x 200", "tiny.png"),
    }
    md = "# Results\n\n" + "\n\n".join(
        f"{lead}\n\n![{cap}]({Path(files[k]).name})" for k, lead, cap in (
            ("photo", "A large landscape photo is held back.", "Landscape photo: about 60% of the width"),
            ("shot", "A screenshot is shown wide.", "Screenshot: wide, so its text stays readable"),
            ("phone", "A portrait photo is limited by height.", "Portrait photo: never taller than about half a page"),
            ("tiny", "A tiny image is not blown up.", "Low-resolution image: kept modest and flagged"),
        )
    ) + "\n"
    res = server.create_document(template="assignment", title="Sizing", filename="sizing", skip_planning=True,
                                 body_markdown=md, assets_dir=str(WORK))
    pgs = [Image.open(p_) for p_ in pages(res["docx"], "sizing")][1:]
    save(row([card(i, 380) for i in pgs], gap=20), "image-sizing.png")


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    sample_pages()
    architecture()
    workflow()
    live_editing()
    plots()
    circuits()
    diagrams()
    equations()
    tables_and_borders()
    image_rows()
    image_workflow()
    image_confirmation()
    image_sizing()
    profile_example()
    review_round()
    photo_fix()
    brief_format()
    contact_sheet_example()
    shutil.rmtree(WORK, ignore_errors=True)
