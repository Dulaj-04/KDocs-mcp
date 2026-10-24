"""Features that came out of building a full visit report: page setup from the brief, file metadata,
versions, layout fixes, photo fixes, review rounds, course scope and reference formatting."""

import shutil
import zipfile
from pathlib import Path

import docx
import pytest
from PIL import Image

from kdocs_mcp import images as lib
from kdocs_mcp import server
from kdocs_mcp.references import format_ieee, to_plain


@pytest.fixture(autouse=True)
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("KDOCS_MCP_HOME", str(tmp_path / "home"))
    monkeypatch.setenv("KDOCS_MCP_REQUIRE_PLAN", "0")
    monkeypatch.setenv("KDOCS_MCP_IMAGES", str(tmp_path / "Downloads" / "KDocs Images"))
    server.set_profile(name="A B C Student", reg_no="D/ENG/EE/25/0000", intake="42", output_dir=str(tmp_path / "out"))
    return tmp_path


BODY = "# Introduction\n\nThe visit was made in October.\n\n# Results\n\nThe gain was 10.\n\n## Detail\n\nMore.\n"


def _xml(path, part="word/document.xml") -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(part).decode()


# --------------------------------------------------------------------------- page setup and metadata


def test_brief_page_setup_fonts_spacing_and_toc_depth(home):
    res = server.create_document(template="ca_report", title="Visit", body_markdown=BODY, filename="a4", toc=True,
                                 page_size="a4", margins_cm=2, body_font="Times New Roman", body_size_pt=12,
                                 line_spacing=1.0, toc_depth=1)
    d = docx.Document(res["docx"])
    sec = d.sections[-1]
    assert abs(sec.page_width.cm - 21.0) < 0.1 and abs(sec.page_height.cm - 29.7) < 0.1
    assert abs(sec.left_margin.cm - 2.0) < 0.02 and abs(sec.top_margin.cm - 2.0) < 0.02
    normal = d.styles["Normal"]
    assert normal.font.name == "Times New Roman" and normal.font.size.pt == 12
    assert normal.paragraph_format.line_spacing == 1.0
    assert d.styles["Heading 1"].element.xpath(".//w:rFonts")[0].get(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii") == "Times New Roman"
    assert 'TOC \\o "1-1"' in _xml(res["docx"])


def test_profile_document_defaults_apply_to_new_documents(home):
    assert "error" in server.set_profile(document_defaults={"paper": "a4"})
    server.set_profile(document_defaults={"page_size": "a4", "margins_cm": 2})
    res = server.create_document(template="ca_report", title="T", body_markdown=BODY, filename="dflt")
    sec = docx.Document(res["docx"]).sections[-1]
    assert abs(sec.page_width.cm - 21.0) < 0.1 and abs(sec.left_margin.cm - 2.0) < 0.02


def test_author_is_the_student(home):
    res = server.create_document(template="ca_report", title="Visit Report", body_markdown=BODY, filename="meta",
                                 module="EE2263 - Motors")
    cp = docx.Document(res["docx"]).core_properties
    assert cp.author == "A B C Student" and cp.last_modified_by == "A B C Student"
    assert cp.title == "Visit Report" and cp.revision == 1 and not cp.comments


def test_previous_versions_are_kept(home):
    res = server.create_document(template="ca_report", title="T", body_markdown=BODY, filename="ver")
    out = server.update_section(res["docx"], "Results", "The gain was 12.")
    assert out.get("previous_version", "").endswith("ver_v1.docx")
    out = server.update_section(res["docx"], "Results", "The gain was 13.")
    assert out["previous_version"].endswith("ver_v2.docx")
    old = docx.Document(out["previous_version"])
    assert "The gain was 12." in "\n".join(p.text for p in old.paragraphs)
    server.update_document_settings(res["docx"], keep_versions=False)
    assert "previous_version" not in server.update_section(res["docx"], "Results", "The gain was 14.")


# --------------------------------------------------------------------------- layout


def _photo(path: Path, size=(1200, 1600), colour="white") -> Path:
    Image.new("RGB", size, colour).save(path)
    return path


def test_text_before_an_image_is_not_tied_to_it_and_tables_stay_whole(home):
    _photo(home / "pic.png", (1200, 800))
    table = "| A | B |\n|---|---|\n" + "".join(f"| {i} | x |\n" for i in range(6))
    md = f"# R\n\nIntro sentence.\n\n![A picture](pic.png)\n\nText.\n\n{table}"
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="kwn", assets_dir=str(home))
    d = docx.Document(res["docx"])
    intro = next(p for p in d.paragraphs if p.text == "Intro sentence.")
    assert not intro.paragraph_format.keep_with_next
    t = d.tables[-1]
    assert all(r._tr.trPr is not None and r._tr.trPr.xpath("./w:cantSplit") for r in t.rows)
    assert all(p.paragraph_format.keep_with_next for r in t.rows[:-1] for c in r.cells for p in c.paragraphs)


def test_portrait_photos_are_about_8cm_tall_by_default():
    w, _ = lib.fit_size(3000, 4000, ".jpg", 6.7)
    assert w * 4000 / 3000 * 2.54 <= 8.1


def test_rotate_crop_height_and_scale_on_an_image(home):
    _photo(home / "plate.jpg", (1600, 1000))
    md = ('# R\n\nText.\n\n![Nameplate](plate.jpg){rotate=90 crop="10,10,10,10" max_height_cm=6}\n\n'
          "More text.\n\n![Again](plate.jpg){scale=0.5}\n")
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="rot", assets_dir=str(home))
    assert not res["warnings"], res["warnings"]
    shapes = docx.Document(res["docx"]).inline_shapes
    rotated, scaled = shapes[-2], shapes[-1]
    assert rotated.height > rotated.width  # turned upright: now portrait
    assert rotated.height.cm <= 6.05
    full, _ = lib.fit_size(1600, 1000, ".jpg", 7.5 * 0.92)
    assert scaled.width.inches < full * 0.6


def test_edit_image_makes_a_new_upright_file(home):
    _photo(home / "side.jpg", (1600, 1000))
    server.import_images([str(home / "side.jpg")], names=["nameplate"], descriptions=["Motor nameplate"])
    out = server.edit_image("nameplate.jpg", rotate=270, crop=[5, 5, 5, 5], save_as="nameplate-upright")
    assert Path(out["path"]).name == "nameplate-upright.jpg" and out["shape"] == "portrait"
    assert Path(out["original"]).exists()
    assert {i["file"]: i["description"] for i in server.list_images()["images"]}["nameplate-upright.jpg"] == "Motor nameplate"
    assert "error" in server.edit_image("nameplate.jpg", rotate=45)


def test_profile_photos_can_be_scaled(home):
    _photo(home / "m.jpg", (1200, 1600))
    server.import_images([str(home / "m.jpg")], names=["m"])
    md = "# R\n\n## Motor\n\n```profile\nscale: 0.5\ndata:\n  - Power: 1 kW\nimages:\n  - m.jpg\n```\n"
    small = server.create_document(template="ca_report", title="T", body_markdown=md, filename="ps")
    big = server.create_document(template="ca_report", title="T", body_markdown=md.replace("scale: 0.5\n", ""), filename="pb")
    w_small = docx.Document(small["docx"]).inline_shapes[-1].width
    w_big = docx.Document(big["docx"]).inline_shapes[-1].width
    assert w_small < w_big * 0.6


@pytest.mark.skipif(not shutil.which("soffice"), reason="needs LibreOffice to make the PDF")
def test_layout_check_finds_a_gap_and_makes_a_contact_sheet(home):
    _photo(home / "tall.png", (1000, 1300))
    filler = "\n\n".join("Ordinary words that fill the page with text. " * 7 for _ in range(7))
    md = f"# Results\n\n{filler}\n\n![A tall picture](tall.png){{width=full}}\n\nAfter.\n"
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="gap", assets_dir=str(home))
    out = server.layout_check(res["docx"])
    assert Path(out["contact_sheet"]).is_file()
    assert out["pages"] >= 3
    assert any(i["kind"] == "gap" for i in out["issues"]), out["issues"]
    assert "Results" in out["sections"]


# --------------------------------------------------------------------------- review rounds


def test_comments_are_held_then_applied_in_one_batch(home):
    res = server.create_document(template="ca_report", title="T", body_markdown=BODY, filename="rev")
    before = server.get_document_source(res["docx"])["body_markdown"]
    held = server.add_review_comments(res["docx"], [{"section": "Results", "comment": "make it short"},
                                                    {"section": "Introduction", "comment": "add the date"}])
    assert len(held["pending"]) == 2
    assert server.get_document_source(res["docx"])["body_markdown"] == before  # nothing changed yet
    edits = [{"op": "update_section", "section": "Results", "markdown": "Gain 10."},
             {"op": "replace_text", "find": "in October", "replace": "on 13 October"}]
    prev = server.batch_edit(res["docx"], edits, resolves=[1])
    assert prev["needs_confirmation"] and len(prev["edits"]) == 2
    assert [c["id"] for c in prev["comments_not_covered"]] == [2]
    assert server.get_document_source(res["docx"])["body_markdown"] == before
    done = server.batch_edit(res["docx"], edits, confirmed=True, resolves=[1, 2])
    assert "error" not in done
    body = server.get_document_source(res["docx"])["body_markdown"]
    assert "Gain 10." in body and "on 13 October" in body
    assert server.review_comments(res["docx"])["comments"] == []
    bad = server.batch_edit(res["docx"], [{"op": "replace_text", "find": "nowhere", "replace": "x"}])
    assert "error" in bad


def test_comments_are_read_from_an_annotated_pdf(home, tmp_path):
    import pymupdf

    res = server.create_document(template="ca_report", title="T", body_markdown=BODY, filename="ann")
    pdf = tmp_path / "review.pdf"
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 100), "Introduction")
    page.insert_text((72, 140), "The visit was made in October.")
    page.insert_text((72, 300), "Results")
    page.insert_text((72, 340), "The gain was 10.")
    page.add_text_annot((300, 335), "too many equations here")
    page.add_text_annot((300, 135), "say the exact date")
    doc.save(str(pdf))
    out = server.import_review_comments(res["docx"], str(pdf))
    by_text = {c["comment"]: c["section"] for c in out["pending"]}
    assert by_text == {"too many equations here": "Results", "say the exact date": "Introduction"}


# --------------------------------------------------------------------------- course scope, checks, references


def test_course_scope_flags_terms_the_course_never_uses(home, tmp_path):
    course = tmp_path / "lecture.txt"
    course.write_text("Starting methods: DOL, star-delta and the power electronic starter. Speed control by V/f control "
                      "with a PWM inverter. Squirrel cage induction motors.", encoding="utf-8")
    md = "# Control\n\nThe pumps use a VFD and a soft starter. The motor is a squirrel cage machine started DOL.\n"
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="scope")
    out = server.check_course_scope(res["docx"], [str(course)])
    terms = {o["term"].lower(): o for o in out["outside_course"]}
    assert "vfd" in terms and "soft starter" in terms and "squirrel cage" not in terms and "dol" not in terms
    assert "power electronic starter" in terms["soft starter"]["course_wording"]
    assert "v/f control" in terms["vfd"]["course_wording"]


def test_symbols_units_and_figure_wording_are_checked(home):
    _photo(home / "p.png", (1200, 800))
    md = ("# R\n\nThe slip uses n_s and P_out. The torque was 18.0 kN m and the flow 25 m3/h at 40 degrees C. "
          "As shown in Figure 1, the plate is clear.\n\n![Plate](p.png){#fig:p}\n")
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="chk",
                                 assets_dir=str(home), refer_to_figures=False)
    msgs = " ".join(i["message"] for i in server.check_document(res["docx"])["issues"])
    assert "n_s" in msgs and "kN·m" in msgs and "m³" in msgs and "°C" in msgs and "As shown in Figure 1" in msgs


def test_citation_preferences_are_enforced(home):
    refs = [{"key": "lec", "type": "lecture", "authors": ["S. Lecturer"], "title": "Lecture 2.1 Induction Motors"},
            {"key": "abb", "type": "web", "authors": ["ABB"], "title": "REM620 product guide", "url": "https://example.com"}]
    md = "# R\n\nThe relay protects the motor [@abb] and the theory is standard [@lec].\n"
    res = server.create_document(template="ca_report", title="T", body_markdown=md, filename="cit", references=refs,
                                 citations="external_only")
    msgs = " ".join(i["message"] for i in server.check_document(res["docx"])["issues"])
    assert "lecture/course notes are cited" in msgs and "lec" in msgs
    server.update_document_settings(res["docx"], citations="none")
    msgs = " ".join(i["message"] for i in server.check_document(res["docx"])["issues"])
    assert "asked for no citations" in msgs


def test_reference_formatting_fixes():
    org = to_plain(format_ieee({"type": "report", "authors": ["U.S. Department of Energy"], "title": "Improving Pumping System Performance",
                                "url": "https://example.com"}))
    assert org.startswith("U.S. Department of Energy,") and "Rep.." not in org
    q = to_plain(format_ieee({"type": "web", "authors": ["Schneider Electric"], "title": "What are the differences?", "url": "https://x"}))
    assert q.startswith('Schneider Electric, "What are the differences?" [Online]')
    misc = to_plain(format_ieee({"type": "misc", "authors": ["A. Lecturer"], "title": "Lecture 2.1"}))
    assert misc == 'A. Lecturer, "Lecture 2.1."'
    braced = to_plain(format_ieee({"type": "web", "authors": ["{Lakdhanavi Limited}"], "title": "Projects", "url": "https://x"}))
    assert braced.startswith("Lakdhanavi Limited,")
