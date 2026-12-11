# What two real lab reports taught KDocs (version 2.1)

In December 2026 two renewable-energy lab reports were produced with KDocs from start to finish: a Solar PV
design in PVsyst (experiment 01) and a Wind Power design in SAM with Global Wind Atlas data (experiment 02).
Each was built from the lab sheet, a friend's finished report used as a layout model, and the student's own
screenshots. Both needed hand work that KDocs could not do at the time: a build script that patched the cover
and the image size limit, several rounds of checking numbers against screenshots, and a separate "humanizer"
pass over the prose.

This note records what went wrong, what worked, and what is now built into KDocs. KDocs keeps its
plan-first procedure (checklist, questions, plan, approval, then writing). The lessons are added to it as
extra questions to ask before writing, rules for the writing, and checks before the PDF.

## 1. What the student asked for, in their own review comments

| Comment on the draft | What it meant | Now built in |
|---|---|---|
| "These screenshots should occupy the page, then the data could be read" | The half-page height cap made PVsyst and SAM pages unreadable | `full_page_figures` (on by default for lab reports); an explicit `max_height_cm` now also lifts the cap |
| "This part should be in a table, follow my friend's style, on the first page" | Instructor, partners, group and dates belong on the cover, in a borderless table | `cover_style="experiment"` |
| "We don't need a table here, just the field and the answer" | The observation sheet header is "Field : value" lines | ```` ```fields ```` block |
| "No need of a separate column, include the unit with the value" | Parameter / Value tables, unit inside the value | The skeleton and the writing rules use two columns |
| "This should be bolded to highlight them as questions" | Each discussion question written out in bold, then the answer | The skeleton writes the lab sheet's questions in bold |
| "Do we need this numbering here?" | No numbered topic headings inside the Discussion; plain bullet Conclusion | The skeleton and rules follow this |
| "You can crop these unnecessary parts" | Software headers, licence footers and empty margins waste space | PDF pages are rendered and trimmed automatically; `edit_image` crops the rest |

## 2. Lessons about sources

1. The friend's report is for layout only. It gives the section order, the cover layout and, when the
   student says so, the instructor's name, the experiment number and the date of performance. Its wording,
   data and figures must not be reused. The first question KDocs now asks is whether to take those details
   from it, and `check_similarity` against it is part of the final checks.
2. The student's details are fixed. Name, SVC number, course, group and partners were asked for in the
   first report and reused in the second. They are now stored with `set_profile` (`course`, `stream`,
   `group`, `partners`, `rank`) and go on every lab cover without a question.
3. The submission date is the day the report is delivered, unless the student says otherwise. The
   friend's submission date had already passed.
4. The lab sheet sets the content. Its activities became the Procedure sub-headings, its observation
   tables became the Observation Sheet tables, and its discussion questions were answered in order.
   `start_assignment` now reads all of these out of the PDF, plus the steps where the lab sheet leaves a
   choice or an estimate to the student, and asks about those.
5. Missing data is flagged, never invented. The wind report first went out with a site borrowed from the
   solar report because no Global Wind Atlas data had been sent. That was stated openly, and the student then
   sent the screenshots. The skeleton now marks every gap with `[TBD]`, and nothing is built while one is left.
6. Assumptions are named. The off-grid house load and the site elevation were estimates. They were
   called estimates in the report and in the reply.

## 3. Lessons about numbers: check every value against its screenshot

The final audit of the wind report compared every number with every screenshot and found real mistakes:

- A rated wind speed read off the wrong point. The power curve reaches 5 kW between 12 and 14 m/s, so
  "about 14 m/s" became "about 13 to 14 m/s".
- A rose chart misread. The north sector of the power rose was about 17 %, not 20 %.
- Inputs that disagreed with each other. SAM's default Weibull k = 2 with a 4.52 m/s mean implies about
  108 W/m², while the Wind Atlas gave 84 W/m². That fits k = 2.7. The student re-ran SAM with k = 2.7, and
  every result changed (7,860 kWh became 7,062 kWh; 17.9 % became 16.1 %).
- Losses added instead of combined. The loss bars (5.5, 2.0, 2.4 and 2.8 %) add up to 12.7 %, but SAM
  applies them in series: 1 − (0.945 × 0.980 × 0.976 × 0.972) = 12.1 %.
- A stray blank page that only the rendered PDF showed.

KDocs cannot read images itself; the AI does. So the check is split:

- The AI reads each screenshot and records what it read as a fact:
  `{"name": "Capacity factor", "value": "16.1", "unit": "%", "source": "sam-results.png"}`.
- `check_observations` then reports a fact never used in the report,
  a sentence or table row that names a fact but gives another number with the same unit, any
  superseded value from an earlier run that survived a re-run, screenshots that are missing or never
  shown, numbers in the observation tables that match no fact, and worked equations whose arithmetic is
  wrong (each display equation with plain numbers is recomputed; unit conversions such as W to kW are
  recognised and skipped).

Run against the delivered reports, the equation check passes all of them, and it catches the stale
capacity factor (7,860 / (5 × 8760) is 17.9 %, not 16.1 %) as soon as one old number is left behind.

## 4. Lessons about the build

- The KDocs cover could not show the lab details, so both reports patched `ReportBuilder.add_cover` in a
  build script. A plain KDocs edit would have brought the old cover back. The experiment cover is now part
  of KDocs and is stored in the document's settings, so `update_section` and the other editing tools keep it.
- The image height cap was patched module-wide (`MAX_H_* = 9.6`). It is now a per-document setting.
- The observation header was fixed by editing the .docx after the build. It is now the ```` ```fields ````
  block.
- LibreOffice leaves equations blank unless `libreoffice-math` is installed (in a Linux container: run
  `apt-get update` first, then `apt-get install libreoffice-math`). Word on Windows is not affected.
- Always look at the contact sheet from `layout_check`. Short pages before a deliberate page break
  (Aim and Apparatus, the end of a section) are part of this layout; other gaps are not.
- One equation split over two lines rendered as "∧¿" in the solar report. Write such equations as two
  separate display equations.

To check the new code, the wind report was rebuilt with only the new tools (no build script, no
patching). The result matched the delivered report: the same 21 pages, the same cover, full-page
screenshots and the same observation header.

## 5. The humanizer pass

The student asked for every final revision to go through the Humanizer skill
([blader/humanizer](https://github.com/blader/humanizer), MIT licence, by Siqi Chen). What it changed in
these reports, and what we learned:

- What it fixes most in lab reports: em and en dashes (ranges are now written "2 to 3 m/s"),
  not-X-but-Y contrasts, closing lines that restate the paragraph ("This shows the importance of..."),
  stock words (crucial, robust, highlight, enhance, utilise), decorative bold labels, and sentences about the
  document instead of the subject ("the screenshot shows...").
- What it must never touch: numbers, units, tables, equations, figure and table labels, citations, the
  headings and the section order. The first request to run it said this explicitly, and it is now the first
  rule of the built-in guide.
- A lab report keeps a neutral voice. The humanizer adds opinions and asides to personal writing; a lab
  report stays neutral, past tense and mostly passive. The built-in guide is cut down for that register.
- Run it last, and again after every change. New text added late (the Wind Atlas section, the k = 2.7
  rerun) needed its own pass. A one-off skill call is easy to forget, so it is now on the plan checklist, and
  `check_document` reports any strong tell left in the text.

What is built in:

- `get_humanizer_guide`: the rewrite rules, adapted for lab reports, for the AI to apply.
- `humanize_check`: a lint that finds the tells by pattern. Strong tells (contrasts, closers, run-ups,
  dashes, chatbot residue, writing about the document) must be fixed; weak ones (stock words, -ing tails,
  "serves as", stacked hedges, decorative bold, repeated openings) count when several cluster. Both
  delivered reports, which had been through the humanizer, come out clean.

The lint cannot judge rhythm or whether a sentence adds anything. The rewrite is still the AI's job; the
lint makes sure it happened and that nothing slipped back in.

## 6. How the lessons fit into the KDocs procedure

Every report raised questions that had to be settled with the student before the text could be right: which
details to take from the friend's report, whether partners and the group were the same, a site that had no
Wind Atlas data yet, a house load nobody had given, a k factor that did not match the atlas, and which of two
simulation runs was final. Asking them late meant rebuilding the report each time. So KDocs now asks them
first, inside its normal procedure:

1. `get_profile`: the cover details and partners stored from last time.
2. `start_assignment` with the lab sheet (`brief_path`), the friend's report (`reference_report`) and the
   screenshots (`observations`). Besides the usual checklist it returns:
   - what it read: the lab sheet's activities, observation tables and discussion questions, the friend's
     experiment no., instructor and dates, and the screenshot paths;
   - questions from these lessons, each with the reason and a proposed answer: use the friend's details?
     submission date today? same group and partners? anything missing from the screenshots? what did you
     choose or estimate where the lab sheet leaves it to you? any change to the discussion questions or limits?
     same layout as last time?
   - a checklist for the AI to read every screenshot first and add its own questions: values the lab sheet
     asks for that no screenshot shows, values read roughly off a graph, inputs that disagree (the k factor
     against the atlas), software defaults that may be unintended, screenshots from more than one run, and
     totals that depend on the method (losses in series).
   All of it goes to the student in one message, so most answers can be "yes".
3. `save_plan` and `approve_plan` as before. On approval a lab plan also returns the outline in the student's
   layout with the confirmed details filled in, and the writing rules.
4. Writing, figures and check-ins step by step, as before. `create_document` takes the confirmed cover
   details, the screenshots folder and the lab layout from the plan.
5. Before the PDF: `check_observations` with the values read from the screenshots, the humanize pass
   (`get_humanizer_guide`), `check_document` (which now also reports AI tells and wrong arithmetic),
   `check_similarity` against the friend's report, and `layout_check`.
6. The reply names which details came from the friend's report, every assumption the student agreed to, and
   anything still missing.

Assignments and other reports keep the procedure exactly as it was.

## 7. Still manual

- Reading values off graphs is the AI's judgement. Facts keep that judgement visible and checkable.
- Cropping a screenshot to the useful part (beyond trimming white margins) is still done with `edit_image`.
- Lab sheets with an unusual layout may not parse fully. Whatever `start_assignment` cannot find becomes a
  question, so it is asked for once.
