# Changelog

## 2.1.0

Lab reports, extended from what building the Solar PV and Wind Power reports by hand taught
([what was learned](docs/lab-report-learnings.md)). The plan-first procedure stays the base.

**Planning**
- `start_assignment` takes `reference_report` and `observations` besides the lab sheet (`brief_path`). It reads
  the lab sheet (activities, observation tables, discussion questions, steps that leave a choice or estimate to
  the student), the reference report (experiment no., instructor, dates, section order) and copies the
  screenshots into an assets folder (PDF pages rendered and trimmed). It adds questions learned from those
  reports to the checklist, each with the lesson behind it and a proposed answer, plus a checklist for the AI to
  read the screenshots and ask about anything that would otherwise be a guess. Lab layout defaults (experiment
  cover, full-page screenshots, A4) are proposed in the checklist.
- `approve_plan` returns the lab outline (with the confirmed details) and the lab writing rules.
- `create_document` with a lab plan takes the confirmed experiment details, assets folder and layout from it.
- New checklist items: check every number against the screenshots, and a final humanize pass.

**New tools**
- `humanize_check` and `get_humanizer_guide`: AI-writing lint and rewrite rules, after the Humanizer skill
  (github.com/blader/humanizer, MIT).
- `check_observations`: report against the values read from the screenshots (unused, contradicting and
  superseded values, missing screenshots, untraced table values) and a recomputation of every numeric
  display equation.

**Layout**
- `cover_style="experiment"`: the KDU lab cover (experiment no., underlined title, borderless table of
  instructor and partners | rank & name, SVC no., course, group, dates). On `create_document` and
  `update_document_settings`, or as a default in `document_defaults`.
- `full_page_figures`: screenshots may fill the page height. An explicit `max_height_cm` now also replaces
  the half-page cap.
- ```` ```fields ```` block: "Label : value" lines on one tab stop (observation sheet header).

**Profile**
- `set_profile` stores `rank`, `course`, `stream`, `group` and `partners` for the lab cover.

**Checks**
- `check_document` also reports strong AI-writing tells and worked equations whose numbers don't give the
  stated result.
- `check_document` accepts an Observation section in place of Result in lab reports, and no longer reports
  a "repeated word" across table cells or paragraphs. The experiment cover does not ask for an intake.

## 2.0.0

Lessons from producing a complete industrial visit report end to end.

**Format from the brief**
- `page_size` (letter / a4), `margins_cm`, `body_font`, `body_size_pt` (headings and tables follow),
  `line_spacing`, `toc_depth` and `cover_fonts`, on `create_document` and `update_document_settings`,
  in the plan checklist, or saved once with `set_profile(document_defaults=...)`.
- File metadata: the student is author and last modified by; title and subject from the document;
  revision reset and comments cleared.
- `citations` setting (all / external_only / none) and `refer_to_figures`, both enforced by
  `check_document`.

**Layout**
- Keep-with-next only on image→caption (it used to drag the text before an image onto the next page).
- Table rows never split; tables up to 15 rows stay on one page; long ones repeat their header row.
- Portrait photos default to about 8 cm tall; new image options `rotate`, `crop`, `max_height_cm` and
  `scale`; profile blocks take `scale` and `max_height_cm` (and per-photo options).
- `edit_image`: rotate, crop or shrink into a new file, keeping the original and its description.
- `layout_check`: renders the PDF from a copy and reports half-empty pages (with a fix), split tables,
  oversized pictures and pages per section, and saves a contact sheet of every page.

**Workflow**
- Previous versions kept automatically in `<name> versions/` on every rebuild (`keep_versions`).
- Review rounds: `add_review_comments` (hold mode), `import_review_comments` (notes on a PDF, matched to
  their section), `review_comments`, and `batch_edit` (preview, then one rebuild for all changes).
- `export_pdf`: `pdf_name` for the brief's file name; refuses to export an old copy when a newer build
  had to be saved as "(new)"; records the exported state so later rebuilds don't mistake Word's field
  refresh for hand edits.
- `check_course_scope`: terms the course material never uses, with the course's own wording.
- Plan checklist: "only what was seen" and "stay inside the course" options; writing-guide sections
  for matching the brief, course scope, observed-only visit reports, review rounds and the final layout
  pass.

**Checks and fixes**
- New checks: symbols typed as text (`n_s`), loose units (`kN m`, `m3/h`, `degrees C`), "photograph
  review" / "the evidence shows" wording.
- IEEE references: organisation authors kept whole (also `{Name}`), no "Tech. Rep..", titles ending
  in "?" keep their mark, references without a date no longer end in `," .`.

## 1.8.0

**First-hand voice for lab and visit reports**
- Writing guide: write as the student who did the work: past-tense procedure, results stated with values
  ("it was observed that…", "the nameplate showed…", "the engineers explained that…"), discussion that
  says what the results indicate and the likely reasons, and a past-tense conclusion. Observations are
  never invented: what was said, what was seen and what is inferred stay distinct.
- Check: flags note-talk ("the notes record…", "according to the notes", "the photographed plate…") and
  reports with a disclaimer in almost every paragraph.

## 1.7.0

**Equipment profiles**
- New ```profile block for reports about specific equipment: an item's data as points and its photos
  right there (one photo beside the data, two or three in a row under it), as one numbered figure that
  the text can refer to. Optional: a planning checklist item and a writing-guide section say when to
  use it.
- Images used in profiles count as used for placement suggestions, crowding and page estimates.

**Making sure images are used**
- The pre-submission check reports an error when the plan asks for your photos but the report has
  none, and a warning when profiles were asked for but not used.
- It also flags internal photo codes in the text ("photograph P74", "IMG_2041"). A reader can't see
  these, so the photo should be a numbered figure.

## 1.6.0

**Several images at once**
- `place_images` places a whole plan in one step. It always previews first (order, the paragraph each
  image follows, size, warnings, questions) and changes nothing until it is called again with
  `confirmed=true` after the student agrees. `place_image` follows the same rule.
- `suggest_image_placement` now proposes rows for images that look like a set, an order for each section
  (text order, then numbered file names) with how sure it is, and images already used that would also fit
  another section.
- Crowding check: images stacked with almost no text between them, or more images than the text can
  carry. Also reported by `check_document`.
- Estimated page gaps: warns when an image would not fit under the text and leave a large blank space,
  and suggests shrinking it a little or moving a paragraph.

## 1.5.0

**Image sizing**
- Images are sized by what they are: screenshots, graphs and diagrams wide enough to read; photos
  smaller; portrait and square images limited by height; nothing taller than about half a page.
- Nothing is enlarged past about 110 dpi. Low-resolution images are kept at a sensible size and
  reported, and so are rows where an image is too small to read.
- `{width=small|medium|large|full}` as well as percentages and units; an over-tall request is reduced
  and reported.
- `list_images` shows how each image would be displayed and any sizing notes.
- Phone photos keep their JPEG type after being turned upright.
- The sentence that introduces an image now stays on the same page as the image.

## 1.4.0

**Using images where they fit**
- Your own image folder: `set_profile(image_dir=...)` points every image tool at the folder you made in
  Downloads (the default is still `Downloads/KDocs Images`).
- `describe_image` records what each image shows. That sentence becomes the small text under the image
  and is used to match it to the right section. Descriptions follow an image when it is renamed.
- `suggest_image_placement` matches every image with the report's sections and says which paragraph each
  follows, which images fit nowhere, which are already used and which still need a description.
- `place_image` inserts an image after a chosen paragraph, optionally side by side with others, as a
  numbered figure with a label the text can refer to.
- Every image now gets a small line of text below it (a numbered caption when figure captions are on).
- The checker flags images with no text under them.
- Writing guide: when to use an image at all, where it belongs, and how to caption it.

## 1.3.0

**Images**
- `import_images` collects screenshots and photos in `Downloads/KDocs Images` (optionally one
  sub-folder per assignment), copying them and giving each a descriptive name. Originals are untouched.
- `list_images` shows size and shape so the AI can choose a layout. `rename_image` renames a file in
  the library and can update reports that use it.
- Reports find library images by file name, so one image can be reused anywhere.
- Two or three images on one line are placed side by side at the same height with (a)/(b) labels and an
  optional shared figure caption.

## 1.2.0

**Renamed to KDocs MCP.** The package is `kdocs_mcp`, the command is `kdocs-mcp`, and the repository is
`kdocs-mcp`. If you already use it:
- Change the command in your Claude Desktop config from `documenting-mcp` to `kdocs-mcp` (and the folder
  path if you re-cloned).
- Existing documents still work: old `.docmcp.json` files are read as before, and new ones are saved as
  `.kdocs.json`.
- The old settings folder (`~/.documenting-mcp`) and `DOCUMENTING_MCP_HOME` are still picked up. New
  installs use `~/.kdocs-mcp` and `KDOCS_MCP_HOME`.

## 1.1.0

**Live editing in Word (Windows)**
- `open_in_word` opens a document in desktop Word (2013 or later, including Microsoft 365).
- While a document is open in Word, `update_section`, `insert_section`, `delete_section` and
  `replace_text` change it in place: only the affected section is swapped for a freshly built copy,
  then Word refreshes fields and saves. Hand edits elsewhere are kept.
- `export_pdf` uses the open window instead of starting a second copy of Word.
- Hand-edit guard: if a closed document was changed in Word after it was generated, a rebuild stops
  and asks first (`overwrite_manual_edits=true` to go ahead).

## 1.0.0

First complete release.

**Workflow**
- Plan-first conversation. It starts with a requirements checklist and the defaults to confirm or
  change, asks all its questions at once, and agrees a step plan with you before writing. After that
  it checks in after every step. The checklist appears as a form in apps that support MCP elicitation.
- "Get my input here". You tick the sections where you want to add your own input. The AI asks
  targeted questions (results, problems, conclusions), keeps your answers word for word and builds
  those sections around them. Ticked sections can't be written without your input.
- Every generated figure gets a critical review, and you approve it before it counts as final.

**Documents**
- KDU house style: cover, page border (0.25–6 pt; single, double, thick-thin, dotted, dashed or
  none) and page numbers (on by default, never on the cover). Templates: `assignment`,
  `lab_report`, `ca_report`.
- Group cover with a members table; the department can be set per document.
- Native Word equations from LaTeX with ISO 80000-2 typesetting, numbering, aligned derivations and
  `|x|` delimiters.
- Plots, block diagrams, flowcharts, circuits and logic gates drawn from text.
- Plain Word tables (shaded style optional), IEEE references (books, articles, conference papers,
  preprints, web pages, datasheets…), live captions and cross-references, and an optional contents page.

**Tools**
- Brief extraction; reading PDF, DOCX, XLSX, text and code; spreadsheets to tables.
- Section-level editing without regeneration.
- Pre-submission check: spelling (British forms accepted), units, placeholders, empty sections,
  limits, AI-sounding wording, figure approval and student input. Plus a similarity check against
  your own sources.
- PDF export (Word refreshes all fields first on Windows; LibreOffice otherwise).

**Fixed during testing**
- A numbered "References" heading no longer gets duplicated.
- Name suffixes (III, Jr.) are formatted correctly.
- Bar charts keep their category labels.
- Diagram edge labels no longer cover short arrows.
- The spell check ignores URLs, DOIs and plurals of known words, and skips the reference list.
