"""Checking the real page layout of a finished document: render the PDF and look for half-empty pages,
tables broken across pages and pictures that are too big, and make an at-a-glance contact sheet of every
page for a final visual sign-off."""

from __future__ import annotations

from pathlib import Path

INK = 235  # a pixel darker than this (0-255 grey) counts as content
DPI = 40


def _pages(pdf: Path):
    import pymupdf

    return pymupdf.open(str(pdf))


def _content_box(page, margin_in: float):
    """The area inside the page margins, ignoring the page border line."""
    import pymupdf

    inset = (margin_in + 0.12) * 72
    r = page.rect
    return pymupdf.Rect(r.x0 + inset, r.y0 + inset, r.x1 - inset, r.y1 - inset - 0.25 * 72)  # leave out the page number


def _last_ink_y(page, box) -> float | None:
    """y (in points) of the lowest piece of content inside the box."""
    import pymupdf

    pix = page.get_pixmap(dpi=DPI, clip=box, colorspace=pymupdf.csGRAY)
    w, h, data = pix.width, pix.height, pix.samples
    for row in range(h - 1, -1, -1):
        line = data[row * w : (row + 1) * w]
        if min(line) < INK:
            return box.y0 + (row + 1) * (box.height / h)
    return None


def check(pdf: Path, margin_in: float = 0.6, gap_threshold: float = 0.25, headings: list[str] | None = None,
          skip_pages: int = 1) -> dict:
    """Find pages that end with a large blank area, tables that run onto the next page, and oversized pictures.

    skip_pages: leading pages to ignore (the cover). Pages holding a contents list are ignored too."""
    doc = _pages(pdf)
    issues: list[dict] = []
    n = doc.page_count
    tables_at: dict[int, list] = {}
    for i, page in enumerate(doc):
        box = _content_box(page, margin_in)
        text = page.get_text()
        if i < skip_pages or "Table of Contents" in text or "List of Figures" in text:
            continue
        # pictures that take over the page
        for info in page.get_image_info():
            bb = info.get("bbox")
            if bb and (bb[3] - bb[1]) > 0.55 * box.height:
                issues.append({"page": i + 1, "kind": "large_image",
                               "message": f"Page {i + 1}: a picture takes {100 * (bb[3] - bb[1]) / box.height:.0f}% of the page height. "
                               "Make it smaller (width=medium, or max_height_cm=8) unless it really needs that size."})
        try:
            tables_at[i] = [t.bbox for t in page.find_tables().tables]
        except Exception:
            tables_at[i] = []
        if i == n - 1:
            continue  # the last page may end early
        last = _last_ink_y(page, box)
        if last is None:
            continue
        blank = (box.y1 - last) / box.height
        if blank > gap_threshold:
            nxt = doc[i + 1]
            nbox = _content_box(nxt, margin_in)
            imgs = sorted((info["bbox"] for info in nxt.get_image_info() if info.get("bbox")), key=lambda b: b[1])
            first_img = imgs[0] if imgs and imgs[0][1] < nbox.y0 + 0.35 * nbox.height else None
            room_cm = (box.y1 - last) / 72 * 2.54
            if first_img is not None:
                img_h = first_img[3] - first_img[1]
                need = img_h + 0.6 * 72  # picture plus its caption
                ratio = ((box.y1 - last) - 0.6 * 72) / img_h if img_h else 0
                hint = (f"Shrinking it to about {int(ratio * 100)}% of its size would let it fit, "
                        if 0.55 <= ratio < 1 else "It is much taller than the space, so ")
                fix = (hint + "or move a paragraph that follows it to before it, so text fills the gap.")
                msg = (f"Page {i + 1} is about {blank * 100:.0f}% empty at the bottom ({room_cm:.1f} cm): the picture at the top "
                       f"of page {i + 2} did not fit. {fix}")
                issues.append({"page": i + 1, "kind": "gap", "blank_percent": round(blank * 100), "free_cm": round(room_cm, 1),
                               "image_height_cm": round(need / 72 * 2.54, 1), "message": msg})
            else:
                issues.append({"page": i + 1, "kind": "gap", "blank_percent": round(blank * 100), "free_cm": round(room_cm, 1),
                               "message": f"Page {i + 1} is about {blank * 100:.0f}% empty at the bottom ({room_cm:.1f} cm). Usually a "
                               f"table or a block kept together moved to page {i + 2}; shorten it or move text before it."})
    for i in range(n - 1):
        box = _content_box(doc[i], margin_in)
        nbox = _content_box(doc[i + 1], margin_in)
        ends_low = any(b[3] > box.y1 - 0.05 * box.height for b in tables_at.get(i, []))
        starts_high = any(b[1] < nbox.y0 + 0.08 * nbox.height for b in tables_at.get(i + 1, []))
        if ends_low and starts_high:
            issues.append({"page": i + 1, "kind": "split_table",
                           "message": f"A table seems to run from page {i + 1} onto page {i + 2}. Keep it whole (it is kept whole "
                           "automatically up to 15 rows) or check that its header row repeats."})
    sections = {}
    if headings:
        page_texts = [" ".join(p.get_text().split()) for p in doc]
        for h in headings:
            key = " ".join(h.split())
            pg = next((k + 1 for k, t in enumerate(page_texts) if k >= skip_pages and key in t), None)
            if pg:
                sections[h] = pg
    spans = {}
    ordered = sorted(sections.items(), key=lambda kv: kv[1])
    for k, (h, start) in enumerate(ordered):
        end = ordered[k + 1][1] if k + 1 < len(ordered) else n
        spans[h] = {"starts_on_page": start, "pages": max(1, end - start + (1 if k + 1 == len(ordered) else 0))}
    return {"pages": n, "issues": issues, "sections": spans}


def contact_sheet(pdf: Path, out_png: Path, cols: int = 5, width_px: int = 300) -> Path:
    """Every page side by side, small, for a quick visual check of gaps, sideways photos and split tables."""
    from PIL import Image, ImageDraw

    doc = _pages(pdf)
    thumbs = []
    for page in doc:
        zoom = width_px / page.rect.width
        import pymupdf

        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
        thumbs.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    if not thumbs:
        raise RuntimeError("The PDF has no pages.")
    tw, th = thumbs[0].size
    gap, label = 16, 22
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (tw + gap) + gap, rows * (th + gap + label) + gap), (235, 236, 240))
    d = ImageDraw.Draw(sheet)
    for k, im in enumerate(thumbs):
        x = gap + (k % cols) * (tw + gap)
        y = gap + (k // cols) * (th + gap + label)
        sheet.paste(im, (x, y))
        d.rectangle([x - 1, y - 1, x + tw, y + th], outline=(160, 160, 160))
        d.text((x + tw // 2 - 4, y + th + 4), str(k + 1), fill=(40, 40, 40))
    out_png.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_png)
    return out_png
