# -*- coding: utf-8 -*-
"""Unicode-safe PDF text replacement implemented with PyMuPDF."""

import hashlib
import os
from pathlib import Path
import shutil
import tempfile


def _unicode_font(fitz, text):
    """Return an installed TrueType font containing every requested glyph."""
    font_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = (
        font_dir / "calibri.ttf",
        font_dir / "arial.ttf",
        font_dir / "segoeui.ttf",
        font_dir / "times.ttf",
    )
    failures = []
    for path in candidates:
        if not path.is_file():
            continue
        try:
            font = fitz.Font(fontfile=str(path))
            missing = {
                char for char in text
                if not char.isspace() and not font.has_glyph(ord(char))
            }
            if not missing:
                return path, font
            failures.append(f"{path.name}: missing {''.join(sorted(missing))!r}")
        except Exception as exc:
            failures.append(f"{path.name}: {exc}")
    details = "; ".join(failures) or "no suitable system font found"
    raise RuntimeError(f"no Unicode font for {text!r}: {details}")


def _quad_rotation(quad):
    dx = float(quad.ur.x - quad.ul.x)
    dy = float(quad.ur.y - quad.ul.y)
    if abs(dx) >= abs(dy):
        return 0 if dx >= 0 else 180
    return 90 if dy < 0 else 270


def _insert_replacement(page, quad, text, font_path, font, font_name):
    """Keep the source height, rotation and centre of the replaced word."""
    if not text:
        return 0.0

    rect = quad.rect
    rotation = _quad_rotation(quad)
    short_side = max(0.1, min(float(rect.width), float(rect.height)))
    long_side = max(0.1, max(float(rect.width), float(rect.height)))
    unit_length = max(0.1, float(font.text_length(text, fontsize=1)))
    fontsize = max(1.0, short_side)

    for factor in (1.0, 0.96, 0.92, 0.88, 0.84, 0.80, 0.72, 0.64):
        current = fontsize * factor
        desired_long = max(
            long_side, min(unit_length * current * 1.15, long_side * 1.5)
        )
        desired_short = max(short_side, current * 2.0)
        box = quad.rect

        if rotation in (0, 180):
            extra_long = max(0.0, desired_long - float(box.width)) / 2
            extra_short = max(0.0, desired_short - float(box.height))
            box.x0 -= extra_long
            box.x1 += extra_long
            if rotation == 0:
                box.y1 += extra_short
            else:
                box.y0 -= extra_short
        else:
            extra_long = max(0.0, desired_long - float(box.height)) / 2
            extra_short = max(0.0, desired_short - float(box.width))
            box.y0 -= extra_long
            box.y1 += extra_long
            if rotation == 90:
                box.x1 += extra_short
            else:
                box.x0 -= extra_short

        spare = page.insert_textbox(
            box,
            text,
            fontname=font_name,
            fontfile=str(font_path),
            fontsize=current,
            color=(0, 0, 0),
            align=1,
            rotate=rotation,
            overlay=True,
        )
        if spare >= -0.05:
            return current

    raise RuntimeError(
        f"replacement {text!r} does not fit "
        f"{rect.width:.2f} x {rect.height:.2f} pt"
    )


def replace_pdf_unicode(path, find, replace):
    """Replace visible text, verify the saved PDF, then atomically commit it."""
    import fitz

    path = Path(path)
    document = None
    temporary = None
    font_path = font = font_name = None

    if replace:
        font_path, font = _unicode_font(fitz, replace)
        digest = hashlib.sha256(
            (str(font_path) + "\0" + replace).encode("utf-8")
        ).hexdigest()[:12]
        # A unique resource prevents subset reuse across sequential tasks.
        font_name = f"TRUnicode_{digest}"

    try:
        document = fitz.open(str(path))
        matches = []
        for page_number, page in enumerate(document):
            quads = page.search_for(find, quads=True)
            if quads:
                matches.append((page_number, quads))

        total = sum(len(quads) for _page_number, quads in matches)
        if not total:
            return 0

        for page_number, quads in matches:
            page = document[page_number]
            for quad in quads:
                # fill=False keeps the original page background.
                page.add_redact_annot(quad.rect, fill=False)
            try:
                page.apply_redactions(images=0, graphics=0)
            except TypeError:
                page.apply_redactions()
            for quad in quads:
                _insert_replacement(
                    page, quad, replace, font_path, font, font_name
                )

        try:
            document.subset_fonts()
        except Exception:
            pass

        descriptor, temporary_name = tempfile.mkstemp(
            prefix=f".{path.stem}.textreplacer-",
            suffix=".pdf.tmp",
            dir=str(path.parent),
        )
        os.close(descriptor)
        temporary = Path(temporary_name)
        temporary.unlink(missing_ok=True)

        document.save(str(temporary), garbage=4, deflate=True)
        document.close()
        document = None

        check = fitz.open(str(temporary))
        try:
            if replace:
                extracted = "\n".join(page.get_text() for page in check)
                exact = extracted.count(replace)
                search = sum(len(page.search_for(replace)) for page in check)
                compact_find = "".join(replace.split())
                compact = (
                    "".join(extracted.split()).count(compact_find)
                    if compact_find else total
                )
                verified = max(exact, search, compact)
                if verified < total:
                    raise RuntimeError(
                        "post-save verification failed: "
                        f"expected {total}, found {verified}"
                    )
        finally:
            check.close()

        os.replace(temporary, path)
        temporary = None
        return total
    finally:
        if document is not None:
            document.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)
