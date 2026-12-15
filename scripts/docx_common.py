#!/usr/bin/env python3
# MIT License. Shared helpers for the docx skill scripts.
"""Shared helpers: paragraph iteration and run-preserving text replacement."""
from __future__ import annotations

# --- repo bootstrap: make sibling imports work from any cwd ---------------
import _bootstrap  # noqa: F401 — UTF-8 stdio on Windows
# --------------------------------------------------------------------------

from docx.enum.text import WD_ALIGN_PARAGRAPH

ALIGNMENTS: dict[str, int] = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def iter_all_paragraphs(doc, include_headers_footers: bool = True):
    """Yield every paragraph in body, tables (recursively), headers, footers."""
    yield from _iter_container(doc)
    if include_headers_footers:
        for section in doc.sections:
            for part in (
                section.header, section.footer,
                section.first_page_header, section.first_page_footer,
                section.even_page_header, section.even_page_footer,
            ):
                if part is not None:
                    yield from _iter_container(part)


def _iter_container(container):
    yield from container.paragraphs
    for table in container.tables:
        yield from _iter_table(table)


def _iter_table(table):
    for row in table.rows:
        for cell in row.cells:
            yield from cell.paragraphs
            for nested in cell.tables:
                yield from _iter_table(nested)


def iter_part_roots(doc):
    """Yield the XML root of the body plus every header/footer part."""
    yield doc.element.body
    seen = set()
    for section in doc.sections:
        for part in (
            section.header, section.footer,
            section.first_page_header, section.first_page_footer,
            section.even_page_header, section.even_page_footer,
        ):
            if part is not None and id(part._element) not in seen:
                seen.add(id(part._element))
                yield part._element


def replace_in_paragraph(para, old: str, new: str) -> int:
    """Replace `old` with `new` in a paragraph, preserving run formatting.

    Every occurrence is located once in a snapshot of the run texts taken
    before anything is edited. Occurrences are non-overlapping and scanned
    left to right, the same rule as ``str.replace``. Edits are then written
    right to left inside each run, so a replacement never shifts the offsets
    still to be edited and never creates a fresh match of its own.

    An occurrence wholly inside one run is rewritten in place, keeping that
    run's formatting. An occurrence spanning runs is collapsed: `new` goes
    into the run where the match starts (inheriting its formatting) and the
    matched slice is removed from every other run it touches.

    Returns the number of replacements made, which is the occurrence count in
    the original text. Budgeting from the snapshot makes the operation finite
    when `new` contains `old` ("cat" -> "catcat"), and `old == new` still
    reports every occurrence it covered.
    """
    if not old or old not in para.text:
        return 0

    runs = para.runs
    texts = [run.text for run in runs]
    full = "".join(texts)

    # edits[i] holds (start, end, replacement) in run i's original text.
    edits: list[list[tuple[int, int, str]]] = [[] for _ in runs]
    count = 0
    pos = 0
    while True:
        start = full.find(old, pos)
        if start < 0:
            break
        end = start + len(old)
        pos = end  # advance past this hit: matches never overlap

        # Attribute this original hit to the original run slices it covers.
        run_start = 0
        first = True
        for i, text in enumerate(texts):
            run_end = run_start + len(text)
            if run_end > start and run_start < end:
                cs = max(start, run_start) - run_start
                ce = min(end, run_end) - run_start
                edits[i].append((cs, ce, new if first else ""))
                first = False
            run_start = run_end
        count += 1

    # Apply each run's edits from right to left so offsets stay valid.
    for run, text, run_edits in zip(runs, texts, edits):
        if not run_edits:
            continue
        for cs, ce, replacement in reversed(run_edits):
            text = text[:cs] + replacement + text[ce:]
        run.text = text

    return count


def main(argv=None) -> int:
    """自述入口：本模块是库，被 import 用；单独运行只打印用法，退出码 0。"""
    import argparse

    ap = argparse.ArgumentParser(
        prog="docx_common",
        description="Shared helpers imported by the other docx scripts "
                    "(library module, nothing to execute at run time).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="被 docx_edit.py / docx_template.py / docx_comments.py / "
               "docx_revisions.py import；单独运行只打印自述。",
    )
    ap.add_argument("--api", action="store_true",
                    help="打印导出的函数清单（含首行 docstring）后退出")
    a = ap.parse_args(argv)
    if a.api:
        for fn in (iter_all_paragraphs, iter_part_roots, replace_in_paragraph):
            first = (fn.__doc__ or "").strip().splitlines()[0] if fn.__doc__ else ""
            print(f"{fn.__name__}  # {first}")
        return 0
    ap.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
