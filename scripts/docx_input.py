"""Stdlib-only input guards shared by the docx CLIs (pure library, no CLI).

``InputError`` and ``_check_input`` used to live in :mod:`docx_read`. Keeping
them there forced lightweight entry points to import python-docx (and lxml)
just to ask whether a path exists, is a file, and looks like a ZIP. They are
defined here once; :mod:`docx_read` re-exports the very same objects, so
``isinstance`` / identity checks against ``docx_read.InputError`` keep working.

The higher-level ``_open_document`` stays in :mod:`docx_read`: it really opens
the package through python-docx and turns that library's failures into the
same ``InputError``. This leaf only depends on the standard library.
"""
from __future__ import annotations

import os
import zipfile


class InputError(Exception):
    """The path named on the command line is not a readable .docx package.

    Raised *before* any output is produced, so `main` can refuse with exit 2,
    one line on stderr, and an empty stdout. That separation matters here
    because every successful mode writes **JSON to stdout**: relaying a
    failure through stdout as JSON would make every `json.loads(stdout)`
    caller read a failure as a success. Exit 2 is the project-wide code for
    "you named something that is not there / not usable as given"; exit 1 is
    reserved for "the document is real but has a problem", which is
    `docx_validate`'s job, not this one's.
    """


def _check_input(path: str) -> None:
    """Reject a path that cannot possibly be a Word package, before opening it.

    Three distinct failures, each with its own wording, because they call for
    three different fixes from the caller:

    * ``no such file``      → the path is wrong (typo, wrong cwd, bad quoting);
    * ``not a file``        → it exists but is a directory (a common shell glob);
    * ``not a ZIP package`` → it is a file but not a ZIP (usually a .doc/.rtf/
      .txt that somebody renamed to .docx).

    ``zipfile.is_zipfile`` is used rather than letting ``Document()`` raise:
    it reads only the tail of the file, so a 3 GB non-zip is refused cheaply.
    """
    if not os.path.exists(path):
        raise InputError(f"--path {path}: no such file")
    if not os.path.isfile(path):
        raise InputError(f"not a file: {path}")
    if not zipfile.is_zipfile(path):
        raise InputError(f"not a ZIP package: {path}")
