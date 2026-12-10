# -*- coding: utf-8 -*-
"""Shared test helpers — single source of truth for common patterns.

Before P34-4, every test file had its own copy of ``subprocess.run`` wrappers,
zip-part rewriting, PNG generation, and stderr parsing.  The copies drifted:
some set ``PYTHONUTF8``, some didn't; some used ``text=True``, some decoded
manually.  This file is the **one** place to fix those patterns.

Import from here instead of writing new copies.
"""
from __future__ import annotations

import json
import os
import struct
import subprocess
import sys
import zipfile
import zlib
from pathlib import Path
from typing import Callable

__all__ = [
    "SCRIPTS",
    "run_cli",
    "read_json",
    "rewrite_part",
    "make_png",
    "one_error_line",
    "clean_issues",
    "METADATA_FINGERPRINT",
    "BARE_SCRIPT_MARKER",
    "KNOWN_FIXTURE_WARNINGS",
]

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"


def run_cli(
    script: str,
    *args: str,
    check: bool = False,
    timeout: int = 60,
    text: bool = False,
    extra_env: dict | None = None,
) -> subprocess.CompletedProcess:
    """Run a CLI script under ``scripts/`` with deterministic UTF-8 settings.

    Always sets ``LC_ALL=C``, ``PYTHONIOENCODING=utf-8``, and passes
    ``-X utf8`` to the interpreter so that locale-default text reads are
    impossible regardless of host configuration.

    Returns the raw :class:`~subprocess.CompletedProcess`.  Callers that
    expect JSON output can pipe it through :func:`read_json`; callers that
    need to assert on exit code can pass ``check=True`` or inspect ``rc``.

    Pass ``text=True`` when callers compare stdout/stderr against string
    literals (``== ""``, `"x" in stderr`).  Default is bytes mode for
    backward compatibility with callers that ``.decode()` themselves.
    """
    env = dict(os.environ, LC_ALL="C", PYTHONIOENCODING="utf-8")
    if extra_env:
        env.update(extra_env)
    kw: dict = dict(capture_output=True, env=env, check=check, timeout=timeout)
    if text:
        kw["text"] = True
        kw["encoding"] = "utf-8"
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPTS / script), *map(str, args)],
        **kw,
    )


def read_json(proc_or_path: subprocess.CompletedProcess | Path | str) -> dict:
    """Parse JSON from a CompletedProcess stdout or a file.

    Handles both bytes-mode (default) and text-mode (``text=True``) results
    from :func:`run_cli`.
    """
    if isinstance(proc_or_path, subprocess.CompletedProcess):
        out = proc_or_path.stdout
        text = out if isinstance(out, str) else out.decode("utf-8")
    else:
        text = Path(proc_or_path).read_text(encoding="utf-8")
    return json.loads(text)


def rewrite_part(
    src: Path,
    dst: Path,
    part: str,
    transform: Callable[[bytes], bytes],
) -> None:
    """Copy *src* docx to *dst*, replacing *part* with ``transform(bytes)``.

    All other parts are copied byte-for-byte using the original
    :class:`~zipfile.ZipInfo`, so the only difference between *src* and
    *dst* is the transformed part.
    """
    with (
        zipfile.ZipFile(src) as zin,
        zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = transform(data)
            zout.writestr(item, data)


def make_png(path: Path, w: int = 2, h: int = 2) -> None:
    """Write a minimal valid PNG using only stdlib (no Pillow dependency)."""
    def chunk(tag: bytes, data: bytes) -> bytes:
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF))

    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * w for _ in range(h))
    path.write_bytes(
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def one_error_line(stderr: str | bytes) -> str:
    """Assert *stderr* contains exactly one non-empty line and return it."""
    if isinstance(stderr, bytes):
        stderr = stderr.decode("utf-8", "replace")
    lines = [ln for ln in stderr.strip().splitlines() if ln.strip()]
    assert len(lines) == 1, (
        f"expected one line on stderr, got {len(lines)}: {stderr}"
    )
    return lines[0]


METADATA_FINGERPRINT = "metadata-fingerprint"
BARE_SCRIPT_MARKER = "bare-script-marker"


#: Warnings that are **true findings** on the read-only ``_smoke`` fixtures.
#:
#: Both are produced by documents this chain wrote itself, so both are correct
#: observations about those files rather than false positives.  Tests that pin
#: "no *other* finding on this document" filter exactly these two and nothing
#: else; every other code still turns a test red on sight.
KNOWN_FIXTURE_WARNINGS = frozenset({METADATA_FINGERPRINT, BARE_SCRIPT_MARKER})


def clean_issues(rep: dict) -> list:
    """``rep["issues"]`` minus the warnings that are true of *every* fixture.

    The suite's fixtures are written by python-docx, and the ``_smoke`` corpus
    is this chain's own output, so every one of them carries the template
    fingerprints and now earns that one (honest) warning.  Tests that pin "no
    *other* finding on this document" filter it out rather than scrubbing each
    fixture: scrubbing would change the starting point those tests were built
    on, and the warning has its own tests - ``test_docx_validate.py`` section 5
    and ``test_renderer_of.py`` section 4.

    ``bare-script-marker`` (P43-B) joins it for the same reason, and the filter
    is deliberately the *same* one rather than a per-file allowance:
    ``_smoke/in.docx`` really does hold ``i_{L}(0^{+}) = i_{L}(0^{-})`` as body
    text, so the warning is a correct finding about a read-only fixture that
    cannot be repaired here.  Its own tests are
    ``tests/test_validate_bare_scripts.py``, which builds fresh documents and
    never calls this helper - so a regression in the check still fails loudly
    there, while these long-standing "this document is otherwise clean" tests
    keep pinning what they were written to pin.

    Do not add a code here because it is inconvenient: a code belongs in this
    set only when the finding is **true** of the fixture and the fixture is
    read-only.
    """
    return [i for i in rep["issues"]
            if i["code"] not in KNOWN_FIXTURE_WARNINGS]
