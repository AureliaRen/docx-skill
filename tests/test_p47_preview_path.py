# -*- coding: utf-8 -*-
"""P47 preview-path regression: ``docx_preview --pdf`` must never overwrite its input.

The audit defect: ``docx_preview.py in.docx --pdf in.docx --json`` returned
``ok: true`` with exit 0 while the source DOCX had become a PDF.  The guard
added in ``scripts/docx_preview.py`` is pinned here at the CLI boundary:

* every alias spelling of the input -- the same string, relative vs absolute,
  a ``..`` detour, different case on a case-insensitive filesystem, a symlink
  (on either side), and a hard link -- is refused with exit 2, empty stdout and
  exactly one ``error:`` line; the whole temporary tree is byte-identical
  before and after, so no directory, PDF or temp artefact was written there;
* the refusal fires before the LibreOffice/PyMuPDF preconditions (the tests
  point ``SOFFICE_PATH`` at a missing file and still get 2, not 1), so the
  alias cases run on every host without a renderer;
* a normal distinct output path still produces a real PDF, the JSON report
  says ``ok: true``, and the input DOCX keeps its SHA256 and text.

Only the distinct-output end-to-end case needs LibreOffice + PyMuPDF and follows
the same honest skip gate as ``tests/test_docx_preview.py``.
"""
from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_preview as dp  # noqa: E402

SCRIPT = SCRIPTS / "docx_preview.py"
SENTINEL = "P47 ORIGINAL SENTINEL: 原稿不可被预览覆盖"


# --------------------------------------------------------------------- helpers
def run_cli(argv, cwd=None, env=None):
    """Run the real CLI in a subprocess with UTF-8 pipes (see preview tests)."""
    full_env = dict(os.environ)
    full_env["PYTHONIOENCODING"] = "utf-8"
    if env:
        for key, value in env.items():
            if value is None:
                full_env.pop(key, None)
            else:
                full_env[key] = value
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPT), *argv],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        env=full_env, cwd=str(cwd) if cwd else None)


def make_docx(path: Path) -> Path:
    """A real DOCX carrying a text sentinel that a PDF overwrite would erase."""
    from docx import Document

    doc = Document()
    doc.add_paragraph(SENTINEL)
    doc.save(str(path))
    return path


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def tree_snapshot(root: Path) -> dict:
    """Everything under *root*: kind, bytes hash, symlink target.  No writes."""
    entries = {}
    for path in sorted(root.rglob("*"), key=lambda p: p.relative_to(root).as_posix()):
        rel = path.relative_to(root).as_posix()
        if path.is_symlink():
            entries[rel] = ("symlink", os.readlink(path))
        elif path.is_dir():
            entries[rel] = ("dir",)
        else:
            entries[rel] = ("file", sha256_file(path), path.stat().st_size)
    return entries


def assert_refused(proc):
    """Exit 2, empty stdout, exactly one ``error:`` line, no traceback."""
    assert proc.returncode == 2, (proc.returncode, proc.stdout, proc.stderr)
    assert proc.stdout == "", "stdout must stay empty on a refusal"
    assert "Traceback" not in proc.stderr, proc.stderr
    lines = [line for line in proc.stderr.replace("\r", "").split("\n") if line]
    assert len(lines) == 1, lines
    assert lines[0].startswith("error:"), lines[0]
    assert "--pdf" in lines[0] and "input" in lines[0], lines[0]
    return lines[0]


def assert_still_original_docx(path: Path, digest: str) -> None:
    from docx import Document

    data = path.read_bytes()
    assert hashlib.sha256(data).hexdigest() == digest, "input bytes changed"
    assert data[:4] == b"PK\x03\x04", "input lost its ZIP/DOCX magic"
    text = "\n".join(p.text for p in Document(str(path)).paragraphs)
    assert SENTINEL in text, "original DOCX body is gone"


def assert_alias_refused(tmp_path: Path, argv):
    """Run a conflicting invocation and prove the whole tree stayed identical.

    ``SOFFICE_PATH`` points at a missing file on purpose: if the alias guard
    ran after the environment probes this would be exit 1, so exit 2 pins the
    refusal before the renderer is even looked up (no temp dir, no output).
    """
    before_tree = tree_snapshot(tmp_path)
    proc = run_cli(argv, cwd=tmp_path,
                   env={"SOFFICE_PATH": str(tmp_path / "missing-soffice.exe")})
    line = assert_refused(proc)
    assert tree_snapshot(tmp_path) == before_tree, "refusal wrote to the tree"
    return line


def make_symlink_or_skip(link: Path, target: Path) -> None:
    try:
        link.symlink_to(target)
    except OSError as exc:
        pytest.skip("symlink creation unavailable here: %s" % exc)


def make_directory_junction_or_skip(link: Path, target_dir: Path) -> None:
    """An OS-level directory alias that needs no symlink privilege on Windows."""
    if os.name == "nt":
        try:
            import _winapi

            _winapi.CreateJunction(str(target_dir), str(link))
        except (ImportError, AttributeError, OSError) as exc:
            pytest.skip("directory junction creation unavailable here: %s" % exc)
        return
    try:
        link.symlink_to(target_dir, target_is_directory=True)
    except OSError as exc:
        pytest.skip("directory symlink creation unavailable here: %s" % exc)


# -------------------------------------------------------------- same/relative
def test_same_string_refused_and_input_bytes_unchanged(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    digest = sha256_file(src)
    line = assert_alias_refused(tmp_path, [str(src), "--pdf", str(src), "--json"])
    assert "same file" in line
    assert_still_original_docx(src, digest)


def test_relative_input_absolute_output_refused(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, ["in.docx", "--pdf", str(src), "--json"])
    assert_still_original_docx(src, digest)


def test_absolute_input_relative_output_refused(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, [str(src), "--pdf", "in.docx", "--json"])
    assert_still_original_docx(src, digest)


def test_dotdot_spelling_refused(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    (tmp_path / "sub").mkdir()
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, [str(src), "--pdf", "sub/../in.docx", "--json"])
    assert_still_original_docx(src, digest)


# -------------------------------------------------------------------- case-fold
def test_case_variant_refused_on_case_insensitive_filesystem(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    other_spelling = tmp_path / "IN.DOCX"
    if not other_spelling.exists() or not os.path.samefile(src, other_spelling):
        pytest.skip("filesystem is case-sensitive; case variant is another file")
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, [str(src), "--pdf", str(other_spelling), "--json"])
    assert_still_original_docx(src, digest)


# ---------------------------------------------------------------------- symlink
def test_symlink_target_pointing_at_input_refused(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    alias = tmp_path / "alias.docx"
    make_symlink_or_skip(alias, src)
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, [str(src), "--pdf", str(alias), "--json"])
    assert alias.is_symlink(), "the alias symlink itself was replaced"
    assert os.path.samefile(alias, src)
    assert_still_original_docx(src, digest)


def test_input_reached_through_symlink_refused(tmp_path):
    real = make_docx(tmp_path / "real.docx")
    alias_input = tmp_path / "input-link.docx"
    make_symlink_or_skip(alias_input, real)
    digest = sha256_file(real)
    assert_alias_refused(tmp_path, [str(alias_input), "--pdf", str(real), "--json"])
    assert alias_input.is_symlink() and os.path.samefile(alias_input, real)
    assert_still_original_docx(real, digest)


@pytest.mark.parametrize("junction_side", ["as_input", "as_output"])
def test_directory_junction_alias_refused(tmp_path, junction_side):
    """A junction/reparse point is a real path alias; Windows lets any user make one."""
    real_dir = tmp_path / "real"
    real_dir.mkdir()
    src = make_docx(real_dir / "in.docx")
    junction = tmp_path / "junction"
    make_directory_junction_or_skip(junction, real_dir)
    alias = junction / "in.docx"
    assert alias.exists() and os.path.samefile(src, alias)
    assert Path(alias).resolve() == src.resolve()
    digest = sha256_file(src)
    before_real = tree_snapshot(real_dir)
    before_top = sorted(p.name for p in tmp_path.iterdir())
    if junction_side == "as_input":
        argv = [str(alias), "--pdf", str(src), "--json"]
    else:
        argv = [str(src), "--pdf", str(alias), "--json"]
    proc = run_cli(argv, cwd=tmp_path,
                   env={"SOFFICE_PATH": str(tmp_path / "missing-soffice.exe")})
    line = assert_refused(proc)
    assert "same file" in line
    assert tree_snapshot(real_dir) == before_real, "refusal wrote to the input tree"
    assert sorted(p.name for p in tmp_path.iterdir()) == before_top
    assert junction.is_dir() and alias.exists() and os.path.samefile(src, alias)
    assert_still_original_docx(src, digest)


# --------------------------------------------------------------------- hardlink
def test_hardlink_target_refused_and_both_names_untouched(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    alias = tmp_path / "hardlink.docx"
    try:
        os.link(src, alias)
    except OSError as exc:
        pytest.skip("hard-link creation unavailable here: %s" % exc)
    assert os.path.samefile(src, alias)
    digest = sha256_file(src)
    assert_alias_refused(tmp_path, [str(src), "--pdf", str(alias), "--json"])
    # Replacing the hard-link directory entry with the PDF would keep src
    # intact yet silently break this alias; samefile + snapshot pin that too.
    assert os.path.samefile(src, alias), "hard link was split/replaced"
    assert_still_original_docx(src, digest)


# ----------------------------------------------------------- both checks at work
def test_normalized_realpath_catches_alias_without_samefile(monkeypatch, tmp_path):
    """The canonical-spelling branch stands on its own, not on samefile."""
    src = make_docx(tmp_path / "in.docx")
    monkeypatch.chdir(tmp_path)

    def unavailable(*args, **kwargs):
        raise OSError("samefile intentionally unavailable in this probe")

    monkeypatch.setattr(dp.os.path, "samefile", unavailable)
    assert dp._same_file_alias("in.docx", str(src.resolve())) is True


# ------------------------------------------------------- distinct path end-to-end
needs_render = pytest.mark.skipif(
    dp.py_mupdf_reason() is not None or dp.find_soffice()[0] is None,
    reason="needs LibreOffice + PyMuPDF (absent on the CI runners)")


@needs_render
def test_distinct_output_still_writes_valid_pdf_and_keeps_input(tmp_path):
    src = make_docx(tmp_path / "in.docx")
    digest = sha256_file(src)
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    out = out_dir / "in.pdf"
    # A pre-existing, unrelated target may still be overwritten legitimately.
    out.write_bytes(b"stale unrelated output")
    proc = run_cli([str(src), "--pdf", str(out), "--json"])
    assert proc.returncode == 0, (proc.returncode, proc.stdout, proc.stderr)
    assert "Traceback" not in proc.stderr
    report = json.loads(proc.stdout)
    assert report["ok"] is True
    assert report["input"] == str(src.resolve())
    assert report["pdf"]["kept"] is True
    assert report["pdf"]["path"] == str(out.resolve())
    assert report["pdf"]["page_count"] == dp.pdf_page_count(out) >= 1
    assert out.read_bytes()[:5] == b"%PDF-", "output is not a PDF"
    assert report["pdf"]["bytes"] == out.stat().st_size
    assert not os.path.samefile(src, out)
    assert_still_original_docx(src, digest)

