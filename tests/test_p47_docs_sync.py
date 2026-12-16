"""Public documentation sync guards for CLI inventory and usage wording."""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def _read(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8")


def _run_help(*args: str) -> str:
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", *args],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    )
    return proc.stdout


def test_readme_docx_edit_lists_every_help_subcommand() -> None:
    help_text = _run_help("scripts/docx_edit.py", "--help")
    match = re.search(r"usage: docx_edit\.py\s+\[\-h\]\s+\{([^{}]+)\}", help_text)
    assert match, "docx_edit --help must expose its subcommand set"
    commands = {part.strip() for part in match.group(1).split(",") if part.strip()}
    assert len(commands) == 11 and "meta" in commands
    for rel in ("README.md", "README.zh-CN.md"):
        rows = [line for line in _read(rel).splitlines() if line.startswith("| `docx_edit.py` |")]
        assert len(rows) == 1, f"{rel}: expected one docx_edit script row"
        tokens = set(re.findall(r"`([^`]+)`", rows[0]))
        missing = commands - tokens
        assert not missing, f"{rel}: docx_edit row omits {sorted(missing)}"


def test_numbering_index_wording_matches_apply_help_and_both_skills() -> None:
    help_text = _run_help("scripts/docx_numbering.py", "apply", "--help")
    flat_help = " ".join(help_text.split())
    assert ("all body paragraphs are counted first, then table-cell paragraphs "
            "in table traversal order (not XML document order); indices include "
            "both body and table paragraphs") in flat_help
    en = _read("SKILL.md")
    zh = _read("SKILL.zh-CN.md")
    assert "all body paragraphs come first, then the" in en
    assert "table-cell paragraphs in table traversal order" in en
    assert "never interleaved by XML document position" in en
    assert "先数全部正文段落，再按表格遍历顺序数表格单元格段落" in zh
    assert "不是 XML 文档顺序" in zh
    for rel in ("README.md", "README.zh-CN.md"):
        assert "按文档顺序" not in _read(rel), f"{rel}: stale numbering phrase"
