"""P47 documentation sync guards: current CI gate, CLI inventory, counts."""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

import pytest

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


def test_readme_current_ci_gate_matches_ci_yml() -> None:
    ci_path = ROOT / ".github/workflows/ci.yml"
    if not ci_path.is_file():
        pytest.skip(".github/workflows/ci.yml is not shipped in installed copies")
    ci = ci_path.read_text(encoding="utf-8")
    passed = re.search(r"^\s*MIN_PASSED\s*=\s*(\d+)\b", ci, re.M)
    ratio = re.search(r"^\s*SKIP_RATIO_NUM\s*,\s*SKIP_RATIO_DEN\s*=\s*(\d+)\s*,\s*(\d+)\b", ci, re.M)
    assert passed and ratio, "ci.yml gate constants must remain machine-readable"
    min_passed = int(passed.group(1))
    numerator, denominator = int(ratio.group(1)), int(ratio.group(2))
    assert (min_passed, numerator, denominator) == (3431, 1, 3)
    for rel in ("README.md", "README.zh-CN.md"):
        blocks = [b for b in re.split(r"\n\s*\n", _read(rel))
                  if "`ci.yml`" in b and "passed >=" in b and "skipped <=" in b]
        assert len(blocks) == 1, f"{rel}: expected one current non-table gate paragraph"
        gate = blocks[0]
        assert not gate.lstrip().startswith("|"), f"{rel}: history tables are not the current gate"
        assert f"passed >= {min_passed}" in gate, f"{rel}: MIN_PASSED drifted"
        if numerator == 1:
            expected = f"skipped <= collected / {denominator}"
        else:
            expected = f"skipped <= collected * {numerator} // {denominator}"
        assert expected in gate, f"{rel}: skip ratio drifted"
        assert "collected / 4" not in gate, f"{rel}: stale skip denominator survives outside history"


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


def test_documented_test_file_counts_match_the_tree() -> None:
    tests_dir = ROOT / "tests"
    modules = len(list(tests_dir.glob("test_*.py")))
    total = len(list(tests_dir.glob("*.py")))
    assert total == modules + 2, "only _helpers.py and _omml.py are non-test helpers"
    assert modules == 132 and total == 134
    assert f"holds {modules} `test_*.py` modules plus two shared helpers" in _read("README.md")
    assert f"({total} `.py` files in all)" in _read("README.md")
    assert f"`tests/` 里是 {modules} 个 `test_*.py` 模块加两个共享助手" in _read("README.zh-CN.md")
    assert f"共 {total} 个 `.py` 文件" in _read("README.zh-CN.md")
    third = _read("THIRD-PARTY-NOTICES.md")
    assert f"({total} files: {modules} `test_*.py` modules plus the" in third
    assert ("134 .py (132 test_*.py + _helpers.py and _omml.py helpers)"
            in _read("SKILL.md"))
    assert ("134 个 .py（132 个 test_*.py + _helpers.py 与 _omml.py 两个辅助）"
            in _read("SKILL.zh-CN.md"))
