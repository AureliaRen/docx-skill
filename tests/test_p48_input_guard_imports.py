# -*- coding: utf-8 -*-
"""P48-OPT-IMPORTS: stdlib-only input guards without a python-docx cold start."""
from __future__ import annotations

import ast
import importlib
import json
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

LEAF = SCRIPTS / "docx_input.py"
LIGHT = {
    "docx_footer": SCRIPTS / "docx_footer.py",
    "fix_fonts": SCRIPTS / "fix_fonts.py",
    "merge_docs": SCRIPTS / "merge_docs.py",
    "docx_pack": SCRIPTS / "docx_pack.py",
    "docx_template": SCRIPTS / "docx_template.py",
}


def _executed_import_roots(path: Path) -> set[str]:
    """Root module names imported while executing *path* (not inside a def)."""
    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    roots: set[str] = set()

    def walk(stmts):
        for node in stmts:
            if isinstance(node, ast.Import):
                roots.update(alias.name.split(".")[0] for alias in node.names)
            elif isinstance(node, ast.ImportFrom):
                if node.level == 0 and node.module:
                    roots.add(node.module.split(".")[0])
            elif isinstance(node, ast.If):
                walk(node.body)
                walk(node.orelse)
            elif isinstance(node, ast.Try):
                walk(node.body)
                for h in node.handlers:
                    walk(h.body)
                walk(node.orelse)
                walk(node.finalbody)
            elif isinstance(node, (ast.With, ast.For, ast.While)):
                walk(node.body)
                walk(getattr(node, "orelse", []))
            # FunctionDef / ClassDef bodies do not execute on import.
    walk(tree.body)
    return roots


def _import_closure(start: str):
    """Top-level import closure via local sibling modules, plus external roots."""
    stdlib = set(sys.stdlib_module_names) | {"__future__"}
    seen: set[str] = set()
    external: set[str] = set()

    def visit(mod: str):
        if mod in seen:
            return
        path = SCRIPTS / (mod + ".py")
        if not path.is_file():
            return
        seen.add(mod)
        for root in _executed_import_roots(path):
            if root in stdlib:
                continue
            if (SCRIPTS / (root + ".py")).is_file():
                visit(root)
            else:
                external.add(root)

    visit(start)
    return seen, external


def test_leaf_is_stdlib_only_and_has_no_cli_guard() -> None:
    source = LEAF.read_text(encoding="utf-8")
    tree = ast.parse(source, filename=str(LEAF))
    stdlib = set(sys.stdlib_module_names) | {"__future__"}
    roots = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            roots.update(a.name.split(".")[0] for a in node.names)
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            roots.add(node.module.split(".")[0])
    assert roots <= stdlib, f"leaf gained non-stdlib imports: {roots - stdlib}"
    assert roots == {"__future__", "os", "zipfile"}
    assert not re.search(r"if\s+__name__\s*==", source), "pure library must not be a CLI"
    assert not _import_closure("docx_input")[1]


@pytest.mark.parametrize("module", sorted(LIGHT))
def test_light_cli_static_import_closure_excludes_python_docx(module: str) -> None:
    seen, external = _import_closure(module)
    assert module in seen and "docx_read" not in seen
    assert external.isdisjoint({"docx", "opc", "typing_extensions"}), external
    # docx_pack is the only one that reaches no XML binding; the other four
    # legitimately keep lxml through docx_utils (the measured boundary).
    if module == "docx_pack":
        assert "lxml" not in external
        assert external <= {"defusedxml"}
    else:
        assert "lxml" in external
        assert external <= {"defusedxml", "lxml"}


def test_docx_read_reexports_the_same_guard_objects() -> None:
    import docx_input
    import docx_read

    assert docx_read.InputError is docx_input.InputError
    assert docx_read._check_input is docx_input._check_input
    assert callable(docx_read._open_document), "_open_document stays owned by docx_read"
    for name in LIGHT:
        mod = importlib.import_module(name)
        assert mod.InputError is docx_input.InputError
        assert mod._check_input is docx_input._check_input


IMPORT_PROBE = r"""
import importlib, json, pathlib, sys
scripts = pathlib.Path(sys.argv[1]).resolve()
sys.path.insert(0, str(scripts))
before = set(sys.modules)
importlib.import_module(sys.argv[2])
third = {}
for name in sorted(set(sys.modules) - before):
    mod = sys.modules.get(name)
    f = getattr(mod, "__file__", None)
    if not f: continue
    parts = pathlib.Path(f).resolve().parts
    if "site-packages" in parts or "dist-packages" in parts:
        third.setdefault(name.split(".")[0], []).append(name)
print(json.dumps({
    "third": third,
    "docx_package": third.get("docx", []),
    "opc_package": [
        n for n in sum(third.values(), [])
        if n == "opc" or n.startswith("opc.")
    ],
}))
"""


def _runtime_imports(module: str) -> dict:
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", "-B", "-c", IMPORT_PROBE, str(SCRIPTS), module],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False,
    )
    assert proc.returncode == 0, proc.stderr
    return json.loads(proc.stdout.strip().splitlines()[-1])


def test_leaf_runtime_import_adds_no_third_party_packages() -> None:
    assert _runtime_imports("docx_input")["third"] == {}


@pytest.mark.parametrize("module", sorted(LIGHT))
def test_light_cli_runtime_import_does_not_load_docx_lxml_or_opc(module: str) -> None:
    loaded = _runtime_imports(module)
    roots = set(loaded["third"])
    assert loaded["docx_package"] == [], f"{module} still imports python-docx: {loaded['docx_package']}"
    assert loaded["opc_package"] == []
    assert (
        roots.isdisjoint({"docx", "lxml", "opc", "typing_extensions"})
        if module == "docx_pack"
        else roots.isdisjoint({"docx", "opc", "typing_extensions"})
    )
    if module == "docx_pack":
        assert roots <= {"defusedxml"}, roots
    else:
        assert "lxml" in roots, "probe should still see the retained lxml binding"
        assert roots <= {"defusedxml", "lxml"}, roots


@pytest.fixture(params=["missing", "directory", "non-zip"])
def missed_input(request, tmp_path: Path):
    kind = request.param
    if kind == "missing":
        path = tmp_path / "missing data.docx"
        wording = "no such file"
    elif kind == "directory":
        path = tmp_path / "dir with space.docx"
        path.mkdir()
        wording = "not a file"
    else:
        path = tmp_path / "renamed.docx"
        path.write_text("not zip data", encoding="utf-8")
        wording = "not a ZIP package"
    return kind, path, wording


def test_leaf_miss_messages_and_identity(missed_input, tmp_path: Path) -> None:
    import docx_input

    kind, path, wording = missed_input
    expected = f"--path {path}: no such file" if kind == "missing" else f"{wording}: {path}"
    with pytest.raises(docx_input.InputError) as caught:
        docx_input._check_input(str(path))
    assert type(caught.value) is docx_input.InputError
    assert str(caught.value) == expected
    good_zip = tmp_path / "any.zip"
    with zipfile.ZipFile(good_zip, "w") as zf:
        zf.writestr("x.txt", "x")
    assert docx_input._check_input(str(good_zip)) is None, "only the three cheap guards belong here"


CLI_MISS = {
    "docx_footer": lambda p, out: ["check", str(p)],
    "fix_fonts": lambda p, out: [str(p)],
    "merge_docs": lambda p, out: [str(p), str(p), str(out)],
    "docx_template": lambda p, out: ["extract", str(p), "-o", str(out)],
}


@pytest.mark.parametrize("cli", sorted(CLI_MISS))
def test_light_cli_miss_contract_is_unchanged(cli: str, missed_input, tmp_path: Path) -> None:
    kind, path, wording = missed_input
    out = tmp_path / ("out-" + cli + "-" + kind + (".json" if cli == "docx_template" else ".docx"))
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", "-B", str(LIGHT[cli]), *CLI_MISS[cli](path, out)],
        cwd=str(tmp_path), capture_output=True, text=True, encoding="utf-8", env=env, check=False,
    )
    assert proc.returncode == 2, (proc.stdout, proc.stderr)
    assert proc.stdout == ""
    lines = [line for line in proc.stderr.splitlines() if line.strip()]
    assert len(lines) == 1, proc.stderr
    raw = f"--path {path}: no such file" if kind == "missing" else f"{wording}: {path}"
    expected = "error: " + (raw.replace("--path ", "", 1) if cli in {"fix_fonts", "docx_template"} else raw)
    assert lines[0] == expected
    assert not out.exists(), "guard must refuse before creating output"


def test_docx_pack_library_miss_raises_the_same_type_without_creating_output(missed_input, tmp_path: Path) -> None:
    import docx_input
    import docx_pack

    kind, path, wording = missed_input
    expected = f"--path {path}: no such file" if kind == "missing" else f"{wording}: {path}"
    out = tmp_path / "unpacked-out"
    with pytest.raises(docx_pack.InputError) as caught:
        docx_pack.unpack(path, out)
    assert caught.type is docx_input.InputError
    assert str(caught.value) == expected
    assert not out.exists()


def test_merge_lazy_open_document_still_rejects_a_bare_zip_as_word_package(tmp_path: Path) -> None:
    bare = tmp_path / "bare zip.docx"
    with zipfile.ZipFile(bare, "w") as zf:
        zf.writestr("foo.txt", "bar")
    out = tmp_path / "merged.docx"
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", "-B", str(LIGHT["merge_docs"]), str(bare), str(bare), str(out)],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False,
    )
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    assert proc.stderr.strip() == f"error: not a Word package: {bare}"
    assert not out.exists()
