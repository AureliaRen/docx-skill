# -*- coding: utf-8 -*-
"""One authority for the braced WordprocessingML namespace.

``docx_utils.W`` is the **bare** URI
(``http://schemas.openxmlformats.org/wordprocessingml/2006/main``) because it
feeds ``wtag()`` and the ``xmlns:w`` registration.  A second spelling of that
same namespace — the **braced** form ``{http://…/main}`` — used to be
hand-typed in two scripts:

=================================  ==================================
site                               what it carried
=================================  ==================================
``fix_zoom.py`` (module level)     ``W = "{…}"``
``linear_to_latex.py:23``          the identical bytes, typed again
=================================  ==================================

Two copies of a URI do not drift loudly.  One edit (a version bump, a stray
character) fixes one script and leaves the other on the old namespace, and
every ``ElementTree.find`` tag built from it returns ``None`` with no error —
well-formed XML, silent wrong answer.  Same failure shape as an out-of-order
``w:rPr`` child: nothing reports anything.

So the fix is not "keep the two copies in sync" but "have one copy": both
scripts now do ``from docx_utils import W_BRACED as W`` and their call sites
are untouched.  These tests pin that:

* the authority *derives* the braced form from ``W`` instead of re-typing it;
* both scripts expose the **same object** as ``docx_utils.W_BRACED`` — an
  alias, not merely an equal string, which is what proves nothing was copied;
* a static, AST-based guard walks ``scripts/*.py`` so a third copy cannot
  appear.  AST rather than a text grep on purpose: the old form still appears
  legitimately in ``references/*.md``, in ``tests/`` fixtures, and inside
  ``docx_footer``'s function-local ``ns`` strings — none of which is a shared
  constant.
"""
from __future__ import annotations

import ast
import re
import sys
from collections import Counter
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_utils  # noqa: E402
import fix_zoom  # noqa: E402
import linear_to_latex  # noqa: E402

# Derived once, never re-typed — re-typing it here would defeat the point.
BRACED = docx_utils.W_BRACED

ALIAS_IMPORT = "from docx_utils import W_BRACED as W"

# The literal is still typed inside this function body.  ``docx_footer.py``
# belongs to a different ticket's write set, so it is not edited here; the
# allowlist only ratchets (a third copy anywhere fails, a removal does not).
ALLOWED_FUNCTION_LOCAL = {
    "docx_footer.py::_extract_default_font_name::ns": 2,
}


# ---------------------------------------------------------------------------
# 1. the authority derives the braced form
# ---------------------------------------------------------------------------

def test_w_stays_bare_and_w_braced_is_its_qualified_name_form():
    assert docx_utils.W == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    assert not docx_utils.W.startswith("{"), "W must stay the bare URI"
    assert docx_utils.W_BRACED == "{" + docx_utils.W + "}"
    assert docx_utils.W_BRACED[1:-1] == docx_utils.W


def test_w_braced_agrees_with_the_shared_tag_helper():
    """``wtag`` and ``W_BRACED`` are two derivations of one namespace."""
    assert docx_utils.wtag("zoom") == BRACED + "zoom"
    assert BRACED.startswith("{") and BRACED.endswith("}")


# ---------------------------------------------------------------------------
# 2. both scripts alias the authority instead of defining their own
# ---------------------------------------------------------------------------

def test_fix_zoom_aliases_the_authority_object():
    assert fix_zoom.W is docx_utils.W_BRACED


def test_linear_to_latex_aliases_the_authority_object():
    assert linear_to_latex.W is docx_utils.W_BRACED


@pytest.mark.parametrize("filename", ["fix_zoom.py", "linear_to_latex.py"])
def test_scripts_import_the_alias(filename):
    """Identity alone cannot tell ``as W`` from ``W = docx_utils.W_BRACED``."""
    source = (SCRIPTS / filename).read_text(encoding="utf-8")
    assert ALIAS_IMPORT in source


@pytest.mark.parametrize("filename", ["fix_zoom.py", "linear_to_latex.py"])
def test_scripts_no_longer_retype_the_literal(filename):
    """The definition form the ticket deleted, spelled as a line regex."""
    pattern = re.compile(r'^\s*W\s*=\s*["\']\{http://[^"\']*\}["\']\s*$', re.M)
    assert pattern.findall((SCRIPTS / filename).read_text(encoding="utf-8")) == []


# ---------------------------------------------------------------------------
# 3. static guard — no third copy anywhere under scripts/
# ---------------------------------------------------------------------------

def _is_braced_literal(node: ast.AST) -> bool:
    return (isinstance(node, ast.Constant) and isinstance(node.value, str)
            and node.value == BRACED)


def _scan_assignments(node: ast.AST, scope: str,
                      out: list[tuple[str, str, int]]) -> None:
    for child in ast.iter_child_nodes(node):
        if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            _scan_assignments(child, child.name, out)
            continue
        if isinstance(child, ast.Assign):
            for target in child.targets:
                if isinstance(target, ast.Name) and _is_braced_literal(child.value):
                    out.append((target.id, scope, child.lineno))
        if (isinstance(child, ast.AnnAssign) and child.value is not None
                and isinstance(child.target, ast.Name)
                and _is_braced_literal(child.value)):
            out.append((child.target.id, scope, child.lineno))
        _scan_assignments(child, scope, out)


def _braced_assignments() -> list[tuple[str, str, str, int]]:
    """``(file, scope, name, lineno)`` for every ``name = "{uri}"`` in scripts/."""
    found: list[tuple[str, str, str, int]] = []
    for target_file in sorted(SCRIPTS.glob("*.py")):
        hits: list[tuple[str, str, int]] = []
        tree = ast.parse(target_file.read_text(encoding="utf-8"))
        _scan_assignments(tree, "<module>", hits)
        found.extend((target_file.name, scope, name, lineno)
                     for name, scope, lineno in hits)
    return found


def test_no_module_level_constant_retypes_the_braced_uri():
    module_level = [(f, n, ln) for f, scope, n, ln in _braced_assignments()
                    if scope == "<module>"]
    assert module_level == [], (
        "define it once in docx_utils (W_BRACED) and alias it: %r" % (module_level,))


def test_nothing_under_scripts_defines_the_braced_uri_as_w():
    hits = [(f, scope, ln) for f, scope, n, ln in _braced_assignments() if n == "W"]
    assert hits == [], "these still define their own braced W: %r" % (hits,)


def test_remaining_function_local_literals_are_ratcheted():
    """Any new copy fails; removing one is fine (the allowlist only shrinks)."""
    found = Counter("%s::%s::%s" % (f, scope, n)
                    for f, scope, n, _ln in _braced_assignments())
    for key, count in found.items():
        allowed = ALLOWED_FUNCTION_LOCAL.get(key, 0)
        assert count <= allowed, (
            "%s now holds %d braced-URI literals, allowlist says %d; move the "
            "value into docx_utils.W_BRACED and alias it" % (key, count, allowed))


def test_guard_sees_the_literal_it_is_looking_for():
    """A guard that cannot see the pattern would pass on any input."""
    probe = ast.parse('X = {"a": 1}\nY = "' + BRACED + '"\n')
    hits: list[tuple[str, str, int]] = []
    _scan_assignments(probe, "<module>", hits)
    assert [h[0] for h in hits] == ["Y"]
