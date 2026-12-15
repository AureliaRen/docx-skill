# -*- coding: utf-8 -*-
"""pdf_export.ps1 的 -UpdateFields 开关（反馈 #3）。

三层：
1. 静态约束：param 默认 $false、默认路径只读不更新、-UpdateFields 分支更新域并
   Save 回原 docx、异常不吞、finally 清理 COM、导出仍保持两参。
2. 语法：用本机可用的 PowerShell（5.1 / 7）跑 Language.Parser.ParseFile，不执行脚本。
3. 真机集成（@pytest.mark 由 fixture 控制 skip）：无 Windows、无 PowerShell 或无
   Microsoft Word COM 时跳过，不作为 CI 硬依赖。真机验证默认不改原 docx 字节、
   -UpdateFields 写回正文/表格/页眉/页脚/多节 NextStoryRange 的字段缓存，以及
   只读文件上失败会抛错、不产出 PDF、原文件不动、COM 进程正常退出。
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
SCRIPT = SCRIPTS / "pdf_export.ps1"
RAW_SRC = SCRIPT.read_text(encoding="utf-8")


# --------------------------------------------------------------------- helpers
def _skip_quoted(src: str, i: int) -> int:
    """从引号位置跳到字符串结束后的下标（PowerShell：单引号双写、双引号反引号转义）。"""
    quote = src[i]
    i += 1
    while i < len(src):
        ch = src[i]
        if quote == "'":
            if ch == "'":
                if i + 1 < len(src) and src[i + 1] == "'":
                    i += 2
                    continue
                return i + 1
        else:
            if ch == "`" and i + 1 < len(src):
                i += 2
                continue
            if ch == '"':
                return i + 1
        i += 1
    raise AssertionError("unterminated PowerShell string")


def _strip_comments(src: str) -> str:
    """去掉 # 行注释（不碰引号里的 #），让静态断言只看代码本体。"""
    out = []
    i = 0
    n = len(src)
    while i < n:
        ch = src[i]
        if ch in ("'", '"'):
            j = _skip_quoted(src, i)
            out.append(src[i:j])
            i = j
            continue
        if ch == "#":
            while i < n and src[i] != "\n":
                i += 1
            continue
        out.append(ch)
        i += 1
    return "".join(out)


CODE = _strip_comments(RAW_SRC)


def _matching(src: str, start: int, open_ch: str, close_ch: str) -> int:
    assert src[start] == open_ch
    depth = 0
    i = start
    while i < len(src):
        ch = src[i]
        if ch in ("'", '"'):
            i = _skip_quoted(src, i)
            continue
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return i
        i += 1
    raise AssertionError("unbalanced %s%s" % (open_ch, close_ch))


def _param_block() -> str:
    m = re.search(r"\bparam\s*\(", CODE)
    assert m, "param block missing"
    open_paren = m.end() - 1
    close_paren = _matching(CODE, open_paren, "(", ")")
    return CODE[open_paren + 1:close_paren]


def _update_branch_bounds():
    m = re.search(r"if\s*\(\s*\$UpdateFields\s*\)\s*\{", CODE)
    assert m, "if ($UpdateFields) { ... } branch missing"
    open_brace = m.end() - 1
    close_brace = _matching(CODE, open_brace, "{", "}")
    return open_brace, close_brace


def _update_branch() -> str:
    a, b = _update_branch_bounds()
    return CODE[a + 1:b]


def _else_branch() -> str:
    _, close_brace = _update_branch_bounds()
    m = re.match(r"\s*else\s*\{", CODE[close_brace + 1:])
    assert m, "else branch expected right after if ($UpdateFields)"
    open_brace = close_brace + 1 + m.end() - 1
    end = _matching(CODE, open_brace, "{", "}")
    return CODE[open_brace + 1:end]


def _finally_block() -> str:
    m = re.search(r"\bfinally\s*\{", CODE)
    assert m, "finally block missing"
    open_brace = m.end() - 1
    end = _matching(CODE, open_brace, "{", "}")
    return CODE[open_brace + 1:end]


def _powershell_candidates():
    """本机可用的 PowerShell（优先 pwsh 7，再到 Windows PowerShell 5.1），按真实路径去重。"""
    found = []
    seen = set()
    for label, exe in (("pwsh", "pwsh"), ("windows-powershell", "powershell")):
        path = shutil.which(exe)
        if not path:
            continue
        key = os.path.normcase(os.path.realpath(path))
        if key in seen:
            continue
        seen.add(key)
        found.append((label, path))
    return found


POWERSHELLS = _powershell_candidates()


# =============================================================== 1. static
class TestStaticContract:
    def test_script_is_utf8_lf_without_bom(self):
        blob = SCRIPT.read_bytes()
        assert not blob.startswith(b"\xef\xbb\xbf"), "script must stay UTF-8 without BOM"
        assert b"\r\n" not in blob, "script must stay LF"
        blob.decode("utf-8")

    def test_param_block_has_optional_update_fields_switch_default_false(self):
        block = _param_block()
        assert re.search(r"\[switch\]\s*\$UpdateFields\b", block)
        assert re.search(r"\[switch\]\s*\$UpdateFields\s*=\s*\$false\b", block)
        # 不应被 Mandatory 包住；它是可选开关
        assert not re.search(
            r"\[Parameter\([^\]]*Mandatory[^\]]*\)\]\s*\[switch\]\s*\$UpdateFields",
            block,
            re.IGNORECASE,
        )

    def test_update_fields_branch_exists_and_updates_fields_before_save(self):
        branch = _update_branch()
        assert "$doc.Fields.Update()" in branch
        assert "$doc.Save()" in branch
        assert branch.index("$doc.Fields.Update()") < branch.index("$doc.Save()")
        # Save 必须早于导出；导出调用留在公共路径，仍是两参
        assert CODE.index("$doc.Save()") < CODE.index("ExportAsFixedFormat($pdfFull, 17)")
        assert re.findall(r"ExportAsFixedFormat\(([^)]*)\)", CODE) == ["$pdfFull, 17"]

    def test_update_branch_covers_other_story_ranges_and_linked_stories(self):
        branch = _update_branch()
        assert "$doc.StoryRanges" in branch
        assert "NextStoryRange" in branch
        assert "$story.Fields.Update()" in branch
        assert "$next.Fields.Update()" in branch
        assert "$null -ne $next" in branch
        assert "$story.Fields.Count -gt 0" in branch
        assert "$next.Fields.Count -gt 0" in branch
        # 正文先由 Document.Fields.Update 全覆盖，遍历时跳过 StoryType=1 重复更新
        assert "$story.StoryType -ne 1" in branch

    def test_read_only_argument_switches_with_update_fields(self):
        branch = _update_branch()
        other = _else_branch()
        assert "$word.Documents.Open($docxFull, $false, $false)" in branch
        assert "$word.Documents.Open($docxFull, $false, $true)" in other
        calls = re.findall(
            r"Documents\.Open\(\s*\$docxFull\s*,\s*\$false\s*,\s*(\$\w+)\s*\)", CODE
        )
        assert calls == ["$false", "$true"]

    def test_default_else_branch_is_read_only_without_update_or_save(self):
        other = _else_branch()
        assert "$word.Documents.Open($docxFull, $false, $true)" in other
        assert "Fields.Update" not in other
        assert ".Save(" not in other

    def test_fields_update_and_save_are_inside_update_branch_only(self):
        branch = _update_branch()
        without = CODE.replace(branch, "", 1)
        assert "Fields.Update" not in without
        assert "$doc.Save()" not in without
        # 更新/保存失败必须向上抛：分支内不得有 try/catch 吞异常
        assert not re.search(r"\b(try|catch)\b", branch, re.IGNORECASE)
        # 只读打开（文件带只读属性等）提前抛错，不进入更新/Save
        assert "if ($doc.ReadOnly)" in branch
        assert branch.index("if ($doc.ReadOnly)") < branch.index("$doc.Fields.Update()")
        assert "throw " in branch

    def test_update_fields_prints_explicit_original_docx_updated_notice(self):
        branch = _update_branch()
        assert re.search(
            r'Write-Host\s+"[^"]*original docx updated[^"]*\$docxFull[^"]*"', branch
        )
        # 提示必须在 Save 成功之后
        assert branch.index("$doc.Save()") < branch.index("original docx updated")

    def test_finally_closes_without_saving_quits_and_releases_com(self):
        block = _finally_block()
        assert "$doc.Close($false)" in block
        assert "$word.Quit()" in block
        assert block.count("ReleaseComObject") == 2
        # Close 永远 false：默认不保存；-UpdateFields 已显式 Save
        assert re.findall(r"\.Close\((\$\w+)\)", CODE) == ["$false"]
        assert re.findall(r"\.Close\((\$\w+)\)", block) == ["$false"]

    def test_header_comment_documents_usage_side_effects_and_default_limitation(self):
        m = re.search(r"(?m)^param\s*\(", RAW_SRC)
        assert m, "param block missing"
        header = RAW_SRC[:m.start()]
        assert "-UpdateFields" in header
        assert "语义与副作用" in header
        assert "已知限制" in header
        assert "只读打开：不更新域、不 Save" in header
        assert "原地写回原 docx" in header
        assert "副作用：原文件会被修改" in header
        assert "备份" in header
        assert "StoryRanges" in header
        assert "页眉/页脚" in header
        assert "PowerShell 5.1 / 7" in header


# =========================================================== 2. parser syntax
@pytest.mark.parametrize(
    "label,shell",
    POWERSHELLS or [("none", None)],
    ids=[label for label, _ in (POWERSHELLS or [("none", None)])],
)
def test_script_parses_with_powershell_parser(label, shell):
    if shell is None:
        pytest.skip("PowerShell (pwsh / powershell) not found")
    quoted = str(SCRIPT).replace("'", "''")
    command = (
        "$tokens = $null; $errors = $null; "
        "$null = [System.Management.Automation.Language.Parser]::ParseFile("
        "'" + quoted + "', [ref]$tokens, [ref]$errors); "
        "if ($errors -and $errors.Count -gt 0) { "
        "$errors | ForEach-Object { Write-Output ('PARSE_ERROR: ' + $_.Message) }; exit 1 }; "
        "Write-Output ('PARSE_OK tokens=' + $tokens.Count)"
    )
    proc = subprocess.run(
        [shell, "-NoProfile", "-NonInteractive", "-Command", command],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=60,
    )
    assert proc.returncode == 0, "%s parser failed:\n%s\n%s" % (
        label, proc.stdout, proc.stderr
    )
    assert "PARSE_OK" in proc.stdout, "%s parser produced no PARSE_OK:\n%s\n%s" % (
        label, proc.stdout, proc.stderr
    )
    assert "PARSE_ERROR" not in proc.stdout


# ====================================================== 3. integration (skippable)
STALE_MARKERS = (
    "STALE_BODY_77",
    "STALE_CELL_66",
    "STALE_HEADER_88",
    "STALE_FOOTER_99",
    "STALE_HEADER2_44",
    "STALE_FOOTER2_55",
)


@pytest.fixture(scope="module")
def word_available():
    if sys.platform != "win32":
        pytest.skip("Word COM integration tests are Windows-only")
    if not POWERSHELLS:
        pytest.skip("PowerShell (pwsh / powershell) not found")
    shell = POWERSHELLS[0][1]
    probe = (
        "$ErrorActionPreference = 'Stop'; $w = $null; try { "
        "$w = New-Object -ComObject Word.Application; $w.Visible = $false; "
        "Write-Output ('WORD_OK ' + $w.Version) "
        "} catch { Write-Error $_; exit 1 } finally { "
        "if ($w) { try { $w.Quit() } catch {}; "
        "try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch {} } }"
    )
    try:
        proc = subprocess.run(
            [shell, "-NoProfile", "-NonInteractive", "-Command", probe],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
        )
    except (OSError, subprocess.TimeoutExpired):
        pytest.skip("Word COM probe failed or timed out")
    if proc.returncode != 0 or "WORD_OK" not in proc.stdout:
        pytest.skip("Microsoft Word COM is not available: %s" % (proc.stdout + proc.stderr))
    return True


def _add_simple_field(paragraph, instr: str, stale: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = stale
    run.append(text)
    fld.append(run)
    paragraph._p.append(fld)


def _build_field_fixture(path: Path) -> None:
    """正文/表格用 SEQ，页眉页脚用 AUTHOR/TITLE（两节、各节独立），缓存故意写旧。"""
    from docx import Document

    doc = Document()
    doc.core_properties.author = "Probe Author"
    doc.core_properties.title = "Probe Title"

    body = doc.add_paragraph("Body before ")
    _add_simple_field(body, " SEQ ProbeBody \\* ARABIC ", "STALE_BODY_77")
    body.add_run(" after.")

    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0).paragraphs[0]
    cell.text = "Cell before "
    _add_simple_field(cell, " SEQ ProbeCell \\* ARABIC ", "STALE_CELL_66")

    section1 = doc.sections[0]
    hp1 = section1.header.paragraphs[0]
    hp1.text = "Header before "
    _add_simple_field(hp1, " AUTHOR ", "STALE_HEADER_88")
    fp1 = section1.footer.paragraphs[0]
    fp1.text = "Footer before "
    _add_simple_field(fp1, " TITLE ", "STALE_FOOTER_99")

    section2 = doc.add_section()
    doc.add_paragraph("Second section")
    section2.header.is_linked_to_previous = False
    hp2 = section2.header.paragraphs[0]
    hp2.text = "Header2 before "
    _add_simple_field(hp2, " AUTHOR ", "STALE_HEADER2_44")
    section2.footer.is_linked_to_previous = False
    fp2 = section2.footer.paragraphs[0]
    fp2.text = "Footer2 before "
    _add_simple_field(fp2, " TITLE ", "STALE_FOOTER2_55")

    doc.save(str(path))


def _xml_parts(path: Path):
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            if name.startswith("word/") and name.endswith(".xml"):
                yield name, z.read(name).decode("utf-8")


def _w_texts(xml: str):
    return re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", xml)


def _run_export(shell: str, docx: Path, pdf: Path, update_fields: bool = False):
    cmd = [
        shell,
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(SCRIPT),
        "-DocxPath",
        str(docx),
        "-PdfPath",
        str(pdf),
    ]
    if update_fields:
        cmd.append("-UpdateFields")
    return subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )


SHELL_CASES = POWERSHELLS or [("none", None)]


@pytest.mark.parametrize("label,shell", SHELL_CASES, ids=[x[0] for x in SHELL_CASES])
def test_integration_default_export_is_read_only_and_leaves_docx_byte_identical(
    word_available, tmp_path, label, shell
):
    if shell is None:
        pytest.skip("PowerShell not found")
    docx = tmp_path / "default.docx"
    pdf = tmp_path / "default.pdf"
    _build_field_fixture(docx)
    before = docx.read_bytes()
    assert all(m.encode("ascii") in b"".join(data.encode() for _, data in _xml_parts(docx)) for m in STALE_MARKERS)

    proc = _run_export(shell, docx, pdf, update_fields=False)

    assert proc.returncode == 0, "%s default export failed:\n%s\n%s" % (
        label, proc.stdout, proc.stderr
    )
    assert "exported OK" in proc.stdout
    assert "original docx updated" not in proc.stdout
    assert pdf.is_file() and pdf.read_bytes().startswith(b"%PDF-")
    # 只读打开、不 Save：原 docx 逐字节不变，旧缓存原样保留
    assert docx.read_bytes() == before
    texts = "\n".join(data for _, data in _xml_parts(docx))
    for marker in STALE_MARKERS:
        assert marker in texts


@pytest.mark.parametrize("label,shell", SHELL_CASES, ids=[x[0] for x in SHELL_CASES])
def test_integration_update_fields_persists_body_table_header_footer_caches(
    word_available, tmp_path, label, shell
):
    if shell is None:
        pytest.skip("PowerShell not found")
    docx = tmp_path / "update.docx"
    pdf = tmp_path / "update.pdf"
    _build_field_fixture(docx)
    before = docx.read_bytes()

    proc = _run_export(shell, docx, pdf, update_fields=True)

    assert proc.returncode == 0, "%s update export failed:\n%s\n%s" % (
        label, proc.stdout, proc.stderr
    )
    assert "UpdateFields: original docx updated" in proc.stdout
    assert "exported OK" in proc.stdout
    assert pdf.is_file() and pdf.read_bytes().startswith(b"%PDF-")
    # 原 docx 已被原地更新
    assert docx.read_bytes() != before

    parts = dict(_xml_parts(docx))
    all_xml = "\n".join(parts.values())
    for marker in STALE_MARKERS:
        assert marker not in all_xml, "stale cache %s survived -UpdateFields" % marker

    doc_texts = _w_texts(parts["word/document.xml"])
    assert doc_texts.count("1") >= 2, "body + table SEQ fields should both become 1: %r" % doc_texts

    headers = sorted(n for n in parts if re.fullmatch(r"word/header\d+\.xml", n))
    footers = sorted(n for n in parts if re.fullmatch(r"word/footer\d+\.xml", n))
    assert len(headers) >= 2 and len(footers) >= 2, (headers, footers)
    for name in headers:
        assert "Probe Author" in _w_texts(parts[name]), (name, _w_texts(parts[name]))
    for name in footers:
        assert "Probe Title" in _w_texts(parts[name]), (name, _w_texts(parts[name]))


@pytest.mark.parametrize("label,shell", SHELL_CASES, ids=[x[0] for x in SHELL_CASES])
def test_integration_update_failure_propagates_without_pdf_and_leaves_docx_untouched(
    word_available, tmp_path, label, shell
):
    if shell is None:
        pytest.skip("PowerShell not found")
    docx = tmp_path / "readonly.docx"
    pdf = tmp_path / "readonly.pdf"
    _build_field_fixture(docx)
    before = docx.read_bytes()
    os.chmod(docx, 0o444)  # Windows: 只读属性 -> Word 以只读打开，不能原地更新/保存
    try:
        proc = _run_export(shell, docx, pdf, update_fields=True)
        assert proc.returncode != 0, "read-only update must fail:\n%s\n%s" % (
            proc.stdout, proc.stderr
        )
        combined = (proc.stdout + "\n" + proc.stderr).lower()
        assert "read-only" in combined
        assert "original docx updated" not in proc.stdout
        assert "exported OK" not in proc.stdout
        assert not pdf.exists()
        assert docx.read_bytes() == before
    finally:
        os.chmod(docx, 0o666)
