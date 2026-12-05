# -*- coding: utf-8 -*-
r"""``pdf_scrub.py`` — Word 导出的 PDF 里那几条出处痕迹。

## 为什么单开一个文件测

`pdf_export.ps1:55` 走两参 `ExportAsFixedFormat($pdf, 17)`，等价于
`IncludeDocProps=false`：/Author /Title /Subject /Keywords 不写，但 /Creator 与
/Producer 照写 "Microsoft® Word 适用于 Microsoft 365"，还带上 /CreationDate、/ModDate
与两组随机 id。清洗本身是 PyMuPDF 四行，难点全在**认出痕迹**上 —— 而认痕迹不需要
打开 PDF，纯粹是字节匹配。所以测试的主体是 `scan_pdf_bytes`，它跑在**手工构造的
字节串**上：

## 三层（与 ``test_docx_preview.py`` / ``test_preview_gaps.py`` 同构）

1. **纯函数**（无 PyMuPDF，**CI 上真的会跑**）：`scan_pdf_bytes` 认 UTF-8 与
   UTF-16BE 两种编码、认非空 Info 值、认结构键；`strip_mupdf_traces` 做等长空白。
2. **CLI 契约**（无 PyMuPDF）：四档退出码各自的触发条件，`--check` 一个字都不写。
3. **端到端**（`@needs_fitz`）：真 PDF → 真清洗 → 文字层还在、源文件没被动过。

## 两条不变式

- **UTF-16BE 必须搜**。Word 把 /Creator /Producer 写成 `<FEFF...>`，只搜 UTF-8 的
  实现会在这份真 PDF 上"报告干净"，然后什么都没清。要有专门一条用例钉住它。
- **`import fitz` 不在模块顶层**。runner 上没有 PyMuPDF，模块级 import 会让测试
  模块在收集期就崩，`skipif` 根本没机会生效（同 `test_docx_preview.py:106`）。
"""
from __future__ import annotations

import ast
import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import pdf_scrub as ps  # noqa: E402

SCRIPT = SCRIPTS / "pdf_scrub.py"
MODULE_SRC = SCRIPT.read_text(encoding="utf-8")


# --------------------------------------------------------------------- helpers
def utf16be(text: str) -> bytes:
    """PDF 里 ``<FEFF...>`` 的载荷部分（带 BOM，Word 写 /Creator 就是这个样子）。"""
    return b"\xfe\xff" + text.encode("utf-16-be")


def hexstr(text: str) -> bytes:
    """``<...>`` 十六进制串，内容按 UTF-16BE 编码 —— 和 Word 导出的写法一致。"""
    return b"<" + utf16be(text).hex().upper().encode("ascii") + b">"


def word_pdf(body: bytes = b"") -> bytes:
    """一份"看起来像 Word 导出的"最小 PDF 字节串。

    不是合法 PDF（没有 xref），但 `%PDF-` 头是真的 —— 这正是 `scan_pdf_bytes` 与
    `--check` 需要的全部。要能真打开的 PDF 走 `fitz_pdf`。
    """
    info = (
        b"%PDF-1.7\n1 0 obj\n"
        b"<</Title(PROBE-TITLE) /Author(PROBE-AUTHOR) /Subject(PROBE-SUBJECT) "
        b"/Keywords(PROBE-KEYWORDS) /Creator" + hexstr("Microsoft® Word 适用于 Microsoft 365") +
        b" /Producer" + hexstr("Microsoft® Word 适用于 Microsoft 365") +
        b" /CreationDate(D:20261205221642+08'00') /ModDate(D:20261205221642+08'00')>>\n"
        b"endobj\n"
    )
    return info + body


def fitz_pdf(path: Path, text: str = "Hello scrub body") -> Path:
    """真 PDF：一页文字 + 全套 Word 式 metadata + 一个 XMP 包。"""
    fitz = pytest.importorskip("fitz")
    xmp = (
        '<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>'
        '<x:xmpmeta xmlns:x="adobe:ns:meta/">'
        '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
        '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        '<dc:creator><rdf:Seq><rdf:li>PROBE-AUTHOR</rdf:li></rdf:Seq></dc:creator>'
        "</rdf:Description></rdf:RDF></x:xmpmeta>"
        '<?xpacket end="w"?>'
    )
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), text)
    doc.set_metadata({
        "title": "PROBE-TITLE",
        "author": "PROBE-AUTHOR",
        "creator": "Microsoft® Word",
        "producer": "Microsoft® Word",
    })
    doc.set_xml_metadata(xmp)
    doc.save(str(path), garbage=3, deflate=True)
    doc.close()
    return path


def run_cli(*args) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPT)] + [str(a) for a in args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


# ================================================== 1. scan_pdf_bytes (pure)
class TestScanPdfBytes:
    def test_clean_blob_reports_nothing(self):
        """干净 PDF：连结构键都不该出现。"""
        blob = b"%PDF-1.7\n1 0 obj\n<</Type/Catalog/Pages 2 0 R>>\nendobj\n"
        report = ps.scan_pdf_bytes(blob)
        assert report["markers"] == []
        assert report["info_keys"] == []
        assert report["xmp"] is False

    def test_utf8_marker_is_found(self):
        report = ps.scan_pdf_bytes(b"%PDF-1.7\n/Producer(python-docx 0.8)\n")
        assert "python-docx" in report["markers"]

    def test_utf16be_marker_is_found(self):
        """**最关键的一条**：Word 把 /Creator 写成 ``<FEFF...>``。

        只搜 UTF-8 的实现会在这份真 PDF 上报告"干净"，然后什么都没清。
        """
        blob = b"%PDF-1.7\n" + b"/Creator" + hexstr("Microsoft® Word 适用于 Microsoft 365") + b"\n"
        report = ps.scan_pdf_bytes(blob)
        assert "Microsoft® Word" in report["markers"]
        assert "/Creator" in report["markers"]

    def test_utf16be_only_blob_has_no_utf8_bytes(self):
        """自检：这份 fixture 里确实没有 UTF-8 形式的字样（否则上一条是假绿）。"""
        blob = hexstr("Microsoft® Word")
        assert b"Microsoft" not in blob          # 没有 UTF-8 字节
        assert b"FEFF" in blob                # 只有 UTF-16BE 的 BOM 字面

    @pytest.mark.parametrize("text,marker", [
        ("Microsoft Macintosh", "Microsoft Macintosh"),
        ("Microsoft® Word", "Microsoft® Word"),
        ("Microsoft Word", "Microsoft Word"),
        ("uuid:1234", "uuid:"),
    ])
    def test_content_fingerprints_utf16(self, text, marker):
        """每一条内容类痕迹都要在 UTF-16BE 下命中，不只是 UTF-8。"""
        blob = b"%PDF-1.7\n" + utf16be(text)
        assert marker in ps.scan_pdf_bytes(blob)["markers"]

    def test_microsoft_is_not_reported_twice(self):
        """命中 "Microsoft® Word" 后不再追加更宽泛的 "Microsoft"。

        否则一次导出会报出两条看着像两个问题的痕迹。
        """
        blob = b"%PDF-1.7\n" + utf16be("Microsoft® Word 适用于 Microsoft 365")
        markers = ps.scan_pdf_bytes(blob)["markers"]
        assert "Microsoft® Word" in markers
        assert "Microsoft" not in markers

    def test_bare_microsoft_still_reported(self):
        """只有裸 "Microsoft" 时（没有更具体的族名）仍然要报。"""
        blob = b"%PDF-1.7\n" + utf16be("Some Microsoft thing")
        assert "Microsoft" in ps.scan_pdf_bytes(blob)["markers"]

    def test_structural_keys(self):
        report = ps.scan_pdf_bytes(b"%PDF-1.7\n/Author<</Title(X)>>/Creator(Y)/Producer(Z)\n")
        for key in ("/Author", "/Creator", "/Producer"):
            assert key in report["markers"]

    def test_xmp_packet_is_flagged(self):
        report = ps.scan_pdf_bytes(b"%PDF-1.7\n<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\n")
        assert report["xmp"] is True
        assert "<x:xmpmeta" in report["markers"]

    def test_xpacket_alone_counts_as_xmp(self):
        """有的写手只留 xpacket 包装，也要算有 XMP。"""
        assert ps.scan_pdf_bytes(b"%PDF-1.7\n<?xpacket begin=?><rdf:RDF/>")["xmp"] is True

    def test_non_empty_info_values_are_reported_with_content(self):
        """Title/Author/Subject/Keywords 的**值**要出现在报告里 —— 才能知道漏了什么。"""
        blob = word_pdf()
        markers = ps.scan_pdf_bytes(blob)["markers"]
        assert "/Title=PROBE-TITLE" in markers
        assert "/Author=PROBE-AUTHOR" in markers
        assert "/Subject=PROBE-SUBJECT" in markers
        assert "/Keywords=PROBE-KEYWORDS" in markers

    def test_empty_info_values_are_not_reported(self):
        """空 /Title 不算痕迹：`--check` 要能当门禁用，不能因为空键就红。"""
        blob = b"%PDF-1.7\n<</Title() /Author() /Subject() /Keywords()>>\n"
        report = ps.scan_pdf_bytes(blob)
        assert not [m for m in report["markers"] if m.startswith("/Title=")]
        assert not [m for m in report["markers"] if m.startswith("/Author=")]
        assert report["info_keys"] == []

    def test_utf16_info_value_is_decoded(self):
        """``/Title<FEFF...>`` 这种十六进制值也要读成文字，不能原样当乱码。"""
        blob = b"%PDF-1.7\n/Title" + hexstr("PROBE-TITLE") + b"\n"
        assert "/Title=PROBE-TITLE" in ps.scan_pdf_bytes(blob)["markers"]

    def test_escaped_parens_do_not_truncate_the_value(self):
        """字面串里的 ``\\(`` 是转义，不能让它把值截断在左括号处。"""
        blob = b"%PDF-1.7\n/Author(A\\(B\\)C)\n"
        assert "/Author=A(B)C" in ps.scan_pdf_bytes(blob)["markers"]

    def test_info_keys_are_sorted_and_unique(self):
        report = ps.scan_pdf_bytes(word_pdf())
        keys = report["info_keys"]
        assert keys == sorted(keys)
        assert len(keys) == len(set(keys))
        assert "Title" in keys and "Creator" in keys

    def test_info_keys_include_dates(self):
        """时间戳也是身世信息（带 +08'00' 的本地时间），要算进 info_keys。"""
        assert "CreationDate" in ps.scan_pdf_bytes(word_pdf())["info_keys"]
        assert "ModDate" in ps.scan_pdf_bytes(word_pdf())["info_keys"]

    def test_rejects_str(self):
        """传 str 是调用错误，要当场炸，不能猜编码。"""
        with pytest.raises(TypeError):
            ps.scan_pdf_bytes("%PDF-1.7")

    def test_accepts_bytearray(self):
        assert "python-docx" in ps.scan_pdf_bytes(bytearray(b"python-docx"))["markers"]


# =================================================== 2. pdf_fingerprints (pure)
class TestPdfFingerprints:
    def test_reads_a_file_without_pymupdf(self, tmp_path: Path):
        """`--check` 的底座必须无依赖：字节扫描认得出，PyMuPDF 缺席也照样报。"""
        target = tmp_path / "dirty.pdf"
        target.write_bytes(word_pdf())
        report = ps.pdf_fingerprints(target)
        assert "/Author" in report["markers"]
        assert "Microsoft® Word" in report["markers"]
        assert report["xmp"] is False

    def test_is_read_only(self, tmp_path: Path):
        target = tmp_path / "dirty.pdf"
        blob = word_pdf()
        target.write_bytes(blob)
        ps.pdf_fingerprints(target)
        assert target.read_bytes() == blob

    def test_accepts_str_path(self, tmp_path: Path):
        target = tmp_path / "dirty.pdf"
        target.write_bytes(word_pdf())
        assert ps.pdf_fingerprints(str(target))["markers"]


# ================================================== 3. strip_mupdf_traces (pure)
class TestStripMupdfTraces:
    def test_byline_is_blanked_and_length_kept(self):
        """``% Written by MuPDF x.y.z`` 是 MuPDF 自己的出处，要盖掉但**不能改长度**。

        xref 里的字节偏移是写死的，长度一动文件就打不开。
        """
        line = b"% Written by MuPDF 1.27.2"
        blob = b"%PDF-1.7\n" + line + b"\n1 0 obj\n"
        out = ps.strip_mupdf_traces(blob)
        assert len(out) == len(blob)
        assert b"Written by MuPDF" not in out
        assert out.startswith(b"%PDF-1.7\n%")          # 仍然是注释行

    def test_producer_value_is_blanked(self):
        blob = b"1 0 obj\n<</Type/Catalog/Pages 2 0 R/Info<</Producer(MuPDF 1.27.2)>>>>\n"
        out = ps.strip_mupdf_traces(blob)
        assert len(out) == len(blob)
        assert b"MuPDF" not in out
        assert b"/Producer" in out                       # 键还在，只是值空了

    def test_foreign_producer_is_left_alone(self):
        """只盖含 MuPDF 的那条；别的 producer 不能顺手毁掉。"""
        blob = b"<</Producer(Some Other Tool 1.0)>>"
        assert ps.strip_mupdf_traces(blob) == blob

    def test_clean_blob_is_unchanged(self):
        blob = b"%PDF-1.7\n<</Producer(Acme)>>\n"
        assert ps.strip_mupdf_traces(blob) == blob


# ============================================================ 4. layering ban
class TestLayering:
    def test_fitz_not_imported_at_module_scope(self):
        """``import fitz`` 必须在函数里 —— 模块级会让无 PyMuPDF 的 runner 收集期崩。

        先例：`tests/test_docx_preview.py:106-142`、`tests/test_preview_gaps.py:303-320`。
        """
        tree = ast.parse(MODULE_SRC)
        toplevel = []
        for node in tree.body:                       # top level only, deliberately
            if isinstance(node, ast.Import):
                toplevel += [a.name for a in node.names if a.name.startswith("fitz")]
            elif isinstance(node, ast.ImportFrom) and (node.module or "").startswith("fitz"):
                toplevel.append(node.module)
        assert toplevel == [], "fitz must not be imported at module scope"

    def test_fitz_is_imported_inside_a_function(self):
        """反过来的那一半：删掉懒 import 也能过上面那条，但运行期就崩了。"""
        tree = ast.parse(MODULE_SRC)
        lazy = []
        for node in ast.walk(tree):
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                for inner in ast.walk(node):
                    if isinstance(inner, ast.Import):
                        lazy += [a.name for a in inner.names if a.name == "fitz"]
                    elif isinstance(inner, ast.ImportFrom) and inner.module == "fitz":
                        lazy.append("fitz")
        assert lazy, "fitz must still be imported inside a function"

    def test_parses_as_python_310(self):
        ast.parse(MODULE_SRC, feature_version=(3, 10))

    def test_line_endings_are_lf(self):
        assert b"\r\n" not in SCRIPT.read_bytes()

    def test_nothing_else_imports_pdf_scrub(self):
        """**默认不触发**的机械保证：仓库里没有别的文件 import 这个名字。

        主人明确要求清洗只能被显式调用。这条用例把"没接进默认流程"变成可红的断言 ——
        哪天有人图省事在 `pdf_export` 或 `finalize_output` 里加一行 import，这里会响。
        """
        # 只扫交付面（scripts/ tools/ .github/ 与根目录）；work/ 是每轮施工的临时区，不算交付。
        roots = [SCRIPTS, ROOT / "tools", ROOT / ".github"]
        candidates = [p for root in roots if root.is_dir() for p in root.rglob("*.py")]
        candidates += [p for p in ROOT.glob("*.py")]
        offenders = []
        for path in candidates:
            if path == SCRIPT or ".git" in path.parts:
                continue
            try:
                text = path.read_text(encoding="utf-8")
            except (OSError, UnicodeDecodeError):
                continue
            if "pdf_scrub" in text:
                offenders.append(path.relative_to(ROOT).as_posix())
        assert offenders == [], "pdf_scrub must stay opt-in; referenced by: %s" % offenders


# =========================================================== 5. CLI contract
class TestCli:
    def test_help_exits_zero(self):
        proc = run_cli("--help")
        assert proc.returncode == 0
        for flag in ("--check", "--json", "-o"):
            assert flag in proc.stdout

    def test_json_without_check_is_usage_error(self, tmp_path: Path):
        pdf = tmp_path / "a.pdf"
        pdf.write_bytes(word_pdf())
        proc = run_cli(pdf, "--json")
        assert proc.returncode == 2
        assert "--check" in proc.stderr

    def test_check_with_output_is_usage_error(self, tmp_path: Path):
        """`--check` 从不写文件，给了 `-o` 就是自相矛盾的用法。"""
        pdf = tmp_path / "a.pdf"
        pdf.write_bytes(word_pdf())
        proc = run_cli(pdf, "--check", "-o", tmp_path / "out.pdf")
        assert proc.returncode == 2

    def test_missing_path_is_usage_error(self, tmp_path: Path):
        proc = run_cli(tmp_path / "nope.pdf")
        assert proc.returncode == 2
        assert "error:" in proc.stderr

    def test_directory_is_usage_error(self, tmp_path: Path):
        proc = run_cli(tmp_path)
        assert proc.returncode == 2

    def test_non_pdf_is_exit_one(self, tmp_path: Path):
        """路径对、文件在，但根本不是 PDF —— 归 1（输入合法但处理不了）。"""
        bogus = tmp_path / "notes.txt"
        bogus.write_text("this is not a pdf", encoding="utf-8")
        proc = run_cli(bogus)
        assert proc.returncode == 1
        assert "not a PDF" in proc.stderr

    def test_check_on_dirty_file_exits_three(self, tmp_path: Path):
        pdf = tmp_path / "dirty.pdf"
        pdf.write_bytes(word_pdf())
        proc = run_cli(pdf, "--check")
        assert proc.returncode == 3
        assert "/Author" in proc.stdout

    def test_check_json_payload(self, tmp_path: Path):
        pdf = tmp_path / "dirty.pdf"
        pdf.write_bytes(word_pdf())
        proc = run_cli(pdf, "--check", "--json")
        assert proc.returncode == 3
        payload = json.loads(proc.stdout)
        assert payload["clean"] is False
        assert payload["path"].endswith("dirty.pdf")
        assert "Author" in payload["info_keys"]
        assert "/Author" in payload["markers"]
        assert payload["xmp"] is False

    def test_check_never_writes(self, tmp_path: Path):
        """`--check` 前后目录里只能有那一个文件，内容一个字节不能变。"""
        pdf = tmp_path / "dirty.pdf"
        blob = word_pdf()
        pdf.write_bytes(blob)
        before = sorted(p.name for p in tmp_path.iterdir())
        run_cli(pdf, "--check")
        assert sorted(p.name for p in tmp_path.iterdir()) == before
        assert pdf.read_bytes() == blob

    def test_check_on_clean_bytes_exits_zero(self, tmp_path: Path):
        pdf = tmp_path / "clean.pdf"
        pdf.write_bytes(b"%PDF-1.7\n1 0 obj\n<</Type/Catalog>>\nendobj\n")
        proc = run_cli(pdf, "--check")
        assert proc.returncode == 0
        assert "clean" in proc.stdout


# ================================================ 6. end-to-end (skippable)
needs_fitz = pytest.mark.skipif(
    ps.py_mupdf_reason() is not None,
    reason="needs PyMuPDF (absent on the CI runners)",
)


@needs_fitz
class TestScrub:
    def test_reports_missing_pymupdf_as_runtime_error(self, tmp_path, monkeypatch):
        """缺依赖要是可读的一行 RuntimeError，不是 ImportError traceback。"""
        pdf = tmp_path / "a.pdf"
        pdf.write_bytes(word_pdf())
        monkeypatch.setattr(ps, "py_mupdf_reason", lambda: "PyMuPDF (fitz) is not importable: boom")
        with pytest.raises(RuntimeError) as excinfo:
            ps.scrub_pdf(pdf)
        assert "PyMuPDF" in str(excinfo.value)

    def test_py_mupdf_reason_is_none_when_installed(self):
        assert ps.py_mupdf_reason() is None

    def test_scrub_removes_metadata_and_xmp(self, tmp_path: Path):
        pdf = fitz_pdf(tmp_path / "dirty.pdf")
        assert ps.pdf_fingerprints(pdf)["markers"], "fixture must be dirty"
        result = ps.scrub_pdf(pdf)
        assert result["path"] == str(pdf)
        assert result["removed"], "removed must list what actually went away"
        after = ps.pdf_fingerprints(pdf)
        assert after["markers"] == []
        assert after["xmp"] is False

    def test_scrub_keeps_the_text_layer(self, tmp_path: Path):
        """清洗不是栅格化：正文必须还能选中。"""
        fitz = pytest.importorskip("fitz")
        pdf = fitz_pdf(tmp_path / "dirty.pdf", text="Keep this sentence")
        ps.scrub_pdf(pdf)
        doc = fitz.open(str(pdf))
        try:
            assert "Keep this sentence" in doc[0].get_text()
            assert doc.page_count == 1
        finally:
            doc.close()

    def test_scrub_leaves_no_mupdf_producer(self, tmp_path: Path):
        """MuPDF 保存时会自己写 /Producer(MuPDF x.y.z)；不清掉等于换了个人签名。"""
        pdf = fitz_pdf(tmp_path / "dirty.pdf")
        ps.scrub_pdf(pdf)
        blob = pdf.read_bytes()
        assert b"MuPDF" not in blob
        assert b"Written by MuPDF" not in blob

    def test_output_mode_leaves_the_source_byte_identical(self, tmp_path: Path):
        """`-o` 的硬承诺：源文件一个字节都不改。"""
        src = fitz_pdf(tmp_path / "src.pdf")
        digest_before = src.read_bytes()
        out = tmp_path / "out.pdf"
        result = ps.scrub_pdf(src, out)
        assert src.read_bytes() == digest_before
        assert Path(result["path"]) == out
        assert out.is_file()
        assert ps.pdf_fingerprints(out)["markers"] == []

    def test_output_mode_keeps_source_fingerprints(self, tmp_path: Path):
        """源文件既然没动，它的痕迹当然还在 —— 反过来证明上一条不是空转。"""
        src = fitz_pdf(tmp_path / "src.pdf")
        ps.scrub_pdf(src, tmp_path / "out.pdf")
        assert "/Author" in ps.pdf_fingerprints(src)["markers"]

    def test_cli_scrub_in_place_exits_zero(self, tmp_path: Path):
        pdf = fitz_pdf(tmp_path / "dirty.pdf")
        proc = run_cli(pdf)
        assert proc.returncode == 0
        assert "removed" in proc.stdout
        assert ps.pdf_fingerprints(pdf)["markers"] == []

    def test_cli_output_then_check_is_clean(self, tmp_path: Path):
        src = fitz_pdf(tmp_path / "src.pdf")
        out = tmp_path / "out.pdf"
        assert run_cli(src, "-o", out).returncode == 0
        proc = run_cli(out, "--check")
        assert proc.returncode == 0

    def test_corrupt_pdf_is_exit_one(self, tmp_path: Path):
        """有 %PDF- 头但内部是垃圾：归 1，且只有一行 stderr。"""
        bad = tmp_path / "bad.pdf"
        bad.write_bytes(b"%PDF-1.7\nthis is not a pdf at all\n")
        proc = run_cli(bad)
        assert proc.returncode == 1
        assert "error:" in proc.stderr
        assert "Traceback" not in proc.stderr
