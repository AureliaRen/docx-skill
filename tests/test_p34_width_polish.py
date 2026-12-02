"""P34-3: Width polish tests.

Task A: CJK hmtx vs model deviation is 0% -- no code change.
Task B: Multi-font-size already handled per-run -- no code change.
Task C: page_width_source added to human-readable output.
"""
import json
import os
import subprocess
import sys
import zipfile

SCRIPTS = os.path.join(os.path.dirname(__file__), "..", "scripts")
TABLE_WIDTH = os.path.join(SCRIPTS, "table_width.py")
FOOTER_SCRIPT = os.path.join(SCRIPTS, "docx_footer.py")


def _run(args, **kw):
    """Run subprocess with UTF-8 encoding to avoid GBK issues on Windows."""
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        args, capture_output=True, text=True, encoding="utf-8", env=env, **kw,
    )


def _make_unpacked(tmpdir):
    """Create a minimal unpacked docx directory for table_width check."""
    word = os.path.join(tmpdir, "word")
    os.makedirs(word, exist_ok=True)
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    doc += '<w:document xmlns:w="' + ns + '">'
    doc += '<w:body>'
    doc += '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/>'
    doc += '<w:tblLayout w:type="fixed"/></w:tblPr>'
    doc += '<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
    doc += '<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/>'
    doc += '</w:tcPr><w:p/></w:tc></w:tr></w:tbl>'
    doc += '<w:sectPr>'
    doc += '<w:pgSz w:w="11906" w:h="16838"/>'
    doc += '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
    doc += '</w:sectPr></w:body></w:document>'
    with open(os.path.join(word, "document.xml"), "w", encoding="utf-8") as f:
        f.write(doc)
    return tmpdir


class TestPageWidthSourceHumanOutput:
    """Task C: page_width_source appears in human-readable check output."""

    def test_auto_detected_source_in_human_output(self, tmp_path):
        """When page width is auto-detected from sectPr, human output says so."""
        unpacked = _make_unpacked(str(tmp_path / "unpacked"))
        result = _run([sys.executable, TABLE_WIDTH, "check", unpacked])
        combined = (result.stdout or "") + (result.stderr or "")
        assert "from document sectPr" in combined
        assert "cm" in combined

    def test_explicit_source_in_human_output(self, tmp_path):
        """When --page-width is given, human output says from --page-width."""
        unpacked = _make_unpacked(str(tmp_path / "unpacked"))
        result = _run(
            [sys.executable, TABLE_WIDTH, "check", unpacked, "--page-width", "16"],
        )
        assert "from --page-width" in result.stdout
        assert "16.00 cm" in result.stdout

    def test_json_source_unchanged(self, tmp_path):
        """JSON output still has page_width_source field (no regression)."""
        unpacked = _make_unpacked(str(tmp_path / "unpacked"))
        result = _run([sys.executable, TABLE_WIDTH, "check", unpacked, "--json"])
        data = json.loads(result.stdout)
        assert data["page_width_source"] == "document"

    def test_explicit_json_source(self, tmp_path):
        """JSON page_width_source is explicit when --page-width given."""
        unpacked = _make_unpacked(str(tmp_path / "unpacked"))
        result = _run(
            [sys.executable, TABLE_WIDTH, "check", unpacked,
             "--page-width", "15", "--json"],
        )
        data = json.loads(result.stdout)
        assert data["page_width_source"] == "explicit"


def _create_mixed_size_docx(out_path):
    """Create a .docx with footer containing 9pt + 12pt runs."""
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    ct += '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    ct += '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    ct += '<Default Extension="xml" ContentType="application/xml"/>'
    otype = "application/vnd.openxmlformats-officedocument.wordprocessingml"
    ct += '<Override PartName="/word/document.xml" ContentType="' + otype + '.document.main+xml"/>'
    ct += '<Override PartName="/word/styles.xml" ContentType="' + otype + '.styles+xml"/>'
    ct += '<Override PartName="/word/footer1.xml" ContentType="' + otype + '.footer+xml"/>'
    ct += '</Types>'
    rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    rels += '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    rtype = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels += '<Relationship Id="rId1" Type="' + rtype + '/officeDocument" Target="word/document.xml"/>'
    rels += '</Relationships>'
    wrels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    wrels += '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    wtype = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    wrels += '<Relationship Id="rId1" Type="' + wtype + '/styles" Target="styles.xml"/>'
    wrels += '<Relationship Id="rId2" Type="' + wtype + '/footer" Target="footer1.xml"/>'
    wrels += '</Relationships>'
    styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    styles += '<w:styles xmlns:w="' + ns + '">'
    styles += '<w:docDefaults><w:rPrDefault><w:rPr>'
    styles += '<w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/><w:sz w:val="22"/>'
    styles += '</w:rPr></w:rPrDefault></w:docDefaults>'
    styles += '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    styles += '<w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
    styles += '<w:style w:type="paragraph" w:styleId="Footer">'
    styles += '<w:name w:val="footer"/><w:basedOn w:val="Normal"/>'
    styles += '<w:rPr><w:sz w:val="18"/></w:rPr></w:style></w:styles>'
    ftr = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    ftr += '<w:ftr xmlns:w="' + ns + '"><w:p>'
    ftr += '<w:pPr><w:pStyle w:val="Footer"/></w:pPr>'
    ftr += '<w:r><w:rPr><w:sz w:val="18"/></w:rPr>'
    ftr += '<w:t xml:space="preserve">Page </w:t></w:r>'
    ftr += '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>'
    ftr += '<w:fldChar w:fldCharType="begin"/></w:r>'
    ftr += '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>'
    ftr += '<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    ftr += '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>'
    ftr += '<w:fldChar w:fldCharType="separate"/></w:r>'
    ftr += '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>'
    ftr += '<w:t>1</w:t></w:r>'
    ftr += '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>'
    ftr += '<w:fldChar w:fldCharType="end"/></w:r>'
    ftr += '</w:p></w:ftr>'
    doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    doc += '<w:document xmlns:w="' + ns + '" xmlns:r="' + rns + '">'
    doc += '<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p>'
    doc += '<w:sectPr>'
    doc += '<w:footerReference w:type="default" r:id="rId2"/>'
    doc += '<w:pgSz w:w="11906" w:h="16838"/>'
    doc += '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
    doc += '</w:sectPr></w:body></w:document>'
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/_rels/document.xml.rels", wrels)
        zf.writestr("word/document.xml", doc)
        zf.writestr("word/styles.xml", styles)
        zf.writestr("word/footer1.xml", ftr)


class TestMultiFontSizeCorrectness:
    """Task B: verify per-run font size is used in width calculation."""

    def test_mixed_sizes_produce_correct_widths(self, tmp_path):
        """A footer with 9pt text + 12pt field uses each run own size."""
        docx_path = str(tmp_path / "mixed.docx")
        _create_mixed_size_docx(docx_path)
        result = _run(
            [sys.executable, FOOTER_SCRIPT, "check", docx_path, "--json"],
        )
        assert result.returncode in (0, 1)
        report = json.loads(result.stdout)
        foot = report["sections"][0]["footers"][0]
        widths = foot["page_number_widths_pt"]
        # "Page " at 9pt: (0.5*4+0.25)*9 = 20.25pt
        # PAGE "1" at 12pt: 0.5*12 = 6.0; total = 26.25
        # PAGE "12" at 12pt: 1.0*12 = 12.0; total = 32.25
        assert widths["1"] == 26.25
        assert widths["12"] == 32.25
        assert widths["123"] == 38.25