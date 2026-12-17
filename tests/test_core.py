import io
import zipfile

import docx
import pytest
from docx.oxml import parse_xml
from lxml import etree

from docx_sanitizer import Options, sanitize_bytes
from docx_sanitizer.core import W_NS

NS = {"w": W_NS}
WDECL = f'xmlns:w="{W_NS}"'


def make_docx(*paragraph_xml, setup=None) -> bytes:
    d = docx.Document()
    body = d.element.body
    sect = body[-1]
    for xml in paragraph_xml:
        sect.addprevious(parse_xml(xml.replace("<w:p>", f"<w:p {WDECL}>", 1).replace("<w:tbl>", f"<w:tbl {WDECL}>", 1)))
    if setup:
        setup(d)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def p(*runs, ppr=""):
    return f"<w:p>{ppr}{''.join(runs)}</w:p>"


def r(text, rpr=""):
    return f'<w:r>{"<w:rPr>" + rpr + "</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{text}</w:t></w:r>'


def clean(data, **opts):
    out, report = sanitize_bytes(data, Options(**opts))
    z = zipfile.ZipFile(io.BytesIO(out))
    root = etree.fromstring(z.read("word/document.xml"))
    docx.Document(io.BytesIO(out))  # must still open
    return root, report, z


def texts(root):
    return ["".join(t.text or "" for t in para.iter(f"{{{W_NS}}}t")) for para in root.iter(f"{{{W_NS}}}p")]


def test_whitespace_and_empty_paragraphs():
    data = make_docx(
        p(r("  Hello   wor"), r("ld  ,  this is   it .  ")),
        p(),
        p(r("   ")),
        p("<w:r><w:tab/><w:tab/></w:r>", r("Indented ( text )")),
    )
    root, report, _ = clean(data)
    assert texts(root) == ["Hello world, this is it.", "Indented (text)"]
    assert root.find(".//w:tab", NS) is None
    assert report.counts["empty paragraphs removed"] == 2


def test_typography():
    data = make_docx(p(r('He said "hi" -- then \'left\'... It\'s 50 % - ok')))
    root, _, _ = clean(data)
    assert texts(root) == ["He said “hi” — then ‘left’… It’s 50\u00a0% – ok"]


def test_angular_quotes_and_spanish_punctuation():
    data = make_docx(p(r('¿ Dijo "hola" ?')))
    root, _, _ = clean(data, quotes="angular")
    assert texts(root) == ["¿Dijo «hola»?"]


def test_quotes_across_runs():
    data = make_docx(p(r('"', "<w:i/>"), r("word"), r('"')))
    root, _, _ = clean(data, character_styles=False)
    assert texts(root) == ["“word”"]


def test_direct_formatting_to_character_styles():
    data = make_docx(p(
        r("plain ", '<w:rFonts w:ascii="Comic Sans MS"/><w:color w:val="FF0000"/><w:sz w:val="40"/>'),
        r("bold", "<w:b/><w:highlight w:val=\"yellow\"/>"),
        r(" and ", '<w:rFonts w:ascii="Arial"/>'),
        r("both", "<w:b/><w:i/>"),
        r("2", '<w:vertAlign w:val="superscript"/>'),
        ppr='<w:pPr><w:jc w:val="center"/><w:spacing w:after="400"/><w:ind w:left="720"/></w:pPr>',
    ))
    root, _, z = clean(data)
    para = root.find(".//w:body/w:p", NS)
    assert para.find("w:pPr", NS) is None
    runs = para.findall("w:r", NS)
    styles = [run.find("w:rPr/w:rStyle", NS) for run in runs]
    vals = [s.get(f"{{{W_NS}}}val") if s is not None else None for s in styles]
    assert vals == [None, "Bold", None, "BoldItalic", "Superscript"]
    assert texts(root) == ["plain bold and both2"]
    styles_xml = etree.fromstring(z.read("word/styles.xml"))
    names = {s.find("w:name", NS).get(f"{{{W_NS}}}val") for s in styles_xml.findall("w:style", NS)}
    assert {"Bold", "Bold Italic", "Superscript"} <= names
    assert root.find(".//w:color", NS) is None and root.find(".//w:rFonts", NS) is None


def test_keep_direct_bold_without_character_styles():
    data = make_docx(p(r("bold", '<w:b/><w:sz w:val="40"/>')))
    root, _, _ = clean(data, character_styles=False)
    rpr = root.find(".//w:r/w:rPr", NS)
    assert [etree.QName(c).localname for c in rpr] == ["b"]


def test_tracked_changes_comments_hidden_fields():
    data = make_docx(
        p(
            r("Keep "),
            f'<w:ins w:id="1" w:author="a" w:date="2020-01-01T00:00:00Z">{r("inserted ")}</w:ins>',
            '<w:del w:id="2" w:author="a" w:date="2020-01-01T00:00:00Z"><w:r><w:delText>deleted </w:delText></w:r></w:del>',
            '<w:commentRangeStart w:id="0"/>',
            r("text"),
            '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>',
            r(" secret", "<w:vanish/>"),
            '<w:bookmarkStart w:id="5" w:name="x"/><w:bookmarkEnd w:id="5"/>',
        ),
        p(
            r("Page "),
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
            r("7"),
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
            f'<w:hyperlink w:anchor="x">{r(" link")}</w:hyperlink>',
        ),
    )
    root, report, _ = clean(data)
    assert texts(root) == ["Keep inserted text", "Page 7 link"]
    for tag in ("ins", "del", "commentReference", "commentRangeStart", "fldChar", "instrText", "hyperlink", "bookmarkStart", "vanish"):
        assert root.find(f".//w:{tag}", NS) is None, tag
    assert report.counts["fields flattened"] == 1


def test_deleted_paragraph_mark_merges_paragraphs():
    data = make_docx(
        p(r("First"), ppr='<w:pPr><w:rPr><w:del w:id="9" w:author="a" w:date="2020-01-01T00:00:00Z"/></w:rPr></w:pPr>'),
        p(r(" second")),
    )
    root, _, _ = clean(data)
    assert texts(root) == ["First second"]


def test_line_breaks():
    data = make_docx(p("<w:r><w:br/></w:r>", r("a"), "<w:r><w:br/><w:br/></w:r>", r("b"), "<w:r><w:br/></w:r>"))
    root, _, _ = clean(data)
    assert len(root.findall(".//w:br", NS)) == 1
    root, _, _ = clean(data, line_breaks="space")
    assert root.find(".//w:br", NS) is None
    assert texts(root) == ["a b"]


def test_style_normalization_and_pruning():
    def setup(d):
        d.add_paragraph("Body", style="Body Text")
        d.add_paragraph("Head", style="Heading 2")
        d.add_paragraph("Bullet", style="List Bullet")
        d.add_paragraph("Quote", style="Intense Quote")

    data = make_docx(setup=setup)
    root, _, z = clean(data)
    styles = etree.fromstring(z.read("word/styles.xml"))
    ids = [s.get(f"{{{W_NS}}}styleId") for s in styles.findall("w:style", NS)]
    pstyles = [ps.get(f"{{{W_NS}}}val") for ps in root.iter(f"{{{W_NS}}}pStyle")]
    assert pstyles == ["Heading2", "ListBullet", "Quote"]
    assert "BodyText" not in ids and "IntenseQuote" not in ids
    assert set(pstyles) <= set(ids)
    assert len(ids) < 20


def test_custom_style_kept():
    def setup(d):
        from docx.enum.style import WD_STYLE_TYPE
        d.styles.add_style("Epigraph", WD_STYLE_TYPE.PARAGRAPH)
        d.add_paragraph("Quote here", style="Epigraph")

    root, _, _ = clean(make_docx(setup=setup))
    assert [ps.get(f"{{{W_NS}}}val") for ps in root.iter(f"{{{W_NS}}}pStyle")] == ["Epigraph"]


def test_runs_merged_and_rsids_removed():
    data = make_docx('<w:p w:rsidR="00AB"><w:r w:rsidR="0011"><w:t>Hel</w:t></w:r><w:r w:rsidR="0022"><w:t>lo</w:t></w:r></w:p>'.replace("<w:p ", f"<w:p {WDECL} "))
    root, _, _ = clean(data)
    para = [x for x in root.iter(f"{{{W_NS}}}p") if texts_one(x)][0]
    assert len(para.findall("w:r", NS)) == 1
    assert b"rsid" not in etree.tostring(root)


def texts_one(para):
    return "".join(t.text or "" for t in para.iter(f"{{{W_NS}}}t"))


def test_table_cells_keep_a_paragraph():
    tbl = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
           '<w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>')
    root, _, _ = clean(make_docx(p(r("x")), tbl))
    assert root.find(".//w:tc/w:p", NS) is not None


def test_footnotes_are_cleaned(tmp_path):
    data = make_docx(p(r("x")))
    # Inject a footnotes part with messy text.
    zin = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    foot = (f'<w:footnotes {WDECL}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
            '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
            '<w:r><w:t xml:space="preserve"> A  "note"  </w:t></w:r></w:p></w:footnote></w:footnotes>')
    with zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/footnotes.xml", foot)
    out, _ = sanitize_bytes(buf.getvalue())
    fz = etree.fromstring(zipfile.ZipFile(io.BytesIO(out)).read("word/footnotes.xml"))
    assert "".join(t.text for t in fz.iter(f"{{{W_NS}}}t")) == " A “note”"
    assert fz.find(".//w:separator", NS) is not None
    assert fz.find(".//w:footnoteRef", NS) is not None


def test_rejects_non_docx():
    with pytest.raises(ValueError):
        sanitize_bytes(b"not a zip")


def test_idempotent():
    data = make_docx(p(r('  "Hi"  -- there... ', "<w:b/>")), p())
    once, _ = sanitize_bytes(data)
    twice, report = sanitize_bytes(once)
    a = zipfile.ZipFile(io.BytesIO(once)).read("word/document.xml")
    b = zipfile.ZipFile(io.BytesIO(twice)).read("word/document.xml")
    assert a == b
