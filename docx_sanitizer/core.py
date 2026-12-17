"""Core .docx sanitizer: works directly on the WordprocessingML XML inside the zip."""

from __future__ import annotations

import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field, fields
from typing import Iterable

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def wval(el, attr: str = "val"):
    return None if el is None else el.get(w(attr))


def is_on(el) -> bool:
    """True for toggle properties like <w:b/> unless explicitly switched off."""
    if el is None:
        return False
    return wval(el) not in ("0", "false", "off", "none")


BREAK = "\ue000"  # tab / line break: acts as whitespace in the text stream
OBJECT = "\ue001"  # footnote ref, image, symbol...: acts as a visible character

CONTENT_PARTS = ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml")
COMMENT_PARTS = (
    "word/comments.xml",
    "word/commentsExtended.xml",
    "word/commentsIds.xml",
    "word/commentsExtensible.xml",
)
REF_RUN_TAGS = {w("footnoteReference"), w("endnoteReference"), w("footnoteRef"), w("endnoteRef")}
OBJECT_TAGS = REF_RUN_TAGS | {
    w("drawing"),
    w("pict"),
    w("object"),
    w("sym"),
    w("noBreakHyphen"),
    w("separator"),
    w("continuationSeparator"),
    f"{{{MC_NS}}}AlternateContent",
}
JUNK_TAGS = [
    w("proofErr"),
    w("lastRenderedPageBreak"),
    w("permStart"),
    w("permEnd"),
]


@dataclass
class Options:
    accept_changes: bool = field(default=True, metadata={"label": "Accept tracked changes", "help": "Insertions are kept, deletions removed, revision marks dropped.", "group": "Word junk"})
    remove_comments: bool = field(default=True, metadata={"label": "Remove comments", "help": "Deletes comments and their anchors.", "group": "Word junk"})
    remove_hidden_text: bool = field(default=True, metadata={"label": "Remove hidden text", "help": "Deletes runs formatted as hidden.", "group": "Word junk"})
    unwrap_fields: bool = field(default=True, metadata={"label": "Flatten fields", "help": "Replaces fields (TOC, cross-refs, dates...) with their current text.", "group": "Word junk"})
    unwrap_hyperlinks: bool = field(default=True, metadata={"label": "Flatten hyperlinks", "help": "Keeps link text, drops the link.", "group": "Word junk"})
    remove_bookmarks: bool = field(default=True, metadata={"label": "Remove bookmarks", "group": "Word junk"})
    unwrap_content_controls: bool = field(default=True, metadata={"label": "Flatten content controls", "help": "Removes content-control, smart-tag and custom-XML wrappers, keeping their text.", "group": "Word junk"})
    remove_images: bool = field(default=False, metadata={"label": "Remove images and text boxes", "help": "Useful when you place images separately in InDesign.", "group": "Word junk"})
    remove_page_breaks: bool = field(default=False, metadata={"label": "Remove page and column breaks", "group": "Word junk"})
    strip_rsid: bool = field(default=True, metadata={"label": "Strip revision IDs (rsid)", "help": "Invisible editing-session IDs that fragment text into many runs.", "group": "Word junk"})

    # Formatting & styles
    strip_direct_formatting: bool = field(default=True, metadata={"label": "Strip local formatting", "help": "Removes fonts, sizes, colors, highlights, spacing, indents and alignment applied by hand. Bold, italic, underline, strike, small caps, super/subscript are kept.", "group": "Formatting & styles"})
    character_styles: bool = field(default=True, metadata={"label": "Convert bold/italic/etc. to character styles", "help": "Creates character styles like 'Bold', 'Italic', 'Bold Italic', 'Superscript' that map cleanly to InDesign character styles.", "group": "Formatting & styles"})
    normalize_styles: bool = field(default=True, metadata={"label": "Normalize paragraph styles", "help": "Maps Word's many built-in styles to a small set: Normal, Title, Subtitle, Heading 1-9, Quote, list styles (List Bullet, List Number...), Caption, Footnote/Endnote Text, TOC.", "group": "Formatting & styles"})
    keep_custom_styles: bool = field(default=True, metadata={"label": "Keep custom styles", "help": "Styles you created yourself are left untouched by normalization.", "group": "Formatting & styles"})
    prune_unused_styles: bool = field(default=True, metadata={"label": "Delete unused styles", "help": "So InDesign does not import dozens of unused Word styles.", "group": "Formatting & styles"})

    # Whitespace
    remove_empty_paragraphs: bool = field(default=True, metadata={"label": "Remove empty paragraphs", "help": "Removes the extra returns used as spacing.", "group": "Whitespace"})
    collapse_spaces: bool = field(default=True, metadata={"label": "Collapse multiple spaces", "help": "Also trims spaces at the start/end of paragraphs.", "group": "Whitespace"})
    fix_punctuation_spacing: bool = field(default=True, metadata={"label": "Fix space before punctuation", "help": "'word ,' becomes 'word,'; '( text )' becomes '(text)'; '¿ text' becomes '¿text'.", "group": "Whitespace"})
    remove_leading_tabs: bool = field(default=True, metadata={"label": "Remove tabs at paragraph start", "help": "Manual first-line indents; use a paragraph style indent in InDesign instead.", "group": "Whitespace"})
    tabs_to_spaces: bool = field(default=False, metadata={"label": "Convert all other tabs to spaces", "group": "Whitespace"})
    line_breaks: str = field(default="trim", metadata={"label": "Manual line breaks (Shift+Enter)", "group": "Whitespace", "choices": {"trim": "Remove at start/end and duplicates", "space": "Convert all to spaces", "keep": "Keep"}})

    # Typography
    quotes: str = field(default="curly", metadata={"label": "Quotes", "group": "Typography", "choices": {"curly": "Curly “ ” ‘ ’", "angular": "Angular « » (Spanish/French)", "off": "Leave as is"}})
    spaced_hyphen: str = field(default="en", metadata={"label": "Spaced hyphen ' - '", "group": "Typography", "choices": {"en": "En dash ' – '", "em": "Em dash ' — '", "off": "Leave as is"}})
    double_hyphen_to_em_dash: bool = field(default=True, metadata={"label": "'--' to em dash '—'", "group": "Typography"})
    ellipsis: bool = field(default=True, metadata={"label": "'...' to ellipsis '…'", "group": "Typography"})
    nbsp_before_units: bool = field(default=True, metadata={"label": "Non-breaking space in '50 %' / '20 €'", "group": "Typography"})
    remove_invisible_chars: bool = field(default=True, metadata={"label": "Remove soft hyphens and zero-width characters", "help": "Let InDesign handle hyphenation.", "group": "Typography"})

    @classmethod
    def from_mapping(cls, data: dict) -> "Options":
        kwargs = {}
        for f in fields(cls):
            if f.name not in data:
                continue
            value = data[f.name]
            if f.type in (bool, "bool"):
                if isinstance(value, str):
                    value = value.strip().lower() in ("1", "true", "on", "yes")
                value = bool(value)
            else:
                value = str(value)
                choices = f.metadata.get("choices") or {}
                if choices and value not in choices:
                    raise ValueError(f"Invalid value {value!r} for {f.name}; choose one of {list(choices)}")
            kwargs[f.name] = value
        return cls(**kwargs)


@dataclass
class Report:
    counts: Counter = field(default_factory=Counter)

    def add(self, key: str, n: int = 1) -> None:
        if n:
            self.counts[key] += n

    def as_dict(self) -> dict:
        return dict(sorted(self.counts.items()))


# --------------------------------------------------------------------------- helpers


def remove(el) -> None:
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def unwrap(el, skip: Iterable[str] = ()) -> None:
    """Replace ``el`` with its children (except tags in ``skip``)."""
    parent = el.getparent()
    if parent is None:
        return
    idx = parent.index(el)
    for child in list(el):
        if child.tag in skip:
            continue
        parent.insert(idx, child)
        idx += 1
    parent.remove(el)


def make_t(text: str):
    t = etree.Element(w("t"))
    t.text = text
    t.set(XML_SPACE, "preserve")
    return t


def all_of(root, *tags):
    return [el for tag in tags for el in root.iter(tag)]


# --------------------------------------------------------------------------- styles


class Styles:
    def __init__(self, root):
        self.root = root
        self.by_id: dict[str, etree._Element] = {}
        if root is not None:
            for s in root.findall(w("style")):
                sid = s.get(w("styleId"))
                if sid:
                    self.by_id[sid] = s

    def name(self, sid: str) -> str:
        s = self.by_id.get(sid)
        n = s.find(w("name")) if s is not None else None
        return (wval(n) or sid).strip().lower()

    def type(self, sid: str):
        s = self.by_id.get(sid)
        return None if s is None else s.get(w("type"))

    def is_custom(self, sid: str) -> bool:
        s = self.by_id.get(sid)
        return s is not None and is_on_attr(s.get(w("customStyle")))

    def id_for_name(self, name: str, stype: str):
        for sid, s in self.by_id.items():
            if s.get(w("type")) == stype and self.name(sid) == name:
                return sid
        return None

    def default_id(self, stype: str):
        for sid, s in self.by_id.items():
            if s.get(w("type")) == stype and is_on_attr(s.get(w("default"))):
                return sid
        return None

    def ensure(self, sid: str, name: str, stype: str, rpr_tags: Iterable[str] = (), based_on: str | None = None) -> str:
        """Return the id of a style with ``name``, creating a minimal one if missing."""
        existing = self.id_for_name(name.lower(), stype)
        if existing:
            return existing
        if self.root is None:
            return sid
        base_id = sid
        n = 1
        while sid in self.by_id:
            n += 1
            sid = f"{base_id}{n}"
        s = etree.SubElement(self.root, w("style"))
        s.set(w("type"), stype)
        s.set(w("customStyle"), "1")
        s.set(w("styleId"), sid)
        etree.SubElement(s, w("name")).set(w("val"), name)
        if based_on:
            etree.SubElement(s, w("basedOn")).set(w("val"), based_on)
        etree.SubElement(s, w("qFormat"))
        rpr_tags = list(rpr_tags)
        if rpr_tags:
            rpr = etree.SubElement(s, w("rPr"))
            for tag in rpr_tags:
                if tag == "superscript" or tag == "subscript":
                    etree.SubElement(rpr, w("vertAlign")).set(w("val"), tag)
                elif tag == "u":
                    etree.SubElement(rpr, w("u")).set(w("val"), "single")
                else:
                    etree.SubElement(rpr, w(tag))
        self.by_id[sid] = s
        return sid

    def char_flags(self, sid: str, _depth: int = 0) -> dict:
        """Formatting flags defined by a (non-linked) character style and its parents."""
        s = self.by_id.get(sid)
        if s is None or _depth > 10:
            return {}
        flags = {}
        based = s.find(w("basedOn"))
        if based is not None:
            flags.update(self.char_flags(wval(based), _depth + 1))
        rpr = s.find(w("rPr"))
        if rpr is not None:
            flags.update(read_flags(rpr))
        return flags


def is_on_attr(v) -> bool:
    return v in ("1", "true", "on")


FLAG_ORDER = ["b", "i", "u", "strike", "smallCaps", "caps", "vertAlign"]
FLAG_NAMES = {"b": "Bold", "i": "Italic", "u": "Underline", "strike": "Strikethrough", "smallCaps": "Small Caps", "caps": "All Caps"}


def read_flags(rpr) -> dict:
    flags = {}
    for tag in ("b", "i", "strike", "smallCaps", "caps"):
        el = rpr.find(w(tag))
        if el is not None:
            flags[tag] = is_on(el)
    u = rpr.find(w("u"))
    if u is not None:
        flags["u"] = is_on(u)
    va = rpr.find(w("vertAlign"))
    if va is not None:
        flags["vertAlign"] = wval(va) if wval(va) in ("superscript", "subscript") else False
    return flags


# --------------------------------------------------------------------------- sanitizer


class Sanitizer:
    def __init__(self, options: Options, report: Report):
        self.o = options
        self.r = report
        self.styles: Styles | None = None

    # ---------------------------------------------------------- package level

    def run(self, data: bytes) -> bytes:
        try:
            zin = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as exc:
            raise ValueError("Not a valid .docx file (expected a Word 2007+ document)") from exc
        names = zin.namelist()
        if "word/document.xml" not in names:
            raise ValueError("Not a Word document: word/document.xml is missing")

        parts: dict[str, etree._Element] = {}
        parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False, huge_tree=True)

        def load(name):
            if name in names and name not in parts:
                parts[name] = etree.fromstring(zin.read(name), parser)
            return parts.get(name)

        styles_root = load("word/styles.xml")
        self.styles = Styles(styles_root)
        dropped: set[str] = set()

        for name in CONTENT_PARTS:
            root = load(name)
            if root is not None:
                self.clean_part(root, is_notes=name != "word/document.xml")

        if self.o.remove_comments:
            dropped |= {n for n in COMMENT_PARTS if n in names}
            if dropped:
                self.r.add("comment parts removed", len(dropped))
                self.drop_package_refs(load, dropped)

        if self.o.strip_rsid:
            settings = load("word/settings.xml")
            if settings is not None:
                for el in settings.findall(w("rsids")):
                    settings.remove(el)

        if styles_root is not None and self.o.prune_unused_styles:
            self.prune_styles(styles_root, zin, names, parts, parser, dropped)

        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in dropped:
                    continue
                if info.filename in parts:
                    payload = etree.tostring(parts[info.filename], xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    payload = zin.read(info.filename)
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = info.external_attr
                zout.writestr(zi, payload)
        return out.getvalue()

    def drop_package_refs(self, load, dropped: set[str]) -> None:
        targets = {n.split("/", 1)[1] for n in dropped}
        rels = load("word/_rels/document.xml.rels")
        if rels is not None:
            for rel in list(rels):
                if rel.get("Target", "").lstrip("/").removeprefix("word/") in targets:
                    rels.remove(rel)
        ct = load("[Content_Types].xml")
        if ct is not None:
            for ov in list(ct):
                if ov.get("PartName", "").lstrip("/") in dropped:
                    ct.remove(ov)

    # ---------------------------------------------------------- per part

    def clean_part(self, root, is_notes: bool) -> None:
        o = self.o
        containers = [root]
        if is_notes:
            # Leave separator / continuation notes alone.
            containers = [n for n in root if n.get(w("type")) in (None, "normal")]
        for c in containers:
            if o.accept_changes:
                self.accept_changes(c)
            if o.remove_comments:
                self.remove_comments(c)
            if o.remove_hidden_text:
                self.remove_hidden(c)
            if o.unwrap_fields:
                self.unwrap_fields(c)
            self.remove_junk(c)
            if o.remove_bookmarks:
                n = 0
                for el in all_of(c, w("bookmarkStart"), w("bookmarkEnd")):
                    remove(el)
                    n += 1
                self.r.add("bookmarks removed", n // 2 or n)
            if o.unwrap_hyperlinks:
                n = 0
                for el in list(c.iter(w("hyperlink"))):
                    unwrap(el)
                    n += 1
                self.r.add("hyperlinks flattened", n)
            if o.unwrap_content_controls:
                self.unwrap_wrappers(c)
            if o.remove_images:
                self.remove_images(c)
            if o.strip_direct_formatting:
                self.strip_formatting(c)
            if o.normalize_styles:
                self.normalize_styles(c)
            for p in list(c.iter(w("p"))):
                self.clean_paragraph_elements(p)
                self.clean_paragraph_text(p)
            if o.remove_empty_paragraphs:
                self.remove_empty_paragraphs(c)
            self.merge_runs(c)
            if o.strip_rsid:
                self.strip_rsid(c)

    # ---------------------------------------------------------- structure

    def accept_changes(self, root) -> None:
        n = 0
        # Deleted table rows
        for trpr in list(root.iter(w("trPr"))):
            if trpr.find(w("del")) is not None:
                remove(trpr.getparent())
                n += 1
        # Deleted paragraph marks: merge paragraph with the next one
        for p in list(root.iter(w("p"))):
            ppr = p.find(w("pPr"))
            rpr = ppr.find(w("rPr")) if ppr is not None else None
            if rpr is None:
                continue
            mark_del = rpr.find(w("del"))
            for ins in rpr.findall(w("ins")):
                rpr.remove(ins)
            if mark_del is None:
                continue
            rpr.remove(mark_del)
            n += 1
            nxt = p.getnext()
            if nxt is not None and nxt.tag == w("p"):
                nxt_ppr = nxt.find(w("pPr"))
                idx = 0 if nxt_ppr is None else nxt.index(nxt_ppr) + 1
                for child in [c for c in p if c.tag != w("pPr")]:
                    nxt.insert(idx, child)
                    idx += 1
                remove(p)
        for tag in ("del", "moveFrom"):
            for el in list(root.iter(w(tag))):
                remove(el)
                n += 1
        for tag in ("ins", "moveTo"):
            for el in list(root.iter(w(tag))):
                parent = el.getparent()
                if parent is not None and parent.tag in (w("trPr"), w("rPr")):
                    remove(el)
                else:
                    unwrap(el)
                n += 1
        change_tags = [
            "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange", "tcPrChange",
            "tblGridChange", "tblPrExChange", "numberingChange", "cellIns", "cellDel", "cellMerge",
            "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
            "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
            "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
        ]
        for el in all_of(root, *(w(t) for t in change_tags)):
            remove(el)
            n += 1
        self.r.add("tracked changes accepted", n)

    def remove_comments(self, root) -> None:
        n = 0
        for el in all_of(root, w("commentRangeStart"), w("commentRangeEnd")):
            remove(el)
        for el in list(root.iter(w("commentReference"))):
            run = el.getparent()
            remove(el)
            n += 1
            if run is not None and run.tag == w("r") and all(c.tag == w("rPr") for c in run):
                remove(run)
        self.r.add("comments removed", n)

    def remove_hidden(self, root) -> None:
        n = 0
        for r in list(root.iter(w("r"))):
            rpr = r.find(w("rPr"))
            if rpr is not None and (is_on(rpr.find(w("vanish"))) or is_on(rpr.find(w("specVanish")))):
                if not any(c.tag in REF_RUN_TAGS for c in r):
                    remove(r)
                    n += 1
        self.r.add("hidden text runs removed", n)

    def unwrap_fields(self, root) -> None:
        n = 0
        for fs in list(root.iter(w("fldSimple"))):
            unwrap(fs)
            n += 1
        stack: list[str] = []
        for r in list(root.iter(w("r"))):
            for child in list(r):
                if child.tag == w("rPr"):
                    continue
                if child.tag == w("fldChar"):
                    kind = wval(child, "fldCharType")
                    if kind == "begin":
                        stack.append("instr")
                        n += 1
                    elif kind == "separate" and stack:
                        stack[-1] = "result"
                    elif kind == "end" and stack:
                        stack.pop()
                    r.remove(child)
                elif child.tag in (w("instrText"), w("delInstrText")) or "instr" in stack:
                    r.remove(child)
            if all(c.tag == w("rPr") for c in r):
                remove(r)
        self.r.add("fields flattened", n)

    def remove_junk(self, root) -> None:
        for el in all_of(root, *JUNK_TAGS):
            remove(el)

    def unwrap_wrappers(self, root) -> None:
        n = 0
        for sdt in list(root.iter(w("sdt"))):
            content = sdt.find(w("sdtContent"))
            if content is not None:
                unwrap(content)
            unwrap(sdt, skip=(w("sdtPr"), w("sdtEndPr")))
            n += 1
        for tag, props in (("smartTag", "smartTagPr"), ("customXml", "customXmlPr")):
            for el in list(root.iter(w(tag))):
                unwrap(el, skip=(w(props),))
                n += 1
        self.r.add("content controls/smart tags flattened", n)

    def remove_images(self, root) -> None:
        n = 0
        for el in all_of(root, f"{{{MC_NS}}}AlternateContent", w("drawing"), w("pict"), w("object")):
            if el.getparent() is not None:
                remove(el)
                n += 1
        self.r.add("images/text boxes removed", n)

    # ---------------------------------------------------------- formatting

    RPR_KEEP_ALWAYS = {w("rtl"), w("cs")}
    RPR_KEEP_DIRECT = {w("b"), w("bCs"), w("i"), w("iCs"), w("u"), w("strike"), w("smallCaps"), w("caps"), w("vertAlign")}
    PPR_KEEP = {w("pStyle"), w("numPr"), w("sectPr"), w("bidi")}

    def strip_formatting(self, root) -> None:
        o, st = self.o, self.styles
        runs_changed = 0
        for r in root.iter(w("r")):
            rpr = r.find(w("rPr"))
            if rpr is None or any(c.tag in REF_RUN_TAGS for c in r):
                continue
            before = len(rpr)
            rstyle = wval(rpr.find(w("rStyle")))
            keep_style = None
            flags = {}
            if rstyle:
                if o.keep_custom_styles and st.is_custom(rstyle) and st.type(rstyle) == "character":
                    keep_style = rstyle
                elif st.by_id.get(rstyle) is not None and st.by_id[rstyle].find(w("link")) is None:
                    flags.update(st.char_flags(rstyle))
            flags.update(read_flags(rpr))
            active = [k for k in FLAG_ORDER if flags.get(k)]

            if o.character_styles and not keep_style and active:
                for child in list(rpr):
                    if child.tag not in self.RPR_KEEP_ALWAYS:
                        rpr.remove(child)
                sid = self.char_style_for(flags, active)
                el = etree.Element(w("rStyle"))
                el.set(w("val"), sid)
                rpr.insert(0, el)
            else:
                for child in list(rpr):
                    if child.tag == w("rStyle"):
                        if child.get(w("val")) != keep_style:
                            rpr.remove(child)
                    elif child.tag not in self.RPR_KEEP_ALWAYS | self.RPR_KEEP_DIRECT:
                        rpr.remove(child)
                # Re-apply flags that came from a dropped character style.
                if not keep_style and rstyle:
                    for k in active:
                        if rpr.find(w(k)) is None:
                            el = etree.SubElement(rpr, w(k))
                            if k == "vertAlign":
                                el.set(w("val"), flags[k])
                            elif k == "u":
                                el.set(w("val"), "single")
            if len(rpr) == 0:
                r.remove(rpr)
            if len(rpr) != before or rpr.getparent() is None:
                runs_changed += 1
        self.r.add("runs with local formatting cleaned", runs_changed)

        paras_changed = 0
        for p in root.iter(w("p")):
            ppr = p.find(w("pPr"))
            if ppr is None:
                continue
            removed = 0
            for child in list(ppr):
                if child.tag not in self.PPR_KEEP:
                    ppr.remove(child)
                    removed += 1
            if len(ppr) == 0:
                p.remove(ppr)
            paras_changed += bool(removed)
        self.r.add("paragraphs with local formatting cleaned", paras_changed)

    def char_style_for(self, flags: dict, active: list[str]) -> str:
        names, tags = [], []
        for k in active:
            if k == "vertAlign":
                names.append(flags[k].capitalize())
                tags.append(flags[k])
            else:
                names.append(FLAG_NAMES[k])
                tags.append(k)
        name = " ".join(names)
        sid = name.replace(" ", "")
        base = self.styles.default_id("character")
        result = self.styles.ensure(sid, name, "character", tags, based_on=base)
        self.r.add(f"character style '{name}' applied")
        return result

    NORMALIZE_KEEP = {
        "normal", "title", "subtitle", "quote", "list paragraph", "caption",
        "footnote text", "endnote text", "table of figures",
    }

    def normalize_styles(self, root) -> None:
        st = self.styles
        n = 0
        for ps in list(root.iter(w("pStyle"))):
            sid = wval(ps)
            name = st.name(sid)
            if st.by_id.get(sid) is None:
                target = None
            elif re.fullmatch(r"(heading [1-9]|toc [1-9])", name) or name in self.NORMALIZE_KEEP or name.startswith("list"):
                continue
            elif self.o.keep_custom_styles and st.is_custom(sid):
                continue
            elif name in ("intense quote", "block text"):
                target = st.ensure("Quote", "Quote", "paragraph", based_on=st.default_id("paragraph"))
            else:
                target = None  # default paragraph style (Normal)
            if target is None or target == st.default_id("paragraph"):
                ppr = ps.getparent()
                ppr.remove(ps)
                if len(ppr) == 0:
                    remove(ppr)
            else:
                ps.set(w("val"), target)
            n += 1
        self.r.add("paragraph styles normalized", n)

    # ---------------------------------------------------------- paragraph text

    def tokens(self, p) -> list[tuple[str, etree._Element]]:
        """Inline content of paragraph ``p`` in order, without descending into nested paragraphs."""
        out = []

        def walk(el):
            for child in el:
                tag = child.tag
                if tag in (w("pPr"), w("rPr")) or not isinstance(tag, str):
                    continue
                if tag == w("t"):
                    out.append(("t", child))
                elif tag == w("tab") or tag == w("ptab"):
                    out.append(("tab", child))
                elif tag == w("br") or tag == w("cr"):
                    kind = "page" if wval(child, "type") in ("page", "column") else "br"
                    out.append((kind, child))
                elif tag in OBJECT_TAGS:
                    out.append(("obj", child))
                elif tag == w("softHyphen"):
                    out.append(("shy", child))
                else:
                    walk(child)

        walk(p)
        return out

    @staticmethod
    def visible(kind, el) -> bool:
        return (kind == "t" and (el.text or "").strip() != "") or kind in ("obj", "page")

    def clean_paragraph_elements(self, p) -> None:
        o = self.o
        toks = self.tokens(p)
        first_visible = next((i for i, (k, e) in enumerate(toks) if self.visible(k, e)), len(toks))
        last_visible = max((i for i, (k, e) in enumerate(toks) if self.visible(k, e)), default=-1)
        prev_break = False
        for i, (kind, el) in enumerate(toks):
            if kind == "shy" and o.remove_invisible_chars:
                remove(el)
                self.r.add("soft hyphens removed")
            elif kind == "tab":
                if o.remove_leading_tabs and i < first_visible:
                    remove(el)
                    self.r.add("leading tabs removed")
                elif o.tabs_to_spaces:
                    el.getparent().replace(el, make_t(" "))
                    self.r.add("tabs converted to spaces")
            elif kind == "page" and o.remove_page_breaks:
                remove(el)
                self.r.add("page/column breaks removed")
            elif kind == "br":
                if o.line_breaks == "space":
                    el.getparent().replace(el, make_t(" "))
                    self.r.add("line breaks converted to spaces")
                elif o.line_breaks == "trim" and (i < first_visible or i > last_visible or prev_break):
                    remove(el)
                    self.r.add("stray line breaks removed")
                    continue
            if kind == "br":
                prev_break = True
            elif self.visible(kind, el):
                prev_break = False

    def clean_paragraph_text(self, p) -> None:
        o = self.o
        pairs: list[list] = []  # [char, owning w:t element or None]
        t_nodes = []
        for kind, el in self.tokens(p):
            if kind == "t":
                t_nodes.append(el)
                pairs.extend([ch, el] for ch in (el.text or ""))
            elif kind in ("tab", "br", "page"):
                pairs.append([BREAK, None])
            else:
                pairs.append([OBJECT, None])
        if not t_nodes:
            return
        original = "".join(c for c, _ in pairs)

        def sub(pattern: str, repl, label: str) -> None:
            nonlocal pairs
            s = "".join(c for c, _ in pairs)
            matches = list(re.finditer(pattern, s))
            if not matches:
                return
            out, pos = [], 0
            for m in matches:
                out.extend(pairs[pos:m.start()])
                new = repl(m) if callable(repl) else m.expand(repl)
                owners = [pairs[j][1] for j in range(m.start(), m.end())]
                for k, ch in enumerate(new):
                    out.append([ch, owners[min(k, len(owners) - 1)]])
                pos = m.end()
            out.extend(pairs[pos:])
            pairs = out
            self.r.add(label, len(matches))

        if o.remove_invisible_chars:
            sub("[\u00ad\u200b\u2060\ufeff]+", "", "invisible characters removed")
        if o.collapse_spaces:
            sub("[ \t]{2,}", " ", "multiple spaces collapsed")
            sub(f"(?<![^{BREAK}]) +| +(?![^{BREAK}])", "", "leading/trailing spaces trimmed")
        if o.fix_punctuation_spacing:
            sub(r" +(?=[,;:!?)\]}»”]|\.(?!\w))", "", "spaces before punctuation removed")
            sub(r"(?<=[(\[{¿¡«“]) +", "", "spaces after opening punctuation removed")
        if o.ellipsis:
            sub(r"\.(?: ?\.){2}(?!\.)", "…", "ellipses fixed")
        if o.double_hyphen_to_em_dash:
            sub(r"(?<!-)-{2,3}(?!-)", "—", "double hyphens to em dash")
        if o.spaced_hyphen != "off":
            dash = "–" if o.spaced_hyphen == "en" else "—"
            sub(r"(?<= )[-–](?= )", dash, "spaced hyphens to dash")
        if o.nbsp_before_units:
            sub(r"(?<=\d) (?=[%‰€])", "\u00a0", "non-breaking spaces before units")
        if o.quotes != "off":
            self.smart_quotes(pairs)

        if "".join(c for c, _ in pairs) == original:
            return
        texts = {id(t): [] for t in t_nodes}
        for ch, owner in pairs:
            if owner is not None:
                texts[id(owner)].append(ch)
        for t in t_nodes:
            text = "".join(texts[id(t)])
            if text:
                t.text = text
                if text != text.strip():
                    t.set(XML_SPACE, "preserve")
            else:
                run = t.getparent()
                remove(t)
                if run is not None and run.tag == w("r") and all(c.tag == w("rPr") for c in run):
                    remove(run)

    def smart_quotes(self, pairs) -> None:
        angular = self.o.quotes == "angular"
        dbl = ("«", "»") if angular else ("“", "”")
        opening_ctx = set(" \u00a0\t([{¡¿—–-/«“‘\"'" + BREAK)
        n = 0
        for idx, pair in enumerate(pairs):
            ch = pair[0]
            if ch not in "\"'" and not (angular and ch in "“”"):
                continue
            prev = pairs[idx - 1][0] if idx else ""
            opening = prev == "" or prev in opening_ctx
            if ch == "'":
                new = "‘" if opening else "’"
            elif ch in "“”":
                new = dbl[0] if ch == "“" else dbl[1]
            else:
                new = dbl[0] if opening else dbl[1]
            if new != ch:
                pair[0] = new
                n += 1
        self.r.add("quotes fixed", n)

    # ---------------------------------------------------------- cleanup passes

    def remove_empty_paragraphs(self, root) -> None:
        n = 0
        for p in list(root.iter(w("p"))):
            ppr = p.find(w("pPr"))
            if ppr is not None and ppr.find(w("sectPr")) is not None:
                continue
            if any(self.visible(k, e) for k, e in self.tokens(p)):
                continue
            parent = p.getparent()
            if parent is None:
                continue
            blocks = [c for c in parent if c.tag in (w("p"), w("tbl"))]
            if len(blocks) <= 1:
                continue
            prev, nxt = p.getprevious(), p.getnext()
            if prev is not None and prev.tag == w("tbl") and (nxt is None or nxt.tag == w("sectPr")):
                continue  # Word needs a paragraph after a trailing table
            if p is blocks[-1] and parent.tag == w("tc"):
                continue
            parent.remove(p)
            n += 1
        self.r.add("empty paragraphs removed", n)

    def merge_runs(self, root) -> None:
        n = 0
        simple = {w("rPr"), w("t")}
        for parent in {r.getparent() for r in root.iter(w("r"))}:
            if parent is None:
                continue
            prev = None
            prev_key = None
            for child in list(parent):
                if child.tag != w("r"):
                    prev = None
                    continue
                if all(c.tag == w("rPr") for c in child):
                    parent.remove(child)
                    continue
                if not all(c.tag in simple for c in child):
                    prev = None
                    continue
                rpr = child.find(w("rPr"))
                key = b"" if rpr is None else etree.tostring(rpr, method="c14n")
                if prev is not None and key == prev_key:
                    target = prev.findall(w("t"))[-1]
                    for t in child.findall(w("t")):
                        target.text = (target.text or "") + (t.text or "")
                    target.set(XML_SPACE, "preserve")
                    parent.remove(child)
                    n += 1
                    continue
                ts = child.findall(w("t"))
                for t in ts[1:]:
                    ts[0].text = (ts[0].text or "") + (t.text or "")
                    child.remove(t)
                if len(ts) > 1:
                    ts[0].set(XML_SPACE, "preserve")
                prev, prev_key = child, key
        self.r.add("text runs merged", n)

    def strip_rsid(self, root) -> None:
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            for attr in [a for a in el.attrib if a.startswith(f"{{{W_NS}}}rsid")]:
                del el.attrib[attr]

    # ---------------------------------------------------------- styles.xml

    def prune_styles(self, styles_root, zin, names, parts, parser, dropped) -> None:
        st = self.styles
        used: set[str] = set()
        ref_tags = {w("pStyle"), w("rStyle"), w("tblStyle"), w("numStyleLink"), w("styleLink")}
        for name in names:
            if not (name.startswith("word/") and name.endswith(".xml")) or name in dropped or name == "word/styles.xml":
                continue
            if name in parts:
                root = parts[name]
            else:
                raw = zin.read(name)
                if b"Style" not in raw:
                    continue
                root = etree.fromstring(raw, parser)
            for el in root.iter():
                if el.tag in ref_tags and wval(el):
                    used.add(wval(el))
        for sid, s in st.by_id.items():
            if is_on_attr(s.get(w("default"))):
                used.add(sid)
        # Close over style dependencies
        queue = list(used)
        while queue:
            s = st.by_id.get(queue.pop())
            if s is None:
                continue
            for tag in ("basedOn", "link", "next"):
                ref = wval(s.find(w(tag)))
                if ref and ref not in used:
                    used.add(ref)
                    queue.append(ref)
            for el in s.iter(w("numStyleLink"), w("styleLink")):
                ref = wval(el)
                if ref and ref not in used:
                    used.add(ref)
                    queue.append(ref)
        n = 0
        for sid, s in list(st.by_id.items()):
            if sid not in used and s.get(w("type")) in ("paragraph", "character", "table"):
                styles_root.remove(s)
                del st.by_id[sid]
                n += 1
        self.r.add("unused styles deleted", n)


def sanitize_bytes(data: bytes, options: Options | None = None) -> tuple[bytes, Report]:
    report = Report()
    out = Sanitizer(options or Options(), report).run(data)
    return out, report


def sanitize_file(src, dst, options: Options | None = None) -> Report:
    with open(src, "rb") as fh:
        data = fh.read()
    out, report = sanitize_bytes(data, options)
    with open(dst, "wb") as fh:
        fh.write(out)
    return report
