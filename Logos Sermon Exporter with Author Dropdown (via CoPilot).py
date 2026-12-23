#!/usr/bin/env python3
r"""
Logos Sermon Exporter
=====================
Bulk-export every sermon from Logos / Verbum Sermon Builder (Sermon Manager)
to Word (.docx) and Markdown (.md) files, plus a spreadsheet index (index.csv).

* Works on Windows and macOS. Needs only Python 3.8+ (no extra packages).
* Read-only: it copies Logos' sermon database and never modifies it.

How to use
----------
Double-click "Export Sermons (Windows).bat" or "Export Sermons (Mac).command",
or run:   python3 logos_sermon_export.py
Then: 1) choose your Logos folder  2) choose an output folder  3) click Export.

Command line (no window):
    python3 logos_sermon_export.py --logos "<Logos folder>" --out "<output folder>" [--include-templates]

Where Logos keeps its data (auto-detected; this is the folder to pick if asked):
    Windows: %LOCALAPPDATA%\Logos  (or wherever you installed Logos, e.g. D:\Logos)
    Mac:     ~/Library/Application Support/Logos4
"""
import argparse
import csv
import glob
import json
import os
import pathlib
import re
import sqlite3
import sys
import tempfile
import threading
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

VERSION = "1.0"
APP_TITLE = "Logos Sermon Exporter"
HERE = os.path.dirname(os.path.abspath(__file__))

BOOKS = {
    1: "Genesis", 2: "Exodus", 3: "Leviticus", 4: "Numbers", 5: "Deuteronomy", 6: "Joshua", 7: "Judges",
    8: "Ruth", 9: "1 Samuel", 10: "2 Samuel", 11: "1 Kings", 12: "2 Kings", 13: "1 Chronicles",
    14: "2 Chronicles", 15: "Ezra", 16: "Nehemiah", 17: "Esther", 18: "Job", 19: "Psalm", 20: "Proverbs",
    21: "Ecclesiastes", 22: "Song of Songs", 23: "Isaiah", 24: "Jeremiah", 25: "Lamentations", 26: "Ezekiel",
    27: "Daniel", 28: "Hosea", 29: "Joel", 30: "Amos", 31: "Obadiah", 32: "Jonah", 33: "Micah", 34: "Nahum",
    35: "Habakkuk", 36: "Zephaniah", 37: "Haggai", 38: "Zechariah", 39: "Malachi",
    61: "Matthew", 62: "Mark", 63: "Luke", 64: "John", 65: "Acts", 66: "Romans", 67: "1 Corinthians",
    68: "2 Corinthians", 69: "Galatians", 70: "Ephesians", 71: "Philippians", 72: "Colossians",
    73: "1 Thessalonians", 74: "2 Thessalonians", 75: "1 Timothy", 76: "2 Timothy", 77: "Titus",
    78: "Philemon", 79: "Hebrews", 80: "James", 81: "1 Peter", 82: "2 Peter", 83: "1 John", 84: "2 John",
    85: "3 John", 86: "Jude", 87: "Revelation",
}

QUOTE_KINDS = ("blockquote", "passage", "clipping", "illustration")


# ================================================================ finding the database

def default_logos_folders():
    """Likely Logos/Verbum data folders on this computer, best guess first."""
    cands = []
    if sys.platform == "darwin":
        support = os.path.expanduser("~/Library/Application Support")
        cands += [os.path.join(support, n) for n in ("Logos4", "Verbum", "Logos", "Verbum4")]
    elif os.name == "nt":
        try:
            import winreg
            for product in ("Logos4", "Verbum", "Logos", "Verbum4"):
                try:
                    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\{product}") as k:
                        cands.append(winreg.QueryValueEx(k, "InstallDirectory")[0])
                except OSError:
                    pass
        except ImportError:
            pass
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            cands += [os.path.join(local, "Logos"), os.path.join(local, "Verbum")]
    # the script itself may have been dropped inside the Logos folder
    cands += [HERE, os.path.dirname(HERE)]
    out, seen = [], set()
    for c in cands:
        key = os.path.normcase(os.path.abspath(c))
        if c and key not in seen and os.path.isdir(c):
            seen.add(key)
            out.append(c)
    return out


def find_sermon_dbs(folder):
    """Every Sermon.db at or below `folder` (one per Logos account), newest first."""
    if not folder:
        return []
    folder = os.path.expanduser(folder.strip().strip('"'))
    if folder.endswith(".app"):  # Mac user picked the application -> use its data folder
        folder = os.path.expanduser("~/Library/Application Support/Logos4")
    if os.path.isfile(folder):
        return [folder] if os.path.basename(folder).lower() == "sermon.db" else []
    if not os.path.isdir(folder):
        return []
    patterns = [
        ("Documents", "*", "Documents", "Sermon", "Sermon.db"),  # Logos folder
        ("*", "Documents", "Sermon", "Sermon.db"),               # its Documents folder
        ("Documents", "Sermon", "Sermon.db"),                    # an account folder
        ("Sermon", "Sermon.db"),
        ("Sermon.db",),
    ]
    found = {}
    for p in patterns:
        for db in glob.glob(os.path.join(folder, *p)):
            found[os.path.normcase(os.path.abspath(db))] = db
    if not found:  # last resort: shallow walk
        base_depth = folder.rstrip(os.sep).count(os.sep)
        for root, dirs, files in os.walk(folder):
            if root.count(os.sep) - base_depth >= 5:
                dirs[:] = []
            if "Sermon.db" in files:
                db = os.path.join(root, "Sermon.db")
                found[os.path.normcase(os.path.abspath(db))] = db
    return sorted(found.values(), key=os.path.getmtime, reverse=True)


def account_name(db):
    parts = os.path.normpath(db).split(os.sep)
    return parts[-4] if len(parts) >= 4 else "sermons"


def ro_connect(path):
    return sqlite3.connect(pathlib.Path(os.path.abspath(path)).as_uri() + "?mode=ro", uri=True)


def count_sermons(db):
    try:
        con = ro_connect(db)
        n = con.execute("SELECT count(*) FROM Documents WHERE IsDeleted = 0 AND IsTemplate = 0").fetchone()[0]
        con.close()
        return n
    except sqlite3.Error:
        return None


def get_authors(dbs):
    """List distinct nonempty authors across the selected sermon databases."""
    authors = set()
    for db in dbs:
        try:
            con = ro_connect(db)
            try:
                rows = con.execute(
                    "SELECT DISTINCT AuthorName FROM Documents "
                    "WHERE IsDeleted = 0 AND AuthorName IS NOT NULL "
                    "AND TRIM(AuthorName) != ''"
                ).fetchall()
                authors.update(row[0].strip() for row in rows)
            finally:
                con.close()
        except sqlite3.Error:
            continue
    return sorted(authors, key=str.casefold)


# ================================================================ reading sermons

def format_reference(raw):
    """'bible+csb2.64.19.16-64.19.30' -> 'John 19:16–30'."""
    if not raw or not raw.startswith("bible"):
        return raw or ""
    body = raw.split(".", 1)[1] if "." in raw else ""
    parts = [p.split(".") for p in body.split("-")]

    def one(p):
        name = BOOKS.get(int(p[0]), f"Book {p[0]}") if p and p[0].isdigit() else "?"
        if len(p) == 1:
            return name
        if len(p) == 2:
            return f"{name} {p[1]}"
        return f"{name} {p[1]}:{p[2]}"

    if len(parts) == 1:
        return one(parts[0])
    a, b = parts[0], parts[-1]
    if a[0] != b[0]:
        return f"{one(a)} – {one(b)}"
    if len(a) >= 3 and len(b) >= 3:
        return f"{one(a)}–{b[2]}" if a[1] == b[1] else f"{one(a)}–{b[1]}:{b[2]}"
    if len(a) == 2 and len(b) == 2:
        return f"{one(a)}–{b[1]}"
    return f"{one(a)}–{':'.join(b[1:3])}"


def format_tag(raw):
    t = raw[3:] if raw.startswith("bk.") else raw
    t = re.sub(r"^(pt:|[%$#*@^&])", "", t)
    return re.sub(r"(?<=[a-z])(?=[A-Z])", " ", t)


def safe_filename(s, limit=120):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s or "Untitled").strip().rstrip(".")
    return (s or "Untitled")[:limit]


def parse_runs(xml):
    """Logos rich-text markup -> list of (text, format-dict)."""
    if not xml:
        return []
    try:
        root = ET.fromstring(f"<root>{xml}</root>")
    except ET.ParseError:
        return [(re.sub(r"<[^>]+>", "", xml), {})]
    out = []

    def walk(el, inherited):
        fmt = dict(inherited)
        a = el.attrib
        if a.get("FontBold") == "True":
            fmt["bold"] = True
        if a.get("FontItalic") == "True":
            fmt["italic"] = True
        if a.get("HasUnderline") == "True":
            fmt["underline"] = True
        if a.get("FontVariant") in ("Superscript", "Subscript"):
            fmt["variant"] = a["FontVariant"]
        if a.get("FontCapitals"):
            fmt["smallcaps"] = True
        if el.tag == "Span" and "Highlight" in a.get("NamedStyle", ""):
            fmt["highlight"] = True
        if el.tag == "Paragraph" and out:
            out.append(("\n", {}))
        if el.tag == "Run":
            out.append((a.get("Text", ""), fmt))
        for child in el:
            walk(child, fmt)

    walk(root, {})
    return out


def plain(xml):
    return "".join(t for t, _ in parse_runs(xml)).strip()


def snapshot_db(path):
    """Copy the live database (including unsaved WAL changes) without touching Logos' copy."""
    tmp = os.path.join(tempfile.mkdtemp(prefix="sermon_export_"), "Sermon.db")
    src = ro_connect(path)
    dst = sqlite3.connect(tmp)
    src.backup(dst)
    src.close()
    dst.row_factory = sqlite3.Row
    return dst


def load_sermons(db, include_templates, author=None):
    con = snapshot_db(db)
    cols = {r[1] for r in con.execute("PRAGMA table_info(Documents)")}
    q = "SELECT * FROM Documents WHERE IsDeleted = 0"
    if not include_templates and "IsTemplate" in cols:
        q += " AND IsTemplate = 0"
    docs = [dict(r) for r in con.execute(q)]
    if author is not None:
        docs = [d for d in docs if (d.get("AuthorName") or "").strip().casefold() == author.strip().casefold()]
    for d in docs:
        d["blocks"] = [dict(r) for r in con.execute(
            "SELECT * FROM Blocks WHERE DocumentId = ? AND IsDeleted = 0 ORDER BY Rank", (d["Id"],))]
        try:
            d["occasions"] = json.loads(d.get("OccasionsJson") or "[]") or []
        except ValueError:
            d["occasions"] = []
        try:
            tags = json.loads(d.get("TagsJson") or "{}") or {}
        except ValueError:
            tags = {}
        d["passages"] = [format_reference(t.get("raw")) for t in tags.get("referenceTags", [])]
        d["topics"] = [format_tag(t.get("raw", "")) for t in tags.get("topicTags", [])]
        d["topics"] += [t if isinstance(t, str) else t.get("raw", "") for t in tags.get("miscellaneousTags", [])]
        dates = sorted(o.get("date", "") for o in d["occasions"] if o.get("date"))
        d["first_date"] = dates[0] if dates else (d.get("Date") or "")[:10]
        d["summary"] = plain(d.get("Description"))
    con.close()
    docs.sort(key=lambda d: (d["first_date"] or "9999", d.get("Title") or ""))
    return docs


def block_label(b):
    """Citation line for Bible passage / clipping blocks."""
    try:
        if b["Kind"] == "passage" and b.get("PassageJson"):
            j = json.loads(b["PassageJson"])
            ref = j.get("reference", {})
            label = ref.get("text") or format_reference(ref.get("raw"))
            abbr = j.get("resource", {}).get("abbreviatedTitle")
            return f"{label} ({abbr})" if abbr else label
        if b["Kind"] == "clipping" and b.get("ClippingJson"):
            return json.loads(b["ClippingJson"]).get("resource", {}).get("title", "")
    except ValueError:
        pass
    return ""


def occasion_lines(d):
    return [" · ".join(x for x in (o.get("date", ""), o.get("venue", ""), o.get("service", "")) if x)
            for o in d["occasions"]]


def meta_items(d):
    series = d.get("Series") or ""
    if series and d.get("SeriesNumber"):
        series += f" (#{d['SeriesNumber']})"
    return [(k, v) for k, v in (
        ("Series", series),
        ("Passage", "; ".join(d["passages"])),
        ("Preached", " | ".join(occasion_lines(d))),
        ("Author", d.get("AuthorName") or ""),
        ("Topics", ", ".join(d["topics"])),
        ("Summary", d["summary"]),
    ) if v]


# ================================================================ Word (.docx) writer (no dependencies)

DOCX_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"""

DOCX_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"""

DOCX_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""


def _style(sid, name, size, bold=False, italic=False, color=None, before=0, after=60, outline=None, indent=0):
    ppr = f'<w:spacing w:before="{before}" w:after="{after}"/>'
    if indent:
        ppr += f'<w:ind w:left="{indent}"/>'
    if outline is not None:
        ppr = '<w:keepNext/>' + ppr + f'<w:outlineLvl w:val="{outline}"/>'
    rpr = (("<w:b/>" if bold else "") + ("<w:i/>" if italic else "")
           + (f'<w:color w:val="{color}"/>' if color else "") + f'<w:sz w:val="{size}"/>')
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/>'
            f'<w:basedOn w:val="Normal"/><w:qFormat/><w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


DOCX_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="40" w:line="264" '
    'w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    + _style("Title", "Title", 48, bold=True, color="1F3864", after=120)
    + _style("Heading1", "heading 1", 32, bold=True, color="2F5496", before=280, after=80, outline=0)
    + _style("Heading2", "heading 2", 28, bold=True, color="2F5496", before=200, after=60, outline=1)
    + _style("Heading3", "heading 3", 24, bold=True, color="1F3864", before=160, after=40, outline=2)
    + _style("Heading4", "heading 4", 22, bold=True, italic=True, color="1F3864", before=120, after=40, outline=3)
    + _style("Quote", "Quote", 22, italic=True, color="404040", indent=576, after=80)
    + _style("Passage", "Bible Passage", 22, indent=576, after=80)
    + _style("Meta", "Sermon Details", 19, color="555555", after=200)
    + '</w:styles>'
)


def _run_xml(text, f=None):
    f = f or {}
    rpr = ""
    if f.get("bold"):
        rpr += "<w:b/>"
    if f.get("italic"):
        rpr += "<w:i/>"
    if f.get("smallcaps"):
        rpr += "<w:smallCaps/>"
    if f.get("underline"):
        rpr += '<w:u w:val="single"/>'
    if f.get("highlight"):
        rpr += '<w:highlight w:val="yellow"/>'
    if f.get("variant") == "Superscript":
        rpr += '<w:vertAlign w:val="superscript"/>'
    elif f.get("variant") == "Subscript":
        rpr += '<w:vertAlign w:val="subscript"/>'
    pieces = []
    for i, line in enumerate(text.split("\n")):
        if i:
            pieces.append("<w:br/>")
        line = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", line)
        if line:
            pieces.append(f'<w:t xml:space="preserve">{escape(line)}</w:t>')
    if not pieces:
        return ""
    return f"<w:r>{'<w:rPr>' + rpr + '</w:rPr>' if rpr else ''}{''.join(pieces)}</w:r>"


def _para_xml(runs_xml, style=None, indent_twips=0, hanging=0, keep_next=False):
    ppr = ""
    if style:
        ppr += f'<w:pStyle w:val="{style}"/>'
    if keep_next:
        ppr += "<w:keepNext/>"
    if indent_twips or hanging:
        ppr += f'<w:ind w:left="{indent_twips}"' + (f' w:hanging="{hanging}"' if hanging else "") + "/>"
    return f"<w:p>{'<w:pPr>' + ppr + '</w:pPr>' if ppr else ''}{runs_xml}</w:p>"


def write_docx(d, path):
    body = [_para_xml(_run_xml(d.get("Title") or "Untitled Sermon"), "Title")]
    meta = []
    for i, (k, v) in enumerate(meta_items(d)):
        meta.append(("<w:r><w:br/></w:r>" if i else "") + _run_xml(f"{k}: ", {"bold": True}) + _run_xml(v))
    if meta:
        body.append(_para_xml("".join(meta), "Meta"))

    number = 0
    for b in d["blocks"]:
        kind = b["Kind"]
        indent = 432 * (b.get("Indent") or 0)
        runs = "".join(_run_xml(t, f) for t, f in parse_runs(b.get("Content")))
        if b.get("Question"):
            runs = _run_xml("Q: ", {"bold": True}) + runs
        number = number + 1 if kind == "number" else 0
        if kind.startswith("heading"):
            lvl = int(kind[-1]) if kind[-1].isdigit() else 1
            body.append(_para_xml(runs, f"Heading{min(lvl, 4)}"))
        elif kind == "bullet":
            body.append(_para_xml(_run_xml("•\t") + runs, None, indent + 432, 288))
        elif kind == "number":
            body.append(_para_xml(_run_xml(f"{number}.\t") + runs, None, indent + 432, 360))
        elif kind in QUOTE_KINDS:
            label = block_label(b)
            if label:
                body.append(_para_xml(_run_xml(label, {"bold": True}), "Passage", indent + 576, keep_next=True))
            body.append(_para_xml(runs, "Passage" if kind == "passage" else "Quote", indent + 576))
        else:
            body.append(_para_xml(runs, None, indent))

    if d.get("Notes"):
        body.append(_para_xml(_run_xml("Notes"), "Heading1"))
        body.append(_para_xml(_run_xml(plain(d["Notes"]))))

    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
        + "".join(body)
        + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" '
          'w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>'
    )
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{escape(d.get("Title") or "")}</dc:title><dc:creator>{escape(d.get("AuthorName") or "")}</dc:creator>'
        f'<cp:keywords>{escape(", ".join(d["topics"]))}</cp:keywords></cp:coreProperties>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", DOCX_CONTENT_TYPES)
        z.writestr("_rels/.rels", DOCX_RELS)
        z.writestr("word/_rels/document.xml.rels", DOCX_DOC_RELS)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", DOCX_STYLES)
        z.writestr("docProps/core.xml", core)


# ================================================================ Markdown writer

def md_runs(runs):
    s = []
    for text, f in runs:
        if not text:
            continue
        if f.get("variant") == "Superscript":
            s.append(f"<sup>{text}</sup>")
            continue
        lead, core, trail = re.match(r"^(\s*)(.*?)(\s*)$", text, re.S).groups()
        if core:
            if f.get("bold"):
                core = f"**{core}**"
            if f.get("italic"):
                core = f"*{core}*"
        s.append(lead + core + trail)
    return "".join(s).replace("\n", "  \n")


def write_md(d, path):
    L = [f"# {d.get('Title') or 'Untitled Sermon'}", ""]
    L += [f"**{k}:** {v}  " for k, v in meta_items(d)]
    L.append("")
    for b in d["blocks"]:
        kind, text = b["Kind"], md_runs(parse_runs(b.get("Content")))
        pad = "  " * (b.get("Indent") or 0)
        if kind.startswith("heading"):
            lvl = int(kind[-1]) if kind[-1].isdigit() else 1
            L += ["", "#" * (lvl + 1) + " " + text.strip(), ""]
        elif kind == "bullet":
            L.append(f"{pad}- {text}")
        elif kind == "number":
            L.append(f"{pad}1. {text}")
        elif kind in QUOTE_KINDS:
            label = block_label(b)
            L.append("")
            if label:
                L.append(f"> **{label}**  ")
            L += ["> " + line for line in text.split("\n")]
            L.append("")
        else:
            # keep phrase indentation without turning lines into Markdown code blocks
            lead = len(text) - len(text.lstrip(" "))
            L += ["&nbsp;" * (lead + 2 * (b.get("Indent") or 0)) + text.lstrip(" "), ""]
    if d.get("Notes"):
        L += ["", "## Notes", "", plain(d["Notes"])]
    with open(path, "w", encoding="utf-8") as f:
        f.write(re.sub(r"\n{3,}", "\n\n", "\n".join(L)).strip() + "\n")


# ================================================================ export

def export_db(db, out, include_templates=False, progress=None, author=None):
    """Export one Sermon.db into `out`. Returns (exported_count, failures)."""
    sermons = load_sermons(db, include_templates, author)
    os.makedirs(os.path.join(out, "Word"), exist_ok=True)
    os.makedirs(os.path.join(out, "Markdown"), exist_ok=True)
    used, rows, failures = set(), [], []
    for i, d in enumerate(sermons, 1):
        if progress:
            progress(i, len(sermons), d.get("Title") or "Untitled")
        base = safe_filename(f"{d['first_date'] or 'undated'} - {d.get('Title') or 'Untitled'}")
        name, n = base, 2
        while name.lower() in used:
            name, n = f"{base} ({n})", n + 1
        used.add(name.lower())
        try:
            write_docx(d, os.path.join(out, "Word", name + ".docx"))
            write_md(d, os.path.join(out, "Markdown", name + ".md"))
        except Exception as e:  # keep going; report at the end
            failures.append((d.get("Title"), repr(e)))
            continue
        rows.append({
            "file": name,
            "first_preached": d["first_date"],
            "title": d.get("Title") or "",
            "series": d.get("Series") or "",
            "series_number": d.get("SeriesNumber") or "",
            "passages": "; ".join(d["passages"]),
            "occasions": " | ".join(occasion_lines(d)),
            "topics": ", ".join(d["topics"]),
            "summary": d["summary"],
            "words": sum(len(plain(b.get("Content")).split()) for b in d["blocks"]),
            "last_modified": d.get("ModifiedDate") or "",
        })
    if rows:
        with open(os.path.join(out, "index.csv"), "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
    return len(rows), failures


def export_all(dbs, out, include_templates=False, progress=None, author=None):
    """Export every account's library. Multiple accounts get their own subfolder."""
    total, failures = 0, []
    for db in dbs:
        dest = out if len(dbs) == 1 else os.path.join(out, account_name(db))
        n, f = export_db(db, dest, include_templates, progress, author)
        total += n
        failures += f
    return total, failures


def default_out_dir():
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    return os.path.join(docs if os.path.isdir(docs) else os.path.expanduser("~"), "Logos Sermon Export")


def open_folder(path):
    import subprocess
    if os.name == "nt":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


# ================================================================ window

def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title(f"{APP_TITLE} {VERSION}")
    root.resizable(False, False)
    frm = ttk.Frame(root, padding=14)
    frm.grid()

    logos_var = tk.StringVar()
    out_var = tk.StringVar(value=default_out_dir())
    found_var = tk.StringVar()
    status_var = tk.StringVar(value="Tip: open Logos and let it finish syncing first, so the export is up to date.")
    tpl_var = tk.BooleanVar(value=False)
    author_var = tk.StringVar(value="All Authors")
    state = {"dbs": []}

    ttk.Label(frm, text="Export Logos sermons to Word and Markdown",
              font=("TkDefaultFont", 12, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))

    def check_logos(*_):
        dbs = find_sermon_dbs(logos_var.get())
        state["dbs"] = dbs
        authors = get_authors(dbs)
        author_dropdown["values"] = ["All Authors"] + authors
        if author_var.get() not in author_dropdown["values"]:
            author_var.set("All Authors")
        if not dbs:
            found_var.set("✗  No sermon library found here. Choose the folder where Logos keeps its data.")
        else:
            counts = [count_sermons(db) for db in dbs]
            s = f"✓  Found {sum(c or 0 for c in counts)} sermons"
            found_var.set(s + (f" in {len(dbs)} Logos accounts" if len(dbs) > 1 else ""))
        export_btn.state(["!disabled"] if dbs else ["disabled"])

    def browse_logos():
        start = logos_var.get() if os.path.isdir(logos_var.get()) else os.path.expanduser("~")
        p = filedialog.askdirectory(title="Select your Logos folder", initialdir=start, mustexist=True)
        if p:
            logos_var.set(os.path.normpath(p))
            check_logos()

    def browse_out():
        p = filedialog.askdirectory(title="Select where to save your sermons", initialdir=os.path.expanduser("~"))
        if p:
            out_var.set(os.path.join(os.path.normpath(p), "Logos Sermon Export")
                        if not os.path.basename(p).startswith("Logos Sermon Export") else os.path.normpath(p))

    hint = ("Mac: ~/Library/Application Support/Logos4" if sys.platform == "darwin"
            else "Usually C:\\Users\\<you>\\AppData\\Local\\Logos, or where you installed Logos")

    ttk.Label(frm, text="1.  Logos folder").grid(row=1, column=0, sticky="w")
    ent = ttk.Entry(frm, textvariable=logos_var, width=62)
    ent.grid(row=1, column=1, padx=6, pady=3)
    ent.bind("<FocusOut>", check_logos)
    ent.bind("<Return>", check_logos)
    ttk.Button(frm, text="Browse…", command=browse_logos).grid(row=1, column=2)
    ttk.Label(frm, text=hint, foreground="#777").grid(row=2, column=1, sticky="w", padx=6)
    ttk.Label(frm, textvariable=found_var).grid(row=3, column=1, sticky="w", padx=6, pady=(2, 10))

    ttk.Label(frm, text="2.  Save to").grid(row=4, column=0, sticky="w")
    ttk.Entry(frm, textvariable=out_var, width=62).grid(row=4, column=1, padx=6, pady=3)
    ttk.Button(frm, text="Browse…", command=browse_out).grid(row=4, column=2)
    ttk.Checkbutton(frm, text="Also export sermon templates", variable=tpl_var).grid(
        row=5, column=1, sticky="w", padx=6, pady=(2, 10))

    ttk.Label(frm, text="Author").grid(row=6, column=0, sticky="w")
    author_dropdown = ttk.Combobox(
        frm, textvariable=author_var, values=["All Authors"],
        state="readonly", width=40
    )
    author_dropdown.grid(row=6, column=1, sticky="w", padx=6, pady=5)

    bar = ttk.Progressbar(frm, length=560, mode="determinate")
    bar.grid(row=7, column=0, columnspan=3, sticky="we", pady=(4, 2))
    ttk.Label(frm, textvariable=status_var, foreground="#555", wraplength=560).grid(
        row=8, column=0, columnspan=3, sticky="w")

    def progress(i, total, title):
        root.after(0, lambda: (bar.configure(maximum=total, value=i), status_var.set(f"{i} / {total}   {title[:80]}")))

    def finish(n, failures, out, error):
        export_btn.state(["!disabled"])
        if error:
            status_var.set("Export failed.")
            messagebox.showerror(APP_TITLE, f"Export failed:\n\n{error}")
            return
        status_var.set(f"Done — {n} sermons exported to {out}")
        msg = f"Exported {n} sermons to:\n{out}"
        if failures:
            msg += f"\n\n{len(failures)} could not be exported:\n" + "\n".join(f"• {t}" for t, _ in failures[:10])
        if messagebox.askyesno(APP_TITLE, msg + "\n\nOpen the folder now?"):
            open_folder(out)

    def worker(dbs, out, templates, author):
        try:
            n, failures = export_all(dbs, out, templates, progress, author=author)
            root.after(0, lambda: finish(n, failures, out, None))
        except Exception as e:
            root.after(0, lambda: finish(None, [], out, e))

    def start():
        check_logos()
        out = out_var.get().strip()
        if not state["dbs"] or not out:
            return
        export_btn.state(["disabled"])
        status_var.set("Starting…")
        selected_author = author_var.get()
        if selected_author == "All Authors":
            selected_author = None
        threading.Thread(
            target=worker,
            args=(state["dbs"], out, tpl_var.get(), selected_author),
            daemon=True
        ).start()

    export_btn = ttk.Button(frm, text="3.  Export sermons", command=start)
    export_btn.grid(row=9, column=2, sticky="e", pady=(12, 0))

    guesses = default_logos_folders()
    best = next((g for g in guesses if find_sermon_dbs(g)), guesses[0] if guesses else "")
    logos_var.set(best)
    check_logos()

    root.lift()
    root.attributes("-topmost", True)
    root.after(300, lambda: root.attributes("-topmost", False))
    root.mainloop()


# ================================================================ command line

def run_cli(args):
    folder = args.logos or next((g for g in default_logos_folders() if find_sermon_dbs(g)), None)
    dbs = find_sermon_dbs(folder) if folder else []
    if not dbs:
        sys.exit("No Logos sermon library found. Use --logos to point at your Logos folder.")
    out = args.out or default_out_dir()
    for db in dbs:
        print(f"Found {count_sermons(db)} sermons in {db}")

    def progress(i, total, title):
        print(f"\r  {i}/{total}", end="", flush=True)

    n, failures = export_all(dbs, out, args.include_templates, progress)
    print(f"\nExported {n} sermons to {out}")
    for t, e in failures:
        print(f"  FAILED: {t}: {e}")


def main():
    ap = argparse.ArgumentParser(description="Bulk-export Logos Sermon Builder sermons to Word and Markdown.")
    ap.add_argument("--logos", help="Logos data folder (or a Sermon.db file). Auto-detected if omitted.")
    ap.add_argument("--out", help="Output folder (default: Documents/Logos Sermon Export)")
    ap.add_argument("--include-templates", action="store_true", help="Also export sermon templates")
    ap.add_argument("--no-gui", action="store_true", help="Run in the terminal without a window")
    args = ap.parse_args()

    if args.no_gui or args.logos or args.out:
        run_cli(args)
        return
    try:
        run_gui()
    except ImportError:
        print("The window needs Tkinter, which this Python doesn't have; running in the terminal instead.\n"
              "(Mac tip: install Python from python.org, which includes it.)\n")
        run_cli(args)


if __name__ == "__main__":
    main()
