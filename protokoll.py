#!/usr/bin/env python3
"""MRUT-Meeting-Protokoll-Generator.

Liest eine Markdown-Erfassungsdatei (siehe vorlage.md) und erzeugt daraus
ein fertiges Protokoll als LibreOffice-Writer-Dokument (.odt) und optional
als Flat-ODF (.fodt). Nur Python-Standardbibliothek noetig.

Aufruf:
    python3 protokoll.py eingabe.md                  -> Protokoll_<Datum>.odt
    python3 protokoll.py eingabe.md -o mein.odt      -> benutzerdefinierter Name
    python3 protokoll.py eingabe.md --format fodt    -> nur .fodt
    python3 protokoll.py eingabe.md --format both    -> .odt und .fodt
    python3 protokoll.py ordner/                     -> alle .md im Ordner
"""

import argparse
import os
import re
import sys
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape

MIMETYPE = "application/vnd.oasis.opendocument.text"
HEADER_PREFIX = "#MitRat&Tat Protokoll "

NS = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
    'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
    'xmlns:xlink="http://www.w3.org/1999/xlink" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" '
    'xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"'
)

META_LABELS = {
    "datum": "Datum",
    "protokoll-datum": "Datum",
    "protokollant": "Protokollant",
    "protokollant:in": "Protokollant",
    "teams-ablage": "Link zur MS Teams-Ablage",
    "teams-link": "Link zur MS Teams-Ablage",
    "teams": "Link zur MS Teams-Ablage",
    "link": "Link zur MS Teams-Ablage",
}

CB_RE = re.compile(r"^\[([ xX])\]\s+(.+?)(?:\s+\((\d+)\))?\s*$")
DATE_RE = re.compile(r"(\d{1,2})\.(\d{1,2})\.(\d{4})")


# ---------------------------------------------------------------- Parsing

def parse_inline(text):
    """Zerlegt **fett** und *kursiv* in (stil, text)-Paare."""
    parts = []
    for tok in re.split(r"(\*\*.+?\*\*|\*[^*\n]+?\*)", text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            parts.append(("b", tok[2:-2]))
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            parts.append(("i", tok[1:-1]))
        else:
            parts.append((None, tok))
    return parts


def norm_section(name):
    n = name.strip().lower()
    n = (n.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue")
          .replace("ß", "ss"))
    return n


def parse_document(path):
    with open(path, encoding="utf-8") as f:
        raw_lines = f.read().splitlines()

    doc = {
        "title": "",
        "meta": [],            # (key, value)
        "pre": [],             # freie Absaetze vor dem ersten ## 
        "teilnehmer": [],      # dict(name, nr, present)
        "tn_blocks": [],       # Bloecke nach der Teilnehmer-Tabelle
        "todos": [],           # (vom, was, wer, termin)
        "todo_blocks": [],     # freie Bloecke nach der ToDo-Tabelle
        "sections": [],        # dict(name, blocks) fuer Termine + Tops
    }

    section = None   # None = Kopfbereich, sonst Abschnittsname
    blocks = None    # Blockliste des aktuellen Abschnitts
    last = None      # letzter Block (fuer eingerueckte Fortsetzungszeilen)
    in_comment = False

    def new_block(kind, text, level=1):
        nonlocal last
        b = {"kind": kind, "text": text, "level": level}
        blocks.append(b)
        last = b
        return b

    for line in raw_lines:
        stripped = line.strip()
        if in_comment:
            if "-->" in stripped:
                in_comment = False
            continue
        if stripped.startswith("<!--"):
            if "-->" not in stripped:
                in_comment = True
            continue
        if not stripped:
            continue
        indent = len(line) - len(line.lstrip())

        if stripped.startswith("### "):
            if blocks is not None:
                new_block("sub", stripped[4:].strip())
            continue
        if stripped.startswith("## "):
            name = stripped[3:].strip()
            section = norm_section(name)
            blocks = []
            if section == "teilnehmer":
                blocks = doc["tn_blocks"]
            elif section in ("todos", "to-dos"):
                blocks = doc["todo_blocks"]
            else:
                doc["sections"].append({"name": name, "blocks": blocks,
                                        "key": section})
            last = None
            continue
        if stripped.startswith("# "):
            doc["title"] = stripped[2:].strip()
            section = None
            blocks = None
            continue

        if section is None:
            if stripped.startswith("- "):
                item = stripped[2:].strip()
                if ":" in item:
                    k, v = item.split(":", 1)
                    doc["meta"].append((k.strip(), v.strip()))
                else:
                    doc["pre"].append({"kind": "b1", "text": item, "level": 1})
            else:
                doc["pre"].append({"kind": "p", "text": stripped, "level": 1})
            continue

        if section == "teilnehmer":
            m = CB_RE.match(stripped[2:]) if stripped.startswith("- ") else None
            if m:
                present = m.group(1).lower() == "x"
                doc["teilnehmer"].append({
                    "name": m.group(2).strip(),
                    "nr": m.group(3) or "",
                    "present": present,
                })
                last = None
            elif stripped.startswith("- "):
                new_block("b2" if indent >= 2 else "b1", stripped[2:].strip(),
                          level=2 if indent >= 2 else 1)
            else:
                if last is not None and indent >= 2:
                    last["text"] += " " + stripped
                else:
                    new_block("p", stripped)
            continue

        if section in ("todos", "to-dos"):
            if stripped.startswith("- "):
                item = stripped[2:].strip()
                if "|" in item:
                    cells = [c.strip() for c in item.split("|")]
                    cells += [""] * (4 - len(cells))
                    doc["todos"].append(tuple(cells[:4]))
                    last = None
                else:
                    new_block("b1", item)
            else:
                if last is not None and indent >= 2:
                    last["text"] += " " + stripped
                else:
                    new_block("p", stripped)
            continue

        # generischer Abschnitt (Naechste Termine, Tops, ...)
        if stripped.startswith("- "):
            item = stripped[2:].strip()
            level = 2 if indent >= 2 else 1
            new_block("b2" if level == 2 else "b1", item, level=level)
        else:
            if last is not None and indent >= 2:
                last["text"] += " " + stripped
            else:
                kind = "p"
                if stripped.lower() == "keine punkte":
                    kind = "b1"
                new_block(kind, stripped)

    return doc


# ---------------------------------------------------------------- Rendering

def render_inline(text):
    out = []
    for style, txt in parse_inline(text):
        t = escape(txt)
        if style == "b":
            out.append(f'<text:span text:style-name="S_B">{t}</text:span>')
        elif style == "i":
            out.append(f'<text:span text:style-name="S_I">{t}</text:span>')
        else:
            out.append(t)
    return "".join(out)


def para(style, text):
    return f'<text:p text:style-name="{style}">{render_inline(text)}</text:p>'


def render_blocks(blocks):
    """Rendert eine Liste von Bloecken; aufeinanderfolgende Bullets -> eine Liste."""
    out = []
    open_list = False
    for b in blocks:
        kind, text, level = b["kind"], b["text"], b["level"]
        if kind in ("b1", "b2"):
            if not open_list:
                out.append(f'<text:list text:style-name="L1" '
                           f'text:continue-numbering="false">')
                open_list = True
            pstyle = "P_LI" if kind == "b1" else "P_LI2"
            out.append(f'<text:list-item><text:p text:style-name="{pstyle}">'
                       f'{render_inline(text)}</text:p></text:list-item>')
        else:
            if open_list:
                out.append("</text:list>")
                open_list = False
            out.append(para("P_Normal", text))
    if open_list:
        out.append("</text:list>")
    return "".join(out)


def cell(text, style="C_CELL", pstyle="P_Cell"):
    return (f'<table:table-cell table:style-name="{style}" '
            f'office:value-type="string">'
            f'<text:p text:style-name="{pstyle}">{render_inline(text)}</text:p>'
            f'</table:table-cell>')


def table_xml(name, tstyle, colwidths, header, rows):
    cols = "".join(
        f'<table:table-column table:style-name="COL_{tstyle}_{i}"/>'
        for i in range(len(colwidths)))
    head = "".join(cell(h, "C_HEAD", "P_CellH") for h in header)
    body = []
    for row in rows:
        cells = "".join(cell(c) for c in row)
        body.append(f"<table:table-row>{cells}</table:table-row>")
    return (
        f'<table:table table:name="{name}" table:style-name="{tstyle}">'
        f"{cols}"
        f"<table:table-header-rows><table:table-row>{head}</table:table-row>"
        f"</table:table-header-rows>"
        f"{''.join(body)}"
        f"</table:table>"
    )


def teilnehmer_table(entries):
    rows = []
    for i in range(0, len(entries), 2):
        left = entries[i]
        right = entries[i + 1] if i + 1 < len(entries) else None
        lname = left["name"] + (f" {left['nr']}" if left["nr"] else "")
        lx = "X" if left["present"] else ""
        if right:
            rname = right["name"] + (f" {right['nr']}" if right["nr"] else "")
            rx = "X" if right["present"] else ""
        else:
            rname = rx = ""
        rows.append([lname, lx, rname, rx])
    return table_xml("Teilnehmer", "T_TN",
                     ["6.0cm", "2.5cm", "6.0cm", "2.5cm"],
                     ["Vorname Name", "Teilnahme", "Vorname Name", "Teilnahme"],
                     rows)


def todos_table(todos):
    rows = list(todos)
    if not rows:
        rows = [("DD.MM.JJ", "Aufgabe", "Bearbeiter", "dd.mm.jj")]
    return table_xml("ToDos", "T_TD",
                     ["2.4cm", "8.2cm", "3.6cm", "2.8cm"],
                     ["Vom", "Was", "Wer", "Termin"], rows)


def render_body(doc):
    out = []
    for k, v in doc["meta"]:
        label = META_LABELS.get(k.lower(), k)
        out.append(
            f'<text:p text:style-name="P_Meta">'
            f'<text:span text:style-name="S_B">{escape(label)}:</text:span> '
            f'{escape(v)}</text:p>')
    for b in doc["pre"]:
        out.append(para("P_Normal", b["text"]))

    if doc["teilnehmer"] or doc["tn_blocks"]:
        out.append(para("P_Label", "Teilnehmer:"))
        if doc["teilnehmer"]:
            out.append(teilnehmer_table(doc["teilnehmer"]))
        out.append(render_blocks(doc["tn_blocks"]))

    if doc["todos"] or doc["todo_blocks"]:
        out.append(para("P_Label", "ToDos:"))
        out.append(todos_table(doc["todos"]))
        out.append(render_blocks(doc["todo_blocks"]))

    for sec in doc["sections"]:
        key = sec["key"]
        if key.startswith("top"):
            out.append(para("P_H2", sec["name"]))
        else:
            out.append(para("P_Label", sec["name"] + ":"))
        out.append(render_blocks(sec["blocks"]))

    return "".join(out)


# ---------------------------------------------------------------- ODF-Dateien

CONTENT_AUTOSTYLES = """
    <style:style style:name="P_Label" style:family="paragraph">
      <style:paragraph-properties fo:margin-top="0.55cm" fo:margin-bottom="0.15cm"/>
      <style:text-properties style:font-name="Liberation Sans" fo:font-weight="bold" fo:font-size="12pt"/>
    </style:style>
    <style:style style:name="P_H2" style:family="paragraph">
      <style:paragraph-properties fo:margin-top="0.45cm" fo:margin-bottom="0.15cm"/>
      <style:text-properties style:font-name="Liberation Sans" fo:font-weight="bold" fo:font-size="13pt"/>
    </style:style>
    <style:style style:name="P_Meta" style:family="paragraph">
      <style:paragraph-properties fo:margin-top="0.05cm" fo:margin-bottom="0.05cm"/>
    </style:style>
    <style:style style:name="P_Normal" style:family="paragraph"/>
    <style:style style:name="P_Cell" style:family="paragraph">
      <style:paragraph-properties fo:margin="0cm" fo:line-height="110%"/>
    </style:style>
    <style:style style:name="P_CellH" style:family="paragraph">
      <style:paragraph-properties fo:margin="0cm"/>
      <style:text-properties fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="P_LI" style:family="paragraph">
      <style:paragraph-properties fo:margin="0cm" fo:line-height="110%"/>
    </style:style>
    <style:style style:name="P_LI2" style:family="paragraph">
      <style:paragraph-properties fo:margin="0cm" fo:line-height="110%"/>
    </style:style>
    <style:style style:name="S_B" style:family="text">
      <style:text-properties fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="S_I" style:family="text">
      <style:text-properties fo:font-style="italic"/>
    </style:style>
    <style:style style:name="T_TN" style:family="table">
      <style:table-properties style:width="17cm" table:align="left"/>
    </style:style>
    <style:style style:name="T_TD" style:family="table">
      <style:table-properties style:width="17cm" table:align="left"/>
    </style:style>
    <style:style style:name="COL_T_TN_0" style:family="table-column"><style:table-column-properties style:column-width="6.0cm"/></style:style>
    <style:style style:name="COL_T_TN_1" style:family="table-column"><style:table-column-properties style:column-width="2.5cm"/></style:style>
    <style:style style:name="COL_T_TN_2" style:family="table-column"><style:table-column-properties style:column-width="6.0cm"/></style:style>
    <style:style style:name="COL_T_TN_3" style:family="table-column"><style:table-column-properties style:column-width="2.5cm"/></style:style>
    <style:style style:name="COL_T_TD_0" style:family="table-column"><style:table-column-properties style:column-width="2.4cm"/></style:style>
    <style:style style:name="COL_T_TD_1" style:family="table-column"><style:table-column-properties style:column-width="8.2cm"/></style:style>
    <style:style style:name="COL_T_TD_2" style:family="table-column"><style:table-column-properties style:column-width="3.6cm"/></style:style>
    <style:style style:name="COL_T_TD_3" style:family="table-column"><style:table-column-properties style:column-width="2.8cm"/></style:style>
    <style:style style:name="C_CELL" style:family="table-cell">
      <style:table-cell-properties fo:border="0.5pt solid #000000" fo:padding="0.06cm" style:vertical-align="middle"/>
    </style:style>
    <style:style style:name="C_HEAD" style:family="table-cell">
      <style:table-cell-properties fo:border="0.5pt solid #000000" fo:padding="0.06cm" fo:background-color="#e8e8e8" style:vertical-align="middle"/>
    </style:style>
"""


def content_xml(doc):
    body = render_body(doc)
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<office:document-content {NS} office:version="1.2">'
        f"<office:automatic-styles>{CONTENT_AUTOSTYLES}</office:automatic-styles>"
        f"<office:body><office:text>{body}</office:text></office:body>"
        f"</office:document-content>"
    )


def styles_xml(header_title):
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<office:document-styles {NS} office:version="1.2">'
        "<office:font-face-decls>"
        '<style:font-face style:name="Liberation Serif" svg:font-family="&apos;Liberation Serif&apos;" style:font-family-generic="roman" style:font-pitch="variable"/>'
        '<style:font-face style:name="Liberation Sans" svg:font-family="&apos;Liberation Sans&apos;" style:font-family-generic="swiss" style:font-pitch="variable"/>'
        "</office:font-face-decls>"
        "<office:styles>"
        '<style:default-style style:family="paragraph">'
        '<style:paragraph-properties fo:line-height="115%"/>'
        '<style:text-properties style:font-name="Liberation Serif" fo:font-size="11pt" fo:language="de" fo:country="DE"/>'
        "</style:default-style>"
        '<style:style style:name="HeaderP" style:family="paragraph">'
        '<style:paragraph-properties text:align="center" fo:border-bottom="0.5pt solid #000000" fo:padding-bottom="0.1cm" fo:margin-bottom="0.35cm"/>'
        '<style:text-properties style:font-name="Liberation Sans" fo:font-weight="bold" fo:font-size="10pt"/>'
        "</style:style>"
        '<text:list-style style:name="L1">'
        '<text:list-level-style-bullet text:level="1" text:style-name="L1N1" text:bullet-char="-" style:num-format="">'
        '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
        '<style:list-level-label-alignment fo:label-followed-by="positioning" fo:list-tab-pos="0.5cm" fo:text-align="start"/>'
        "</style:list-level-properties></text:list-level-style-bullet>"
        '<text:list-level-style-bullet text:level="2" text:style-name="L1N2" text:bullet-char="–" style:num-format="">'
        '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
        '<style:list-level-label-alignment fo:label-followed-by="positioning" fo:list-tab-pos="1.0cm" fo:text-align="start"/>'
        "</style:list-level-properties></text:list-level-style-bullet>"
        "</text:list-style>"
        '<style:style style:name="L1N1" style:family="text"><style:text-properties fo:margin-left="0.5cm"/></style:style>'
        '<style:style style:name="L1N2" style:family="text"><style:text-properties fo:margin-left="1.0cm"/></style:style>'
        "</office:styles>"
        "<office:automatic-styles>"
        '<style:page-layout style:name="pm1">'
        '<style:page-layout-properties fo:page-width="21.0cm" fo:page-height="29.7cm" style:print-orientation="portrait" fo:margin-top="1.8cm" fo:margin-bottom="1.8cm" fo:margin-left="2cm" fo:margin-right="2cm"/>'
        "</style:page-layout>"
        "</office:automatic-styles>"
        "<office:master-styles>"
        '<style:master-page style:name="Standard" style:page-layout-name="pm1">'
        "<style:header>"
        f'<text:p text:style-name="HeaderP">{escape(header_title)}</text:p>'
        "</style:header>"
        "</style:master-page>"
        "</office:master-styles>"
        "</office:document-styles>"
    )


def meta_xml(doc):
    now = datetime.now().isoformat(timespec="seconds")
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<office:document-meta {NS} office:version="1.2">'
        "<office:meta>"
        f"<dc:title>{escape(HEADER_PREFIX + doc['title'])}</dc:title>"
        f"<dc:date>{now}</dc:date>"
        f"<meta:creation-date>{now}</meta:creation-date>"
        f'<meta:generator>protokoll.py</meta:generator>'
        "</office:meta></office:document-meta>"
    )


MANIFEST_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'
    f'<manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="{MIMETYPE}"/>'
    '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
    '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'
    '<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>'
    "</manifest:manifest>"
)


def write_odt(path, doc):
    content = content_xml(doc)
    styles = styles_xml(HEADER_PREFIX + doc["title"])
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype", (2026, 1, 1, 0, 0, 0)),
                   MIMETYPE, compress_type=zipfile.ZIP_STORED)
        z.writestr("META-INF/manifest.xml", MANIFEST_XML)
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)
        z.writestr("meta.xml", meta_xml(doc))


def write_fodt(path, doc):
    flat = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<office:document {NS} office:version="1.2" office:mimetype="{MIMETYPE}">'
        "<office:font-face-decls>"
        '<style:font-face style:name="Liberation Serif" svg:font-family="&apos;Liberation Serif&apos;" style:font-family-generic="roman" style:font-pitch="variable"/>'
        '<style:font-face style:name="Liberation Sans" svg:font-family="&apos;Liberation Sans&apos;" style:font-family-generic="swiss" style:font-pitch="variable"/>'
        "</office:font-face-decls>"
        + "<office:styles>"
        + styles_xml(HEADER_PREFIX + doc["title"]).split("<office:styles>", 1)[1].rsplit("</office:document-styles>", 1)[0]
        + f"<office:automatic-styles>{CONTENT_AUTOSTYLES}</office:automatic-styles>"
        + f"<office:body><office:text>{render_body(doc)}</office:text></office:body>"
        + "</office:document>"
    )
    with open(path, "w", encoding="utf-8") as f:
        f.write(flat)


def default_name(doc, base_dir, ext):
    m = DATE_RE.search(doc["title"])
    if m:
        d, mo, y = m.groups()
        name = f"Protokoll_{y}-{int(mo):02d}-{int(d):02d}.{ext}"
    else:
        name = f"Protokoll.{ext}"
    return os.path.join(base_dir, name)


def generate(md_path, out_path=None, fmt="odt"):
    doc = parse_document(md_path)
    if not doc["title"]:
        raise ValueError(f"{md_path}: keine Ueberschrift ( '# <Datum> - <Modus>' ) gefunden")
    base_dir = os.path.dirname(os.path.abspath(md_path))
    if fmt in ("odt", "both"):
        out = out_path if out_path and fmt == "odt" else (
            out_path if out_path else default_name(doc, base_dir, "odt"))
        if fmt == "both":
            out = out_path or default_name(doc, base_dir, "odt")
        write_odt(out, doc)
        print(f"  -> {out}")
    if fmt in ("fodt", "both"):
        base = out_path if out_path else default_name(doc, base_dir, "odt")
        fodt = os.path.splitext(base)[0] + ".fodt"
        write_fodt(fodt, doc)
        print(f"  -> {fodt}")
    return doc


def main(argv=None):
    ap = argparse.ArgumentParser(description="MRUT-Protokoll aus Markdown erzeugen")
    ap.add_argument("eingabe", help="Markdown-Datei oder Ordner mit .md-Dateien")
    ap.add_argument("-o", "--out", help="Ausgabedatei (.odt)")
    ap.add_argument("--format", choices=["odt", "fodt", "both"], default="odt",
                    help="Ausgabeformat (Standard: odt)")
    args = ap.parse_args(argv)

    if os.path.isdir(args.eingabe):
        files = sorted(f for f in os.listdir(args.eingabe) if f.endswith(".md"))
        if not files:
            print(f"Keine .md-Dateien in {args.eingabe}", file=sys.stderr)
            return 1
        for f in files:
            print(f)
            generate(os.path.join(args.eingabe, f), fmt=args.format)
        return 0

    if not os.path.isfile(args.eingabe):
        print(f"Datei nicht gefunden: {args.eingabe}", file=sys.stderr)
        return 1
    print(args.eingabe)
    generate(args.eingabe, out_path=args.out, fmt=args.format)
    return 0


if __name__ == "__main__":
    sys.exit(main())
