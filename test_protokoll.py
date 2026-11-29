#!/usr/bin/env python3
"""Smoke-Test: generiert das Beispiel-Protokoll und prueft die ODF-Ausgabe."""

import os
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import protokoll

HERE = os.path.dirname(os.path.abspath(__file__))
EXAMPLE = os.path.join(HERE, "beispiele", "2026-11-19.md")

TEXT_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"


def all_text(elem):
    return "".join(elem.itertext())


def main():
    doc = protokoll.parse_document(EXAMPLE)

    assert doc["title"] == "19.11.2026 – Online", doc["title"]
    assert len(doc["meta"]) == 3, doc["meta"]
    assert len(doc["teilnehmer"]) == 15, len(doc["teilnehmer"])
    present = [t["name"] for t in doc["teilnehmer"] if t["present"]]
    assert present == ["Gerd Rühle", "Jürgen Kolhof", "Hans-Heiner Wüst",
                       "Volker Enders", "Karin Wichert"], present
    assert len(doc["todos"]) == 10, len(doc["todos"])
    assert doc["todos"][0] == ("16.01.25", "SAP Alumni: Einrichtung Subgroup",
                               "Jürgen, Gerd", "")
    assert [s["name"] for s in doc["sections"]] == [
        "Nächste Termine", "Top 1: Organisation", "Top 2: Professionalisierung",
        "Top 3: Digitale Bildung"], [s["name"] for s in doc["sections"]]

    with tempfile.TemporaryDirectory() as tmp:
        odt = os.path.join(tmp, "Protokoll_2026-11-19.odt")
        fodt = os.path.join(tmp, "Protokoll_2026-11-19.fodt")
        protokoll.write_odt(odt, doc)
        protokoll.write_fodt(fodt, doc)

        with zipfile.ZipFile(odt) as z:
            names = z.namelist()
            assert names[0] == "mimetype", names
            assert z.read("mimetype").decode() == protokoll.MIMETYPE
            for part in ("META-INF/manifest.xml", "content.xml", "styles.xml",
                         "meta.xml"):
                assert part in names, part
                ET.fromstring(z.read(part))  # well-formed?
            content = z.read("content.xml").decode("utf-8")
            styles = z.read("styles.xml").decode("utf-8")

        ET.fromstring(open(fodt, encoding="utf-8").read())  # well-formed?

        # Inhaltliche Pruefungen
        for needle in ("#MitRat&amp;Tat Protokoll 19.11.2026 – Online",
                       "Datum:", "Protokollant:", "Gerd Rühle 8",
                       "Anja Modler-Spreitzer 0", "SAP Alumni: Einrichtung Subgroup",
                       "Top 3: Digitale Bildung", "keine Punkte",
                       "Quickstep", "S_B", "10.12.2026"):
            assert needle in content or needle in styles, needle

        root = ET.fromstring(content)
        tables = root.findall(f".//{{{TABLE_NS}}}table")
        assert len(tables) == 2, len(tables)
        tn_rows = tables[0].findall(f"{{{TABLE_NS}}}table-row") + \
            tables[0].find(f"{{{TABLE_NS}}}table-header-rows").findall(
                f"{{{TABLE_NS}}}table-row")
        # 15 TN -> 8 Datenzeilen + 1 Kopfzeile
        assert len(tn_rows) == 9, len(tn_rows)
        todo_rows = tables[1].findall(f"{{{TABLE_NS}}}table-row") + \
            tables[1].find(f"{{{TABLE_NS}}}table-header-rows").findall(
                f"{{{TABLE_NS}}}table-row")
        assert len(todo_rows) == 11, len(todo_rows)  # 10 ToDos + Kopfzeile
        x_count = content.count(">X<")
        assert x_count == 5, x_count  # 5 anwesende Teilnehmer

        lists = root.findall(f".//{{{TEXT_NS}}}list")
        assert lists, "keine Listen gefunden"

    # Vorlage: Kommentare duerfen nicht ins Dokument gelangen
    vorlage = os.path.join(HERE, "vorlage.md")
    vdoc = protokoll.parse_document(vorlage)
    assert vdoc["title"] == "10.12.2026 – HYBRID"
    assert len(vdoc["teilnehmer"]) == 15
    assert vdoc["todos"] == [("DD.MM.JJ", "Aufgabe", "Bearbeiter", "dd.mm.jj")]
    joined = str(vdoc)
    assert "Erfassungsdatei" not in joined and "-->" not in joined
    with tempfile.TemporaryDirectory() as tmp:
        odt = os.path.join(tmp, "v.odt")
        protokoll.write_odt(odt, vdoc)
        with zipfile.ZipFile(odt) as z:
            content = z.read("content.xml").decode("utf-8")
        for leak in ("Erfassungsdatei", "-->", "cp vorlage.md", "Unterpunkt"):
            assert leak not in content, leak
        # leere ToDo-Liste -> Platzhalter-Zeile in der Tabelle
        assert "DD.MM.JJ" in content and "Aufgabe" in content

    print("Alle Tests bestanden.")


if __name__ == "__main__":
    main()
