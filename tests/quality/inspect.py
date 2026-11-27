"""Compare OOXML semantics from saved packages without extracting or evaluating content."""

import hashlib
import json
import posixpath
import re
import sys
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


FEATURES = {
    "docx": "sectPr tbl tr tc gridSpan vMerge numPr fldSimple instrText footnoteReference "
            "endnoteReference commentRangeStart commentRangeEnd commentReference ins del sdt drawing".split(),
    "xlsx": "sheet definedName conditionalFormatting cfRule dataValidation autoFilter mergeCell "
            "tablePart pivotTableDefinition pivotField cacheField chart drawing".split(),
    "pptx": "sldId sp pic graphicFrame grpSp cxnSp transition anim animEffect animMotion "
            "animScale animRot set tbl tr tc chart relIds video audio".split(),
}
ANIMATION_CONTENT = {"cBhvr", "cMediaNode", "bldLst", "anim", "animEffect", "animMotion", "set"}
TEXT_PARTS = {
    "docx": r"word/(document|header\d+|footer\d+|comments\d*|footnotes|endnotes)\.xml",
    "pptx": r"ppt/(slides/slide\d+|notesSlides/notesSlide\d+)\.xml",
}
FAMILIES = re.compile(
    r"/(charts|diagrams|media|embeddings|pivotTables|pivotCache|tables|slideMasters|slideLayouts|"
    r"notesSlides|chartsheets|drawings|queryTables)/|"
    r"^word/(comments|footnotes|endnotes|numbering|header|footer)"
)
MEDIA = re.compile(r"/(media|embeddings)/")


def local(name):
    return name.split("}")[-1]


def child(element, wanted):
    return next((node for node in element if local(node.tag) == wanted), None)


def words(element, tag="t"):
    return "".join(node.text or "" for node in element.iter() if local(node.tag) == tag)


def relationship_source(name):
    if name == "_rels/.rels":
        return ""
    return name.replace("/_rels/", "/").removesuffix(".rels")


def resolve_target(source, target):
    path = unquote(urlsplit(target).path)
    if not path:
        return source
    if path.startswith("/"):
        return path.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source), path))


def cells_by_sheet(parts, relationships):
    strings = parts.get("xl/sharedStrings.xml", ())
    shared = [words(item) for item in strings]
    workbook = parts.get("xl/workbook.xml")
    sheets = {}
    if workbook is None:
        return sheets
    for sheet in (node for node in workbook.iter() if local(node.tag) == "sheet"):
        rel_id = next((value for attribute, value in sheet.attrib.items() if local(attribute) == "id"), "")
        name = sheet.get("name")
        root = parts.get(relationships.get(("xl/workbook.xml", rel_id)))
        if root is None:
            continue
        for cell in (node for node in root.iter() if local(node.tag) == "c"):
            formula, value = child(cell, "f"), child(cell, "v")
            data = value.text if value is not None else None
            kind = cell.get("t", "n")
            if kind == "s" and data is not None:
                data, kind = shared[int(data)], "text"
            elif kind == "inlineStr":
                data, kind = words(cell), "text"
            elif kind == "str":
                kind = "text"
            elif kind == "n" and data is not None:
                try:
                    data = str(Decimal(data).normalize())
                except InvalidOperation:
                    pass
            if data is not None or formula is not None:
                sheets[f"{name}!{cell.get('r')}"] = (
                    None if formula is None else (formula.text or "", formula.get("t"), formula.get("ref")),
                    kind, data,
                )
    return sheets


def snapshot(path):
    ext = Path(path).suffix[1:]
    with ZipFile(path) as archive:
        names = {name for name in archive.namelist() if not name.endswith("/")}
        xml = {name: ET.fromstring(archive.read(name)) for name in names if name.endswith((".xml", ".rels"))}
        media = Counter(hashlib.sha256(archive.read(name)).hexdigest() for name in names if MEDIA.search(name))
    names_lower = {name.lower() for name in names}
    links, broken = {}, set()
    for rels, root in xml.items():
        if not rels.endswith(".rels"):
            continue
        source = relationship_source(rels)
        for relation in root:
            if relation.get("TargetMode") == "External":
                continue
            target = resolve_target(source, relation.get("Target", ""))
            links[source, relation.get("Id")] = target
            if target.lower() not in names_lower:
                broken.add(f"{rels} → {target}")
    elements = Counter()
    empty_timing = 0
    note_placeholders = Counter()
    text = {}
    for name, root in xml.items():
        if name.startswith(("word/", "xl/", "ppt/")):
            elements.update(
                tag for node in root.iter() if (tag := local(node.tag)) in FEATURES[ext]
            )
        if ext == "pptx" and re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
            for timing in (node for node in root.iter() if local(node.tag) == "timing"):
                if any(local(node.tag) in ANIMATION_CONTENT for node in timing.iter()):
                    elements["timing with animation content"] += 1
                else:
                    empty_timing += 1
        if ext == "pptx" and re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", name):
            note_placeholders.update(node.get("type", "unknown") for node in root.iter() if local(node.tag) == "ph")
        pattern = TEXT_PARTS.get(ext)
        if pattern and re.fullmatch(pattern, name):
            runs = [node.text or "" for node in root.iter() if local(node.tag) in {"t", "delText"}]
            content = "".join(runs)
            if content:
                text[name] = content
    return {
        "features": elements, "parts": names, "protected": {name for name in names if FAMILIES.search(name) and not name.endswith(".rels")},
        "media": media, "dangling": broken, "text": text, "emptyTiming": empty_timing,
        "notePlaceholders": note_placeholders,
        "cells": cells_by_sheet(xml, links) if ext == "xlsx" else {},
    }


def compare(before, after, job, marker, scratch):
    edited = job["mode"] == "edit"
    ext = Path(job["input"]).suffix
    comparable_text = {name: value.replace(marker, "") if edited else value for name, value in after["text"].items()}
    text_changes = sorted(name for name, text in before["text"].items() if comparable_text.get(name) != text)
    # A new nonempty story matters too. A notes-only edit in a file without notes is expected.
    text_changes.extend(sorted(name for name, text in comparable_text.items() if text and name not in before["text"]))
    existing_cells = before["cells"]
    cells = after["cells"]
    changed_cells = sorted(address for address, value in existing_cells.items() if cells.get(address) != value)
    added = sorted(cells.keys() - existing_cells.keys())
    expected_cells = [address for address in added if address.rsplit("!", 1)[-1] == scratch and
                      cells[address][0] is not None and cells[address][0][0].upper() == "SUM(19,23)" and
                      cells[address][1:] == ("n", "42")]
    marker_stories = r"word/document\.xml" if ext == ".docx" else r"ppt/notesSlides/notesSlide\d+\.xml"
    def markers(data):
        return sum(text.count(marker) for name, text in data["text"].items() if re.fullmatch(marker_stories, name))

    edit_ok = None
    if edited:
        edit_ok = len(expected_cells) == 1 if ext == ".xlsx" else markers(after) == markers(before) + 1
    return {
        "editVerified": edit_ok,
        "featureDecreases": dict(before["features"] - after["features"]),
        "featureIncreases": dict(after["features"] - before["features"]),
        "missingNotesPlaceholders": dict(before["notePlaceholders"] - after["notePlaceholders"]),
        "removedEmptyTimingContainers": max(0, before["emptyTiming"] - after["emptyTiming"]),
        "changedStories": text_changes,
        "changedExistingCells": len(changed_cells),
        "cellExamples": [{"address": key, "before": existing_cells[key], "after": cells.get(key)} for key in changed_cells[:12]],
        "unexpectedNewCells": sorted(set(added) - (set(expected_cells) if edited else set())),
        "missingProtectedParts": sorted(before["protected"] - after["parts"]),
        "allRemovedParts": sorted(before["parts"] - after["parts"]),
        "allAddedParts": sorted(after["parts"] - before["parts"]),
        "changedMediaPayloads": sum((before["media"] - after["media"]).values()),
        "newDanglingRelationships": sorted(after["dangling"] - before["dangling"]),
    }


def main():
    request = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    originals = {}
    results = {}
    for job in request["jobs"]:
        try:
            path = job["input"]
            if path not in originals:
                originals[path] = snapshot(path)
            saved = snapshot(job["output"])
            results[job["key"]] = compare(originals[path], saved, job, request["marker"], request["scratchCell"])
        except (OSError, ValueError, ET.ParseError, KeyError, IndexError, BadZipFile) as error:
            results[job["key"]] = {"error": str(error)}
    print(json.dumps(results))


if __name__ == "__main__":
    main()
