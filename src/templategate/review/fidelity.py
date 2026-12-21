"""Measure package and drawing losses in the actual Excel review copy."""

from __future__ import annotations

import posixpath
import zlib
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from ..core.messages import Translator


@dataclass(frozen=True)
class Part:
    kind: str
    part: str
    sheet: str | None
    objects: tuple[str, ...] = ()


@dataclass(frozen=True)
class Loss:
    kind: str
    sheet: str | None
    count: int


@dataclass
class FidelityReport:
    missing: list[Loss] = field(default_factory=list)
    restored: list[Loss] = field(default_factory=list)

    def __bool__(self) -> bool:
        return bool(self.missing)

    def lines(self, t: Translator) -> list[str]:
        return [
            t("review.fidelity.sheet" if loss.sheet else "review.fidelity.book",
              sheet=loss.sheet, count=loss.count, kind=t("review.fidelity." + loss.kind))
            for loss in self.missing
        ]


def _xml(archive: ZipFile, name: str) -> ET.Element | None:
    """Optional package XML may be unreadable even when the workbook opens."""
    try:
        return ET.fromstring(archive.read(name))
    except (BadZipFile, EOFError, OSError, RuntimeError, zlib.error,
            ET.ParseError, LookupError, ValueError):
        return None


def _targets(archive: ZipFile, part: str, *, office_only: bool = False) -> dict[str, str]:
    folder, name = posixpath.split(part)
    root = _xml(archive, posixpath.join(folder, "_rels", name + ".rels"))
    if root is None:
        return {}
    return {
        rel.attrib["Id"]: posixpath.normpath(
            posixpath.join("/", folder, rel.attrib["Target"])).lstrip("/")
        for rel in root
        if rel.get("TargetMode") != "External" and rel.get("Id") and rel.get("Target")
        and (not office_only or rel.get("Type", "").endswith("/officeDocument"))
    }


def _owners(archive: ZipFile, book: str) -> dict[str, list[str]]:
    """Follow internal dependencies, including media shared between sheets."""
    workbook = _xml(archive, book)
    if workbook is None:
        return {}
    targets = _targets(archive, book)
    sheets = {}
    for node in workbook.findall("{*}sheets/{*}sheet"):
        rid = next((v for k, v in node.attrib.items() if k.endswith("}id")), None)
        if rid in targets and node.get("name"):
            sheets[targets[rid]] = node.attrib["name"]

    owners = defaultdict(list)
    for root, title in sheets.items():
        seen = {book}
        pending = [root]
        while pending:
            part = pending.pop()
            if part in seen or (part in sheets and part != root):
                continue
            seen.add(part)
            owners[part].append(title)
            pending.extend(_targets(archive, part).values())
    return owners


# Cell storage, formatting and notes are rewritten by design. A shared
# string table, for instance, disappears when strings are written inline.
_CORE = {"[Content_Types].xml", "xl/workbook.xml", "xl/styles.xml",
         "xl/sharedStrings.xml", "xl/calcChain.xml", "docProps/core.xml",
         "docProps/app.xml", "docProps/custom.xml"}
_FAMILIES = {
    "xl/chartsheets": "chartsheet", "xl/drawings": "drawing",
    "xl/media": "image", "xl/embeddings": "embedding",
    "xl/slicers": "slicer", "xl/slicerCaches": "slicerCache",
    "xl/pivotCache": "pivotCache", "xl/pivotTables": "pivotTable",
    "xl/ctrlProps": "control", "xl/activeX": "control",
    "xl/diagrams": "diagram", "xl/tables": "table", "customXml": "customXml",
}
_OBJECTS = {"pic": "picture", "graphicFrame": "frame", "sp": "shape",
            "cxnSp": "connector", "grpSp": "group"}


def _classify(archive: ZipFile, name: str) -> tuple[str | None, tuple[str, ...]]:
    folder, base = posixpath.split(name)
    if (not base or name in _CORE or name.endswith(".rels")
            or name.startswith(("xl/printerSettings/", "docProps/thumbnail."))
            or folder in {"xl/worksheets", "xl/theme", "xl/comments"}
            or (folder == "xl" and base.startswith("comments"))):
        return None, ()
    if name.endswith(".vml"):
        root = _xml(archive, name)
        if root is None:
            return "vml", ()
        for shape in root:
            if shape.tag.endswith("}shapetype"):
                continue
            if shape.tag.endswith("}shape"):
                client = shape.find("{*}ClientData")
                if client is not None and client.get("ObjectType") == "Note":
                    continue
            if shape.tag.rsplit("}", 1)[-1] in {
                "shape", "rect", "roundrect", "oval", "line", "group", "polyline", "arc", "curve"
            }:
                return "vml", ()
        return None, ()
    if folder == "xl/charts" and base.startswith("chart"):
        return "chart", ()
    kind = _FAMILIES.get(folder, "other")
    if kind == "drawing" and name.endswith(".xml"):
        root = _xml(archive, name)
        if root is None:
            return "drawing", ()
        objects = []
        for child in root.iter():
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "graphicFrame" and child.find(".//{*}chart") is not None:
                objects.append("chartFrame")
            elif tag in _OBJECTS:
                objects.append(_OBJECTS[tag])
        return kind, tuple(objects)
    return kind, ()


def inventory(path: Path) -> list[Part]:
    with ZipFile(path) as archive:
        documents = _targets(archive, "", office_only=True)
        book = next(iter(documents.values()), "xl/workbook.xml")
        owners = _owners(archive, book)
        parts = []
        for name in archive.namelist():
            if name == book:
                continue
            kind, objects = _classify(archive, name)
            if kind:
                for title in owners.get(name, [None]):
                    parts.append(Part(kind, name, title, objects))
        return parts


def _counts(path: Path) -> Counter:
    return Counter((kind, part.sheet) for part in inventory(path)
                   for kind in (part.kind, *part.objects))


def compare(candidate_path: Path, saved_path: Path) -> FidelityReport:
    """Count by sheet and type. Names, image encodings and IDs can change."""
    missing = _counts(candidate_path) - _counts(saved_path)
    return FidelityReport([Loss(kind, sheet, n) for (kind, sheet), n in missing.items()])
