"""List classic conditional formatting rules in an xlsx."""
from __future__ import annotations

import os
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass(frozen=True)
class Finding:
    sheet: str
    ref: str
    type: str
    operator: str
    formula: str
    priority: str

    def line(self) -> str:
        bits = [self.type]
        if self.operator:
            bits.append(self.operator)
        if self.formula:
            bits.append(self.formula)
        if self.priority != "":
            bits.append(f"priority={self.priority}")
        return f"{self.sheet} {self.ref}: {': '.join(bits)}"


def _text(el: ET.Element | None) -> str:
    if el is None:
        return ""
    parts: list[str] = []
    if el.text:
        parts.append(el.text)
    for c in el:
        parts.append(_text(c))
        if c.tail:
            parts.append(c.tail)
    return " ".join("".join(parts).split())


def _rels(zf: zipfile.ZipFile, rels_path: str, base: str) -> dict[str, tuple[str, str]]:
    try:
        data = zf.read(rels_path)
    except KeyError:
        return {}
    out: dict[str, tuple[str, str]] = {}
    root = ET.fromstring(data)
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id") or rel.attrib.get("id") or ""
        target = rel.attrib.get("Target") or ""
        typ = rel.attrib.get("Type") or ""
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = os.path.normpath(str(Path(base) / target))
        out[rid] = (path, typ)
    return out


def _sheet_targets(zf: zipfile.ZipFile) -> dict[str, str]:
    rels = _rels(zf, "xl/_rels/workbook.xml.rels", "xl")
    out: dict[str, str] = {}
    for rid, (path, typ) in rels.items():
        if "worksheet" in typ or path.startswith("xl/worksheets/"):
            out[rid] = path
    return out


def _formulas(rule: ET.Element) -> str:
    parts: list[str] = []
    for child in rule:
        if _local(child.tag) == "formula":
            parts.append(_text(child))
    return " ".join(p for p in parts if p)


def scan(path: Path) -> list[Finding]:
    path = Path(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"{path}: not a zip/xlsx file")
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "EncryptedPackage" in names:
            raise ValueError(f"{path}: encrypted workbooks are refused")
        if "xl/workbook.xml" not in names:
            raise ValueError(f"{path}: no xl/workbook.xml")
        rels = _sheet_targets(zf)
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: list[tuple[str, str]] = []
        for el in wb.iter():
            if _local(el.tag) == "sheet":
                name = el.attrib.get("name") or ""
                rid = (
                    el.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    or el.attrib.get("id")
                    or ""
                )
                sheets.append((name, rels.get(rid, "")))
        findings: list[Finding] = []
        for sheet, target in sheets:
            if not target or target not in names:
                continue
            root = ET.fromstring(zf.read(target))
            for el in root.iter():
                if _local(el.tag) != "conditionalFormatting":
                    continue
                # Skip the x14 extension wrapper when it uses the same local name
                # under a different namespace; 0.1.0 only reads the classic element.
                ns = el.tag.split("}")[0].lstrip("{") if "}" in el.tag else ""
                if "x14" in ns:
                    continue
                ref = el.attrib.get("sqref") or ""
                for child in el:
                    if _local(child.tag) != "cfRule":
                        continue
                    findings.append(
                        Finding(
                            sheet,
                            ref,
                            child.attrib.get("type") or "other",
                            child.attrib.get("operator") or "",
                            _formulas(child),
                            child.attrib.get("priority") or "",
                        )
                    )
        return findings
