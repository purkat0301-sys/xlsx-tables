"""List Excel tables (ListObjects) in an xlsx."""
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
    name: str
    display_name: str
    ref: str
    header_rows: int
    totals_rows: int
    columns: tuple[str, ...]

    def line(self) -> str:
        cols = ", ".join(self.columns) if self.columns else "(no columns)"
        extra = []
        if self.display_name and self.display_name != self.name:
            extra.append(f"display={self.display_name}")
        if self.header_rows != 1:
            extra.append(f"header={self.header_rows}")
        if self.totals_rows:
            extra.append(f"totals={self.totals_rows}")
        suffix = f" ({'; '.join(extra)})" if extra else ""
        return f"{self.sheet} {self.name} {self.ref}: {len(self.columns)} column(s): {cols}{suffix}"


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


def _table_paths(zf: zipfile.ZipFile, sheet_path: str) -> list[str]:
    rels_path = str(Path(sheet_path).parent / "_rels" / (Path(sheet_path).name + ".rels"))
    rels = _rels(zf, rels_path, str(Path(sheet_path).parent))
    out: list[str] = []
    for path, typ in rels.values():
        if typ.endswith("/table") or "/tables/table" in path.replace("\\", "/"):
            out.append(path)
    return out


def _int_attr(el: ET.Element, name: str, default: int) -> int:
    raw = el.attrib.get(name)
    if raw is None or raw == "":
        return default
    try:
        return int(raw)
    except ValueError:
        return default


def _parse_table(data: bytes) -> tuple[str, str, str, int, int, tuple[str, ...]]:
    root = ET.fromstring(data)
    name = root.attrib.get("name") or ""
    display = root.attrib.get("displayName") or name
    ref = root.attrib.get("ref") or ""
    header = _int_attr(root, "headerRowCount", 1)
    totals = _int_attr(root, "totalsRowCount", 0)
    cols: list[str] = []
    for el in root.iter():
        if _local(el.tag) == "tableColumn":
            cols.append(el.attrib.get("name") or "")
    return name, display, ref, header, totals, tuple(cols)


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
            if not target:
                continue
            for table_path in _table_paths(zf, target):
                if table_path not in names:
                    continue
                name, display, ref, header, totals, cols = _parse_table(zf.read(table_path))
                findings.append(Finding(sheet, name, display, ref, header, totals, cols))
        return findings
