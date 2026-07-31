#!/usr/bin/env python3
"""Parse Word, Zotero, EndNote, and CSL citation fields without modifying DOCX."""

from __future__ import annotations

import html
import json
import re
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from lxml import etree


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


@dataclass
class ParsedField:
    part: str
    field_index: int
    field_type: str
    manager: str
    instruction: str
    result_text: str
    item_ids: list[str]
    citation_keys: list[str]
    titles: list[str]
    authors: list[str]
    years: list[str]
    parse_status: str


def _text(node: etree._Element) -> str:
    return "".join(node.xpath(".//w:t/text()", namespaces=NS))


def _clean(value: str) -> str:
    return html.unescape(re.sub(r"\s+", " ", value or "")).strip()


def _balanced_json(value: str) -> dict[str, Any] | list[Any] | None:
    start = min((i for i in (value.find("{"), value.find("[")) if i >= 0), default=-1)
    if start < 0:
        return None
    opener, closer = value[start], "}" if value[start] == "{" else "]"
    depth = 0
    quoted = False
    escaped = False
    for index in range(start, len(value)):
        char = value[index]
        if quoted:
            if escaped:
                escaped = False
            elif char == "\\":
                escaped = True
            elif char == '"':
                quoted = False
            continue
        if char == '"':
            quoted = True
        elif char == opener:
            depth += 1
        elif char == closer:
            depth -= 1
            if depth == 0:
                try:
                    return json.loads(value[start : index + 1])
                except json.JSONDecodeError:
                    return None
    return None


def _walk_values(value: Any, keys: set[str]) -> list[str]:
    output: list[str] = []
    if isinstance(value, dict):
        for key, item in value.items():
            if key.casefold() in keys and isinstance(item, (str, int)):
                output.append(str(item))
            output.extend(_walk_values(item, keys))
    elif isinstance(value, list):
        for item in value:
            output.extend(_walk_values(item, keys))
    return list(dict.fromkeys(item for item in output if item))


def _field_identity(instruction: str) -> tuple[str, str]:
    upper = instruction.upper()
    if "ZOTERO_ITEM" in upper:
        return "zotero_citation", "zotero"
    if "ZOTERO_BIBL" in upper:
        return "zotero_bibliography", "zotero"
    if "EN.CITE" in upper:
        return "endnote_citation", "endnote"
    if "EN.REFLIST" in upper:
        return "endnote_bibliography", "endnote"
    if "MENDELEY" in upper or "CSL_CITATION" in upper:
        return "csl_citation", "csl"
    if re.search(r"\bCITATION\b", upper):
        return "word_citation", "word"
    if re.search(r"\bBIBLIOGRAPHY\b", upper):
        return "word_bibliography", "word"
    token = (instruction.split() or ["unknown"])[0].casefold()
    return token, "word"


def _metadata(instruction: str, manager: str) -> dict[str, list[str] | str]:
    item_ids: list[str] = []
    keys: list[str] = []
    titles: list[str] = []
    authors: list[str] = []
    years: list[str] = []
    status = "not_applicable"

    payload = _balanced_json(instruction)
    if payload is not None:
        status = "parsed"
        item_ids = _walk_values(payload, {"id", "itemid", "item-id", "uri"})
        keys = _walk_values(payload, {"citationkey", "citation-key", "key"})
        titles = _walk_values(payload, {"title"})
        authors = _walk_values(payload, {"author", "family", "literal"})
        years = _walk_values(payload, {"year"})
    elif manager == "endnote":
        status = "parsed"
        for tag, destination in (
            ("rec-number", item_ids),
            ("record-number", item_ids),
            ("title", titles),
            ("year", years),
            ("author", authors),
        ):
            destination.extend(
                html.unescape(value).strip()
                for value in re.findall(
                    rf"<{re.escape(tag)}(?:\s[^>]*)?>(.*?)</{re.escape(tag)}>",
                    instruction,
                    flags=re.I | re.S,
                )
                if html.unescape(value).strip()
            )
        if not any((item_ids, titles, years, authors)):
            status = "unparsed"
    elif manager in {"zotero", "csl"}:
        status = "unparsed"
    elif manager == "word":
        match = re.search(r"\bCITATION\s+([^\s\\]+)", instruction, re.I)
        if match:
            keys = [match.group(1)]
            status = "parsed"

    return {
        "item_ids": list(dict.fromkeys(item_ids)),
        "citation_keys": list(dict.fromkeys(keys)),
        "titles": list(dict.fromkeys(titles)),
        "authors": list(dict.fromkeys(authors)),
        "years": list(dict.fromkeys(years)),
        "parse_status": status,
    }


def _complex_fields(root: etree._Element) -> list[tuple[str, str]]:
    output: list[tuple[str, str]] = []
    for paragraph in root.xpath(".//w:p", namespaces=NS):
        active: dict[str, Any] | None = None
        for child in paragraph.iter():
            if child.tag == f"{{{W}}}fldChar":
                kind = child.get(f"{{{W}}}fldCharType")
                if kind == "begin" and active is None:
                    active = {"instruction": [], "result": [], "separated": False}
                elif kind == "separate" and active is not None:
                    active["separated"] = True
                elif kind == "end" and active is not None:
                    output.append(
                        (
                            _clean("".join(active["instruction"])),
                            _clean("".join(active["result"])),
                        )
                    )
                    active = None
            elif active is not None and child.tag == f"{{{W}}}instrText":
                active["instruction"].append(child.text or "")
            elif (
                active is not None
                and active["separated"]
                and child.tag == f"{{{W}}}t"
            ):
                active["result"].append(child.text or "")
    return output


def parse_fields(source: Path) -> dict[str, Any]:
    fields: list[ParsedField] = []
    with zipfile.ZipFile(source) as archive:
        parts = [
            name
            for name in archive.namelist()
            if name.startswith("word/") and name.endswith(".xml")
        ]
        for part in parts:
            root = etree.fromstring(archive.read(part))
            raw_fields = _complex_fields(root)
            for simple in root.xpath(".//w:fldSimple", namespaces=NS):
                raw_fields.append(
                    (
                        _clean(simple.get(f"{{{W}}}instr") or ""),
                        _clean(_text(simple)),
                    )
                )
            for index, (instruction, result) in enumerate(raw_fields, start=1):
                field_type, manager = _field_identity(instruction)
                meta = _metadata(instruction, manager)
                fields.append(
                    ParsedField(
                        part=part,
                        field_index=index,
                        field_type=field_type,
                        manager=manager,
                        instruction=instruction,
                        result_text=result,
                        **meta,
                    )
                )

    counts = Counter(item.field_type for item in fields)
    managers = Counter(item.manager for item in fields if "citation" in item.field_type)
    unparsed = [
        asdict(item)
        for item in fields
        if item.parse_status == "unparsed" and item.manager in {"zotero", "endnote", "csl"}
    ]
    return {
        "field_counts": dict(counts),
        "citation_manager_counts": dict(managers),
        "fields": [asdict(item) for item in fields],
        "unparsed_citation_fields": unparsed,
    }
