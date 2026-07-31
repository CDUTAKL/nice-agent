#!/usr/bin/env python3
"""Verify reference metadata against Crossref without changing the thesis."""

from __future__ import annotations

import argparse
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any


def normalize(value: str | None) -> str:
    return re.sub(r"[^0-9a-z\u3400-\u9fff]", "", (value or "").casefold())


def similarity(left: str | None, right: str | None) -> float:
    return round(SequenceMatcher(None, normalize(left), normalize(right)).ratio(), 4)


def first(value: Any) -> str | None:
    if isinstance(value, list) and value:
        return str(value[0])
    return str(value) if value else None


def crossref_message(
    reference: dict[str, Any],
    *,
    mailto: str | None,
    timeout: float,
) -> tuple[dict[str, Any] | None, str | None]:
    doi = reference.get("doi")
    if doi:
        url = "https://api.crossref.org/works/" + urllib.parse.quote(doi, safe="")
    else:
        query = " ".join(
            value
            for value in (
                reference.get("title"),
                reference.get("authors"),
                reference.get("year"),
            )
            if value
        )
        url = (
            "https://api.crossref.org/works?rows=1&query.bibliographic="
            + urllib.parse.quote(query)
        )
    agent = "cdut-thesis-auditor/0.4"
    if mailto:
        agent += f" (mailto:{mailto})"
        url += ("&" if "?" in url else "?") + "mailto=" + urllib.parse.quote(mailto)
    request = urllib.request.Request(url, headers={"User-Agent": agent})
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            payload = json.load(response)
        message = payload.get("message")
        if isinstance(message, dict) and isinstance(message.get("items"), list):
            message = message["items"][0] if message["items"] else None
        return message if isinstance(message, dict) else None, None
    except urllib.error.HTTPError as exc:
        return None, f"http_{exc.code}"
    except Exception as exc:  # network and malformed-response boundary
        return None, f"{type(exc).__name__}: {exc}"


def remote_authors(message: dict[str, Any]) -> str | None:
    values = []
    for author in message.get("author") or []:
        if not isinstance(author, dict):
            continue
        value = " ".join(
            part for part in (author.get("family"), author.get("given")) if part
        )
        if value:
            values.append(value)
    return ", ".join(values) or None


def remote_year(message: dict[str, Any]) -> str | None:
    for key in ("published-print", "published-online", "issued", "created"):
        parts = (message.get(key) or {}).get("date-parts") or []
        if parts and parts[0]:
            return str(parts[0][0])
    return None


def verify(
    references: list[dict[str, Any]],
    *,
    online: bool,
    mailto: str | None,
    timeout: float,
    delay: float,
) -> dict[str, Any]:
    records: list[dict[str, Any]] = []
    for reference in references:
        base = {
            "location": reference.get("location"),
            "number": reference.get("number"),
            "local": {
                key: reference.get(key)
                for key in ("doi", "title", "authors", "year", "type_marker")
            },
        }
        if not online:
            records.append({**base, "status": "not_checked", "reason": "offline_mode"})
            continue
        message, error = crossref_message(reference, mailto=mailto, timeout=timeout)
        if error or message is None:
            records.append({**base, "status": "not_found_or_error", "reason": error})
            continue
        remote = {
            "doi": message.get("DOI"),
            "title": first(message.get("title")),
            "authors": remote_authors(message),
            "year": remote_year(message),
            "container_title": first(message.get("container-title")),
            "volume": message.get("volume"),
            "issue": message.get("issue"),
            "page_or_article": message.get("page") or message.get("article-number"),
            "url": message.get("URL"),
            "type": message.get("type"),
        }
        title_score = similarity(reference.get("title"), remote["title"])
        author_score = similarity(reference.get("authors"), remote["authors"])
        year_match = not reference.get("year") or reference.get("year") == remote["year"]
        doi_match = (
            not reference.get("doi")
            or normalize(reference.get("doi")) == normalize(remote["doi"])
        )
        status = (
            "verified"
            if title_score >= 0.82 and year_match and doi_match
            else "metadata_mismatch"
        )
        records.append(
            {
                **base,
                "status": status,
                "scores": {
                    "title_similarity": title_score,
                    "author_similarity": author_score,
                    "year_match": year_match,
                    "doi_match": doi_match,
                },
                "remote": remote,
                "source": "Crossref REST API",
            }
        )
        if delay:
            time.sleep(delay)
    summary: dict[str, int] = {}
    for record in records:
        summary[record["status"]] = summary.get(record["status"], 0) + 1
    return {
        "schema_version": "1.0",
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(
            timespec="seconds"
        ),
        "online": online,
        "provider": "Crossref REST API" if online else None,
        "summary": summary,
        "records": records,
        "scope_note": (
            "Metadata matching verifies bibliographic identity only; it does not verify "
            "that a cited source supports the thesis claim."
        ),
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("audit_json", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--online", action="store_true")
    parser.add_argument("--mailto")
    parser.add_argument("--timeout", type=float, default=15)
    parser.add_argument("--delay", type=float, default=0.1)
    args = parser.parse_args()
    audit = json.loads(args.audit_json.read_text(encoding="utf-8"))
    references = audit["stats"]["citation_reference"]["references"]
    report = verify(
        references,
        online=args.online,
        mailto=args.mailto,
        timeout=args.timeout,
        delay=args.delay,
    )
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"Metadata report: {args.output}")
    print(json.dumps(report["summary"], ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
