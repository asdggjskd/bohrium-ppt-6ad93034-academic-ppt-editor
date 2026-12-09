"""Evidence verification, localized edit operations, and page diffs."""
from __future__ import annotations

import copy
from pathlib import Path
import re
import unicodedata

from .caseio import write_json


def normalized(text: str) -> str:
    text = unicodedata.normalize("NFKC", str(text or ""))
    text = text.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    return re.sub(r"\s+", " ", text).strip()


def _source_for(evidence: dict, sources: list[dict]) -> list[dict]:
    name = evidence.get("file") or evidence.get("source_file")
    if not name:
        return sources
    wanted = Path(str(name)).name.lower()
    return [source for source in sources if Path(source.get("file", "")).name.lower() == wanted]


def quote_check(evidence: dict, sources: list[dict]) -> dict:
    quote = str(evidence.get("quote", ""))
    if not quote.strip():
        return {"result": "fail", "detail": "Evidence quote is empty."}
    candidates = _source_for(evidence, sources)
    if not candidates:
        return {"result": "fail", "detail": "Declared evidence file is not an input source."}
    needle = normalized(quote)
    for source in candidates:
        if evidence.get("row") is not None and source.get("kind") == "csv":
            row_number = int(evidence["row"])
            rows = source.get("rows", [])
            if not 1 <= row_number <= len(rows):
                continue
            row = rows[row_number - 1]
            field = evidence.get("field")
            haystack = str(row.get(field, "")) if field else ", ".join(str(value) for value in row.values())
        elif evidence.get("page") is not None and source.get("pages"):
            page_number = int(evidence["page"])
            pages = [page for page in source["pages"] if int(page["page"]) == page_number]
            haystack = "\n".join(page["text"] for page in pages)
        elif evidence.get("slide") is not None and source.get("slides"):
            number = int(evidence["slide"])
            slides = [slide for slide in source["slides"] if int(slide["slide"]) == number]
            haystack = "\n".join(slide["text"] + "\n" + slide.get("notes", "") for slide in slides)
        elif evidence.get("line") is not None and source.get("lines"):
            number = int(evidence["line"])
            lines = [line for line in source["lines"] if int(line["line"]) == number]
            haystack = "\n".join(line["text"] for line in lines)
        else:
            haystack = source.get("text", "")
        if needle and needle in normalized(haystack):
            return {"result": "pass", "detail": "Quote matched the declared source locator after whitespace normalization."}
    return {"result": "fail", "detail": "Quote did not occur at the declared source locator."}


# A trailing unit may be glued to the digits ("412.5MPa", "300C"); those numbers are still
# claims and must be verified. The left boundary still prevents splitting identifiers such as "p03".
NUMBER_RE = re.compile(r"(?<![\w.])[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][-+]?\d+)?\s*%?(?![\d.])")


def numeric_tokens(text: str) -> list[str]:
    normalized_text = normalized(text).replace("−", "-")
    return [re.sub(r"\s+", "", token) for token in NUMBER_RE.findall(normalized_text)]


def _page_text(page: dict) -> str:
    """Slide-displayed text only; presenter notes are narration, not displayed claims."""
    slots = page.get("slots", {})
    chunks = [str(slots.get("title", "")), str(page.get("claim", ""))]
    for key in ("subtitle", "caption", "footer"):
        chunks.append(str(slots.get(key, "")))
    body = slots.get("body", [])
    chunks.extend(str(item) for item in (body if isinstance(body, list) else [body]))
    for visual in page.get("visuals", []):
        chunks.append(str(visual.get("caption", "")))
        chunks.extend(str(item) for item in visual.get("categories", []))
        for series in visual.get("series", []):
            chunks.append(str(series.get("name", "")))
            # Chart values are claims too: each plotted number must be traceable to a quote.
            chunks.extend(str(value) for value in series.get("values", []))
    return "\n".join(chunks)


LOCATOR_RE = re.compile(
    r"\b(?:figure|fig\.?|table|tab\.?|section|sec\.?|equation|eq\.?|appendix|supplement(?:ary)?|"
    r"page|pages|pp?\.?|slide|chart|panel|row|column)\s*(?:no\.?|number)?\s*[sS]?\d+(?:\.\d+)*",
    re.IGNORECASE)
CJK_LOCATOR_RE = re.compile(r"(?:图|表|第\s*\d+\s*[页章节]|附图|附表)\s*[sS]?\d+(?:\.\d+)*")


def strip_locators(text: str) -> str:
    """Figure/table/page numbers are locators, not measured claims; exclude only those patterns."""
    return CJK_LOCATOR_RE.sub(" ", LOCATOR_RE.sub(" ", str(text)))


def _quote_number_index(quotes: list[str]) -> set[str]:
    """Token-boundary index of numbers that actually occur in the page's evidence quotes."""
    index: set[str] = set()
    for quote in quotes:
        for token in numeric_tokens(quote):
            index.add(token)
            index.add(token.replace(",", ""))
    return index


def verify_pages(pages_doc: dict, sources: list[dict]) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    evidence_rows, checks, missing, data_map = [], [], [], []
    for slide_number, page in enumerate(pages_doc.get("pages", []), 1):
        page_id = page.get("id", f"p{slide_number:02d}")
        page_evidence = page.get("evidence", [])
        for index, evidence in enumerate(page_evidence, 1):
            row = dict(evidence)
            row.update({"slide": slide_number, "page_id": page_id, "evidence_id": evidence.get("id", f"{page_id}-e{index}")})
            result = quote_check(row, sources)
            row["verification"] = result
            evidence_rows.append(row)
            checks.append({"check": f"evidence:{row['evidence_id']}", "result": result["result"], "detail": result["detail"]})
        role = page.get("role", "content")
        if role not in {"title", "section", "closing", "qa", "outline"} and not page_evidence:
            checks.append({"check": f"page_evidence:{page_id}", "result": "fail", "detail": "A content page has no source evidence."})
        else:
            checks.append({"check": f"page_evidence:{page_id}", "result": "pass"})
        quotes = [str(item.get("quote", "")) for item in page_evidence]
        # Token-boundary matching: substring matching would let "1" pass inside "412.5"
        # and let "12.5" pass inside "112.5", silently accepting fabricated values.
        quote_index = _quote_number_index(quotes)
        for token in numeric_tokens(strip_locators(_page_text(page))):
            if token not in quote_index and token.replace(",", "") not in quote_index:
                checks.append({"check": f"number:{page_id}:{token}", "result": "fail",
                               "detail": "Numeric token is absent from this page's verbatim evidence quotes."})
        for visual_index, visual in enumerate(page.get("visuals", []), 1):
            visual_id = visual.get("id", f"{page_id}-v{visual_index}")
            kind = visual.get("type", "image")
            if kind in {"placeholder", "generated", "ai_image"} or re.search(r"placeholder|待定|占位", str(visual.get("caption", "")), re.I):
                missing.append({"field": f"{page_id}.{visual_id}", "reason": "Placeholder or generated scientific imagery is not allowed."})
            if kind == "source_figure":
                if not visual.get("file") or not visual.get("page"):
                    missing.append({"field": f"{page_id}.{visual_id}", "reason": "Source figure requires file and page locators."})
                else:
                    candidates = _source_for(visual, sources)
                    declared = int(visual["page"])
                    available = sorted({int(item["page"]) for source in candidates for item in source.get("pages", [])})
                    if not candidates:
                        checks.append({"check": f"visual:{page_id}:{visual_id}", "result": "fail",
                                       "detail": "Declared figure file is not an input source."})
                    elif available and declared not in available:
                        checks.append({"check": f"visual:{page_id}:{visual_id}", "result": "fail",
                                       "detail": f"Declared figure page {declared} is outside the source page range {available[0]}-{available[-1]}."})
            elif kind == "image":
                raw_path = visual.get("path")
                if not raw_path or not Path(raw_path).is_file():
                    missing.append({"field": f"{page_id}.{visual_id}", "reason": "Declared image file is unavailable."})
            elif kind == "chart":
                categories = visual.get("categories", [])
                source = visual.get("source", {})
                for series_index, series in enumerate(visual.get("series", []), 1):
                    mapping = series.get("source", source)
                    if not mapping:
                        checks.append({"check": f"chart:{visual_id}:{series_index}", "result": "fail",
                                       "detail": "Every chart series must declare its source locator in data_map."})
                    values = series.get("values", [])
                    if len(values) != len(categories) or not values:
                        checks.append({"check": f"chart:{visual_id}:{series_index}", "result": "fail",
                                       "detail": "Chart categories and values must be non-empty and equal in length."})
                    for value_index, value in enumerate(values, 1):
                        data_map.append({"mark": f"{visual_id}.series[{series_index}].value[{value_index}]",
                                         "category": categories[value_index - 1] if value_index <= len(categories) else None,
                                         "series": series.get("name"), "value": value, "source": series.get("source", source)})
        notes = str(page.get("notes", "")).strip()
        checks.append({"check": f"speaker_notes:{page_id}", "result": "pass" if notes else "fail",
                       "detail": "Speaker notes present." if notes else "Speaker notes are required on every page."})
    if len(evidence_rows) < 5:
        checks.append({"check": "evidence_coverage", "result": "fail", "detail": "Fewer than five page-level evidence items."})
    else:
        checks.append({"check": "evidence_coverage", "result": "pass", "detail": f"{len(evidence_rows)} evidence items."})
    return evidence_rows, checks, missing, data_map


def apply_operations(pages_doc: dict, operations_doc: dict | list) -> tuple[dict, list[dict]]:
    result = copy.deepcopy(pages_doc)
    operations = operations_doc.get("operations", []) if isinstance(operations_doc, dict) else operations_doc
    applied = []
    pages = result.setdefault("pages", [])
    for operation in operations:
        action = operation.get("op")
        page_id = operation.get("page_id")
        index = next((i for i, page in enumerate(pages) if page.get("id") == page_id), None) if page_id else None
        if action in {"update_page", "delete_page", "move_page"} and index is None:
            raise ValueError(f"Unknown page_id in operation: {page_id}")
        if action == "update_page":
            page = pages[index]
            for key in ("claim", "notes", "role", "layout", "evidence", "visuals"):
                if key in operation:
                    page[key] = copy.deepcopy(operation[key])
            if "slots" in operation:
                page.setdefault("slots", {}).update(copy.deepcopy(operation["slots"]))
        elif action == "delete_page":
            del pages[index]
        elif action == "move_page":
            page = pages.pop(index)
            target = max(0, min(len(pages), int(operation["to_index"]) - 1))
            pages.insert(target, page)
        elif action == "insert_page":
            target = max(0, min(len(pages), int(operation["index"]) - 1))
            pages.insert(target, copy.deepcopy(operation["page"]))
        elif action == "replace_pages":
            result["pages"] = copy.deepcopy(operation["pages"])
            pages = result["pages"]
        elif action == "set_meta":
            result.setdefault("meta", {}).update(copy.deepcopy(operation.get("values", {})))
        else:
            raise ValueError(f"Unsupported edit operation: {action}")
        applied.append(copy.deepcopy(operation))
    return result, applied


def diff_pages(old_doc: dict | None, new_doc: dict, from_version: int, to_version: int,
               reason: str, operations: list[dict] | None = None) -> dict:
    old_pages = (old_doc or {}).get("pages", [])
    new_pages = new_doc.get("pages", [])
    old_map = {page.get("id"): page for page in old_pages}
    new_map = {page.get("id"): page for page in new_pages}
    changes = []
    for page_id in list(dict.fromkeys(list(old_map) + list(new_map))):
        before, after = old_map.get(page_id), new_map.get(page_id)
        if before == after:
            continue
        fields = sorted(set(before or {}) | set(after or {}))
        changed_fields = [field for field in fields if (before or {}).get(field) != (after or {}).get(field)]
        changes.append({"page_id": page_id, "change": "added" if before is None else "removed" if after is None else "modified",
                        "fields": changed_fields,
                        "before": {"claim": (before or {}).get("claim"), "slots": (before or {}).get("slots")},
                        "after": {"claim": (after or {}).get("claim"), "slots": (after or {}).get("slots")}})
    old_order = [page.get("id") for page in old_pages]
    new_order = [page.get("id") for page in new_pages]
    if old_order != new_order:
        changes.append({"page_id": "deck", "change": "reordered", "before": old_order, "after": new_order})
    return {"from_version": from_version, "to_version": to_version, "reason": reason or "Page-source revision",
            "operations": operations or [], "changed_pages": changes,
            "rollback": f"python3 run.py --case <case.json> --out <output> --work <work> --stage rollback --version {from_version}" if from_version else None}


def outline_from_pages(pages_doc: dict) -> list[dict]:
    return [{"page": index, "id": page.get("id"), "role": page.get("role"), "claim": page.get("claim"),
             "evidence": page.get("evidence", []), "notes": page.get("notes", "")}
            for index, page in enumerate(pages_doc.get("pages", []), 1)]
