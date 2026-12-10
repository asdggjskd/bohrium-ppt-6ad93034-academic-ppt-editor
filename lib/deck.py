"""Page-source ingestion and editable PowerPoint rendering."""
from __future__ import annotations

import copy
import hashlib
import itertools
import math
from pathlib import Path
import re
import zipfile
from xml.etree import ElementTree as ET

from .caseio import write_json
from .fonts import FontMetrics, choose_font


def image_size(path: str | Path) -> tuple[int, int]:
    """Read PNG/JPEG/GIF/WebP dimensions without Pillow so image fitting still works in a bare runtime."""
    file = Path(path)
    data = file.read_bytes()
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
    if data[:6] in (b"GIF87a", b"GIF89a") and len(data) >= 10:
        return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP" and len(data) > 30:
        kind = data[12:16]
        if kind == b"VP8X":
            return 1 + int.from_bytes(data[24:27], "little"), 1 + int.from_bytes(data[27:30], "little")
        if kind == b"VP8L":
            packed = int.from_bytes(data[21:25], "little")
            return (packed & 0x3FFF) + 1, ((packed >> 14) & 0x3FFF) + 1
        if kind == b"VP8 ":
            return int.from_bytes(data[26:28], "little") & 0x3FFF, int.from_bytes(data[28:30], "little") & 0x3FFF
    if data[:2] == b"\xff\xd8":
        index = 2
        while index + 9 < len(data):
            if data[index] != 0xFF:
                index += 1
                continue
            marker = data[index + 1]
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                index += 2
                continue
            length = int.from_bytes(data[index + 2:index + 4], "big")
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                return int.from_bytes(data[index + 7:index + 9], "big"), int.from_bytes(data[index + 5:index + 7], "big")
            index += 2 + length
    try:  # Prefer Pillow when the runtime provides it.
        from PIL import Image  # type: ignore
        with Image.open(file) as image:
            return int(image.width), int(image.height)
    except Exception:
        raise ValueError(f"Unsupported or unreadable image header: {file.name}")


def template_inventory(path: str | None) -> dict:
    if not path:
        return {"template": None, "slide_width_inches": 13.333, "slide_height_inches": 7.5, "layouts": [], "theme": {}}
    from pptx import Presentation  # type: ignore
    presentation = Presentation(path)
    layouts = []
    for index, layout in enumerate(presentation.slide_layouts):
        placeholders = []
        for shape in layout.placeholders:
            placeholders.append({"idx": shape.placeholder_format.idx, "name": shape.name,
                                 "type": str(shape.placeholder_format.type),
                                 "left": int(shape.left), "top": int(shape.top),
                                 "width": int(shape.width), "height": int(shape.height)})
        layouts.append({"index": index, "name": layout.name, "placeholders": placeholders})
    theme = {}
    try:
        with zipfile.ZipFile(path) as archive:
            names = [name for name in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", name)]
            if names:
                root = ET.fromstring(archive.read(names[0]))
                ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                major = root.find(".//a:themeElements/a:fontScheme/a:majorFont/a:latin", ns)
                minor = root.find(".//a:themeElements/a:fontScheme/a:minorFont/a:latin", ns)
                theme = {"file": names[0], "major_latin": major.get("typeface") if major is not None else None,
                         "minor_latin": minor.get("typeface") if minor is not None else None}
    except Exception as error:
        theme = {"inspection_error": str(error)}
    return {"template": Path(path).name, "slide_width_inches": presentation.slide_width / 914400,
            "slide_height_inches": presentation.slide_height / 914400,
            "master_count": len(presentation.slide_masters), "layouts": layouts, "theme": theme}


def ingest_starting_deck(path: str | None, work_dir: str | Path) -> dict | None:
    if not path:
        return None
    from pptx import Presentation  # type: ignore
    presentation = Presentation(path)
    work = Path(work_dir)
    assets = work / "assets"
    assets.mkdir(parents=True, exist_ok=True)
    pages = []
    for index, slide in enumerate(presentation.slides, 1):
        title = slide.shapes.title.text.strip() if slide.shapes.title is not None else ""
        body, evidence = [], []
        visuals = []
        for shape_index, shape in enumerate(slide.shapes, 1):
            if hasattr(shape, "text") and shape.text.strip() and shape != slide.shapes.title:
                text = shape.text.strip()
                body.extend([line.strip() for line in text.splitlines() if line.strip()])
                evidence.append({"file": Path(path).name, "slide": index, "quote": text})
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                try:
                    blob = shape.image.blob
                    extension = shape.image.ext or "png"
                    digest = hashlib.sha256(blob).hexdigest()[:12]
                    image_path = assets / f"source-s{index:02d}-{shape_index:02d}-{digest}.{extension}"
                    image_path.write_bytes(blob)
                    visuals.append({"id": f"p{index:02d}-v{len(visuals)+1}", "type": "image", "path": str(image_path),
                                    "left": shape.left / 914400, "top": shape.top / 914400,
                                    "width": shape.width / 914400, "height": shape.height / 914400,
                                    "caption": "Image retained from the supplied starting deck."})
                except Exception:
                    pass
        if title:
            evidence.insert(0, {"file": Path(path).name, "slide": index, "quote": title})
        notes = ""
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        role = "title" if index == 1 else "closing" if index == len(presentation.slides) else "content"
        pages.append({"id": f"p{index:02d}", "role": role, "claim": title or f"Source slide {index}",
                      "layout": slide.slide_layout.name,
                      "slots": {"title": title or f"Source slide {index}", "body": body},
                      "notes": notes or "Explain the source-grounded message and connect it to the next page.",
                      "evidence": evidence, "visuals": visuals, "source_slide": index})
    return {"schema_version": "1", "meta": {"origin": "ingested_starting_deck", "source": Path(path).name},
            "pages": pages}


ROLE_KEYS = (
    ("limitation", ("limitation", "limit", "threat", "caveat", "assumption", "局限", "不足", "假设")),
    ("conclusion", ("conclu", "summary", "takeaway", "implication", "future work", "结论", "总结", "意义")),
    ("result", ("result", "find", "observ", "performance", "outcome", "yield", "achiev", "improv", "compar",
                "significan", "结果", "发现", "性能", "提升")),
    ("problem", ("question", "problem", "hypothes", "objective", "goal", "motivat", "问题", "目标", "背景")),
    ("method", ("method", "approach", "procedure", "setup", "dataset", "protocol", "experiment", "we use",
                "we perform", "we measure", "方法", "材料与方法", "实验设计")),
)
# Narrative order of the deck; the classification priority above is deliberately different
# so that a quantitative findings sentence is not captured by a "method/protocol" keyword.
NARRATIVE_ORDER = ("problem", "method", "result", "limitation", "conclusion", "content")
ROLE_TITLES = {"problem": "Research question", "method": "Method", "result": "Results",
               "limitation": "Limitations", "conclusion": "Conclusions", "content": "Evidence"}
HEADING_RE = re.compile(r"^(#{1,6})\s*(.+?)\s*$")
NUMBER_RE = re.compile(r"(?<![\w.])[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][-+]?\d+)?\s*%?(?![\w.])")


def _keyword_hit(label: str, keywords: tuple[str, ...]) -> bool:
    for keyword in keywords:
        if re.search(r"[\u4e00-\u9fff]", keyword):
            if keyword in label:
                return True
        elif re.search(rf"(?<![a-z]){re.escape(keyword)}", label):
            return True
    return False


def _locator(unit: dict) -> dict:
    return {key: unit[key] for key in ("page", "line") if key in unit}


def _clean(text: str) -> str:
    return re.sub(r"[ \t]+", " ", re.sub(r"[*_`#]", "", text)).strip()


INLINE_HEADING_RE = re.compile(
    r"^\s*(?P<label>abstract|introduction|background|related work|methods?|methodology|materials and methods|"
    r"experimental(?: section| setup| procedure)?|results?(?: and discussion)?|discussion|limitations?|"
    r"conclusions?|summary|outlook|references|bibliography|acknowledg\w*)\s*[.:：]\s*(?P<rest>.*)$",
    re.IGNORECASE)
LABEL_HEADING_RE = re.compile(
    r"^\s*(?:\d+(?:\.\d+)*[.)]?\s+)?(?P<label>abstract|introduction|background|related work|methods?|methodology|"
    r"materials and methods|experimental(?: section| setup| procedure)?|results?(?: and discussion)?|discussion|"
    r"limitations?|conclusions?|summary|outlook|references|bibliography|acknowledg\w*)\s*[.:：]?\s*$",
    re.IGNORECASE)


def _segments(source: dict) -> list[dict]:
    """Split a source into heading-scoped sentence segments with stable locators.

    Handles both Markdown headings and the inline "Results. ..." convention common in PDF text.
    """
    segments = []
    if source.get("pages"):
        units = [{"text": page["text"], "page": page["page"]} for page in source["pages"]]
    elif source.get("lines"):
        units = [{"text": line["text"], "line": line["line"]} for line in source["lines"]]
    else:
        units = [{"text": source.get("text", "")}]
    heading = ""
    document_title = ""
    seen_content = 0
    for unit in units:
        for raw in unit["text"].splitlines():
            if not raw.strip():
                continue
            markdown = HEADING_RE.match(raw)
            inline = INLINE_HEADING_RE.match(raw)
            standalone = LABEL_HEADING_RE.match(raw)
            body = raw
            if markdown:
                heading = _clean(markdown.group(2))
                if not document_title:
                    document_title = heading
                body = ""
            elif standalone:
                heading = standalone.group("label").title()
                body = ""
            elif inline:
                heading = inline.group("label").title()
                body = inline.group("rest")
            elif seen_content < 2 and len(raw.strip()) <= 120 and not re.search(r"[.!?。！？]\s*$", raw.strip()):
                # A short, unpunctuated opening line is the paper title, not an evidence sentence.
                document_title = _clean(raw)
                body = ""
                seen_content += 1
            elif re.match(r"^\s*[-*+]\s+", raw):
                body = re.sub(r"^\s*[-*+]\s+", "", raw)
            seen_content += 1
            if heading.lower().startswith(("reference", "bibliograph", "acknowledg")):
                continue
            for sentence in re.split(r"(?<=[.!?。！？])\s+", _clean(body)):
                sentence = sentence.strip()
                if 30 <= len(sentence) <= 380:
                    segments.append({"text": sentence, "file": source["file"], "heading": heading,
                                     "document_title": document_title, **_locator(unit)})
    return segments


SECTION_ROLE_MAP = (("abstract", "problem"), ("introduction", "problem"), ("background", "problem"),
                    ("related work", "content"), ("method", "method"), ("methodology", "method"),
                    ("materials and methods", "method"), ("experimental", "method"), ("result", "result"),
                    ("discussion", "content"), ("limitation", "limitation"), ("conclusion", "conclusion"),
                    ("summary", "conclusion"), ("outlook", "conclusion"))


def _segment_role(segment: dict) -> str:
    heading = (segment.get("heading", "") or "").lower()
    text = segment["text"].lower()
    for label, role in SECTION_ROLE_MAP:
        if heading.startswith(label):
            return role
    # An explicit section heading wins over a sentence keyword.
    for role, keywords in ROLE_KEYS:
        if _keyword_hit(heading, keywords):
            return role
    keys = dict(ROLE_KEYS)
    # Limitations and conclusions are high-specificity claims and are tested first.
    for role in ("limitation", "conclusion", "problem"):
        if _keyword_hit(text, keys[role]):
            return role
    # A quantitative statement is evidence of a result even when it also names the protocol.
    if NUMBER_RE.search(text) or _keyword_hit(text, keys["result"]):
        return "result"
    if _keyword_hit(text, keys["method"]):
        return "method"
    return "content"


def _atoms(sources: list[dict], context: dict) -> list[dict]:
    """Evidence units drawn only from scientific material, never from the instruction file."""
    from pathlib import Path as _Path
    task_name = _Path(context["task_path"]).name if context.get("task_path") else None
    usable = [source for source in sources if source.get("kind") not in {"pptx", "image", "task"}]
    if task_name:
        usable = [source for source in usable if source.get("file") != task_name]
    atoms = []
    for source in usable:
        for segment in _segments(source):
            atoms.append({"role": _segment_role(segment), **segment})
    return atoms


def _evidence_from(atom: dict) -> dict:
    entry = {"file": atom["file"], "quote": atom["text"]}
    for key in ("page", "line"):
        if key in atom:
            entry[key] = atom[key]
    if "heading" in atom and atom["heading"]:
        entry["section"] = atom["heading"]
    return entry


def _title_from(atoms: list[dict], fallback: str) -> str:
    """Prefer the document title captured during extraction; never a section heading."""
    for atom in atoms:
        candidate = atom.get("document_title") or ""
        if 4 <= len(candidate) <= 90:
            return candidate
    for atom in atoms:
        candidate = atom.get("heading") or ""
        if candidate and not LABEL_HEADING_RE.match(candidate) and 4 <= len(candidate) <= 90:
            return candidate
    return fallback


def _grouped(atoms: list[dict]) -> dict[str, list[dict]]:
    groups: dict[str, list[dict]] = {}
    for atom in atoms:
        groups.setdefault(atom["role"], []).append(atom)
    return groups


def _figure_index(sources: list[dict]) -> dict[str, dict[int, list[dict]]]:
    """Real figure regions per source page, extracted during prepare (never inferred)."""
    index: dict[str, dict[int, list[dict]]] = {}
    for record in sources:
        pages = {}
        for page in record.get("pages", []) or []:
            figures = [figure for figure in page.get("figures", []) or [] if figure.get("rect")]
            if figures:
                pages[int(page["page"])] = figures
        if pages:
            index[record["file"]] = pages
    return index


FIGURE_ROLE_PRIORITY = {"result": 0, "method": 1, "problem": 2, "conclusion": 3, "limitation": 4, "content": 5}


def _assign_source_figures(pages: list[dict], index: dict[str, dict[int, list[dict]]]) -> None:
    """Attach each original figure once, to the strongest page whose evidence shares its source page.

    Reusing one figure on every page would be worse than omitting it, and attaching a figure
    from another page breaks the caption/content match. Figures that no evidence page claims
    stay available to the agent through figure_map.json.
    """
    for page in pages:
        quotes = {}
        for item in page.get("evidence", []):
            if item.get("file") and item.get("page"):
                quotes.setdefault((item["file"], int(item["page"])), item.get("quote", ""))
        page["_figure_evidence"] = quotes
    for file, by_page in index.items():
        for number in sorted(by_page):
            for figure in by_page[number]:
                eligible = [page for page in pages if (file, number) in page["_figure_evidence"]]
                eligible.sort(key=lambda page: (FIGURE_ROLE_PRIORITY.get(page.get("role", "content"), 6),
                                                len(page["visuals"])))
                for page in eligible:
                    capacity = 2 if page.get("role") == "result" else 1
                    if len(page["visuals"]) >= capacity:
                        continue
                    quote = page["_figure_evidence"][(file, number)]
                    caption = figure.get("caption_hint") or f"Original figure region on page {number} of {file}"
                    page["visuals"].append({
                        "id": f"{page['id']}-fig{len(page['visuals']) + 1}", "type": "source_figure",
                        "file": file, "page": number, "rect": figure["rect"], "caption": caption,
                        "source": [{"file": file, "page": number, "quote": figure.get("caption_hint") or quote}]})
                    break
    for page in pages:
        page.pop("_figure_evidence", None)


def condense_bullets(text: str, limit: int = 170, max_bullets: int = 2) -> list[str]:
    """Split a source sentence into readable bullets without touching its measured values.

    Splitting happens only at clause boundaries; a number is never truncated or rewritten,
    so the evidence verifier still finds every displayed value in the original quote.
    """
    text = " ".join(str(text).split())
    if len(text) <= limit:
        return [text]
    clauses = [clause.strip() for clause in re.split(r"(?<=[,;])\s+", text) if clause.strip()]
    bullets, current = [], ""
    for clause in clauses:
        candidate = f"{current} {clause}".strip()
        if current and len(candidate) > limit:
            bullets.append(current)
            current = clause
            if len(bullets) >= max_bullets:
                break
        else:
            current = candidate
    if current and len(bullets) < max_bullets:
        bullets.append(current)
    return bullets or [text]


MEASUREMENT_RE = re.compile(
    r"^(?P<condition>[A-Z][A-Za-z0-9 ;/()\-]{2,70}?)\s+"
    r"(?:gave|yielded|reached|showed|produced|exhibited|displayed|achieved|reported|resulted\s+in)\s+"
    r"(?:a|an|the)?\s*(?:mean|average|maximum|minimum|max|min|peak|median)?\s*"
    r"(?P<metric>[a-z][a-z\- ]{2,40}?)\s+(?:of|to|=|:)\s*"
    r"(?P<value>\d+(?:\.\d+)?)\s*(?P<unit>[A-Za-z%][A-Za-z0-9%/\-]{0,12})\.?$")


def _measurement(atom: dict) -> dict | None:
    """A single literal 'condition ... metric of value unit' statement, if the sentence really is one."""
    main_clause = atom["text"].split(",")[0].strip()
    match = MEASUREMENT_RE.match(main_clause)
    if not match:
        return None
    data = match.groupdict()
    data["value"] = float(data["value"])
    data["metric"] = " ".join(data["metric"].split()).lower()
    data["condition"] = " ".join(data["condition"].split())
    data["atom"] = atom
    return data


def _shared_prefix(labels: list[str]) -> str:
    """Remove only the words every condition shares, keeping the discriminating part as the axis label."""
    if not labels:
        return ""
    prefix = labels[0]
    for label in labels[1:]:
        while prefix and not label.startswith(prefix):
            prefix = prefix[:-1]
    end = prefix.rfind(" ")
    return prefix[:end + 1] if end > 0 else ""


def _derive_chart(batch: list[dict]) -> dict | None:
    """Build an editable chart only when several sentences state the same metric in the same unit.

    Values and categories are copied from those sentences; if the material does not state a
    comparable series, no chart is produced and the original figure remains the only option.
    """
    measurements = [measurement for measurement in (_measurement(atom) for atom in batch) if measurement]
    if len(measurements) < 2:
        return None
    keys = {(item["metric"], item["unit"]) for item in measurements}
    if len(keys) != 1:
        return None
    metric, unit = keys.pop()
    if not 2 <= len(measurements) <= 6:
        return None
    conditions = [item["condition"] for item in measurements]
    if len(set(conditions)) != len(conditions):
        return None
    prefix = _shared_prefix(conditions)
    categories = [condition[len(prefix):].strip() or condition for condition in conditions]
    sources = [_evidence_from(item["atom"]) for item in measurements]
    return {"type": "chart", "chart": "column", "chart_type": "column",
            "title": f"{metric.capitalize()} by condition ({unit})",
            "categories": categories,
            "series": [{"name": f"{metric} ({unit})", "values": [item["value"] for item in measurements],
                        "source": sources}],
            "caption": f"Values copied verbatim from the cited sentences; unit {unit}.",
            "source": sources}


ROLE_NARRATION = {
    "problem": "Frame the gap and the objective before moving to the design.",
    "method": "Explain why this design answers the question and name the controlled conditions.",
    "result": "Read the values with their units and conditions, then state what they do not show.",
    "limitation": "Separate the limits the material reports from what this deck could not verify.",
    "conclusion": "Close at the strength of the reported evidence, not beyond it.",
    "content": "Connect this evidence to the page claim.",
    "title": "State the topic, the source material and the order of the evidence pages.",
}


def _narrate(pages: list[dict]) -> None:
    """Notes are narration for delivery: the claim, how to present it, and the hand-over."""
    for index, page in enumerate(pages):
        claim = str(page.get("claim") or page.get("slots", {}).get("title", "")).strip()
        narration = ROLE_NARRATION.get(page.get("role", "content"), ROLE_NARRATION["content"])
        following = pages[index + 1] if index + 1 < len(pages) else None
        transition = (f" Next: {following['slots'].get('title', following.get('role', 'the next page'))}."
                      if following else " Final page: invite questions and keep the cited figures available.")
        page["notes"] = f"{claim} {narration}{transition}".strip()


def _rebalance_plan(plan: list[tuple[str, list[dict]]], groups: dict[str, list[dict]], body_slots: int) -> list[tuple[str, list[dict]]]:
    """Match an explicit slide budget by changing page granularity, never by inventing content.

    Merging keeps the narrative order; splitting reuses only atoms already selected, and any
    remaining pages are filled from source atoms that the first pass left unused.
    """
    if body_slots <= 0:
        return []
    plan = [(role, list(batch)) for role, batch in plan]
    while len(plan) > body_slots:
        merged = False
        for index in range(len(plan) - 1, 0, -1):
            if plan[index][0] == plan[index - 1][0]:
                plan[index - 1][1].extend(plan[index][1])
                del plan[index]
                merged = True
                break
        if merged:
            continue
        # No same-role neighbours remain: fold the last batch into its predecessor.
        if len(plan) > 1:
            plan[-2][1].extend(plan[-1][1])
            del plan[-1]
        else:
            break
    used = {id(atom) for _role, batch in plan for atom in batch}
    index = len(plan) - 1
    while len(plan) < body_slots and index >= 0:
        role, batch = plan[index]
        if len(batch) > 1:
            plan[index] = (role, batch[:-1])
            plan.insert(index + 1, (role, batch[-1:]))
            index = len(plan) - 1
        else:
            index -= 1
    if len(plan) < body_slots:
        for role in NARRATIVE_ORDER:
            for atom in groups.get(role, []):
                if len(plan) >= body_slots:
                    break
                if id(atom) not in used:
                    plan.append((role, [atom]))
                    used.add(id(atom))
    return plan[:body_slots]


def automatic_draft(context: dict, sources: list[dict], starting: dict | None = None) -> dict:
    """Role-aware extractive fallback; the harness Agent should replace this with its synthesis."""
    constraints = context.get("constraints", {})
    if starting and starting.get("pages"):
        result = copy.deepcopy(starting)
        result.setdefault("meta", {})["warning"] = "Ingested starting deck; Agent review is required before delivery."
        return result
    atoms = _atoms(sources, context)
    groups = _grouped(atoms)
    available = sum(len(group) for group in groups.values())
    exact_count = constraints.get("slide_count")
    target = exact_count or constraints.get("max_slides") or constraints.get("min_slides")
    if not target:
        target = min(8, max(4, math.ceil(available / 2) + 1))
    if constraints.get("min_slides") and not exact_count:
        target = max(int(target), int(constraints["min_slides"]))
    body_slots = max(0, target - 1)
    # Distribute the slide budget across the narrative roles actually present in the material.
    # Batch per role (two evidence units per page), then emit in narrative order.
    # Coverage first: one page per narrative role present in the material, then
    # additional pages for the same role while budget remains. Roles that the
    # source does not discuss are never invented.
    queues = {role: [groups[role][i:i + 2] for i in range(0, len(groups.get(role, [])), 2)]
              for role in NARRATIVE_ORDER if groups.get(role)}
    # A tight budget keeps the full arc: limitations and conclusions share a closing page
    # rather than dropping one of them.
    if len(queues) > body_slots and "limitation" in queues and "conclusion" in queues:
        merged = ([atom for batch in queues["limitation"] for atom in batch]
                  + [atom for batch in queues["conclusion"] for atom in batch])
        queues["conclusion"] = [merged[i:i + 3] for i in range(0, len(merged), 3)]
        del queues["limitation"]
    if len(queues) > body_slots and "content" in queues:
        del queues["content"]
    plan: list[tuple[str, list[dict]]] = []
    round_index = 0
    # The queues are indexed, not consumed: the loop must stop once every batch has been used,
    # otherwise an exact slide budget larger than the batch count would spin forever.
    while len(plan) < body_slots and any(round_index < len(batch) for batch in queues.values()):
        for role in NARRATIVE_ORDER:
            batch = queues.get(role, [])
            if round_index < len(batch) and len(plan) < body_slots:
                plan.append((role, batch[round_index]))
        round_index += 1
    # An exact count is matched in both directions; a maximum only trims, a minimum only pads.
    if (exact_count or (constraints.get("max_slides") and len(plan) > body_slots)
            or (constraints.get("min_slides") and len(plan) < body_slots)):
        plan = _rebalance_plan(plan, groups, body_slots)
    # "Untitled presentation" is python-pptx's default core title and must not win over the material.
    title = str(context.get("title") or "").strip()
    if not title or title.strip().lower() in {"untitled presentation", "untitled", "academic presentation", "presentation"}:
        title = _title_from(atoms, "Source-grounded academic presentation")
    pages = [{"id": "p01", "role": "title", "claim": title, "layout": "title",
              "slots": {"title": title, "subtitle": "Evidence-bound draft generated from the supplied material",
                        "body": []},
              "notes": "State the topic and the source material, then outline the order of the evidence pages that follow.",
              "evidence": [], "visuals": []}]
    figure_index = _figure_index(sources)
    batches: dict[str, list[dict]] = {}
    for index, (role, batch) in enumerate(plan, 2):
        body = []
        for atom in batch:
            body.extend(condense_bullets(atom["text"]))
        body = body[:5]
        claim = body[0] if body else ROLE_TITLES.get(role, "Evidence")
        # A page title should name the section the evidence came from. When the material has
        # only the document-level heading, the narrative role is the informative label.
        headings = [atom.get("heading") for atom in batch if atom.get("heading")]
        heading = next((value for value in headings if value.strip().lower() != title.strip().lower()),
                       None) or ROLE_TITLES.get(role, "Evidence")
        if any(atom.get("role") == "limitation" for atom in batch) and role == "conclusion":
            heading = "Limitations and conclusions" if not headings else heading
        page = {"id": f"p{index:02d}", "role": role, "claim": claim, "layout": "title_and_content",
                "slots": {"title": heading, "body": body},
                "notes": f"Explain the {role} evidence quoted on this page and state what it does not show, "
                         "then hand over to the next page.",
                "evidence": [_evidence_from(atom) for atom in batch], "visuals": []}
        # Figure binding happens once per deck so a figure cannot be duplicated across pages.
        pages.append(page)
        batches[page["id"]] = batch
    _assign_source_figures(pages, figure_index)
    for page in pages:
        if page.get("role") == "result" and len(page["visuals"]) < 2:
            chart = _derive_chart(batches.get(page["id"], []))
            if chart:
                chart["id"] = f"{page['id']}-chart1"
                page["visuals"].append(chart)
    _narrate(pages)
    meta = {"origin": "extractive_fallback",
            "warning": "Extractive fallback; Agent synthesis is required for the scientific narrative.",
            "language": constraints.get("language", "en"), "audience": constraints.get("audience"),
            "requested_slides": constraints.get("slide_count"),
            "usable_source_sentences": available,
            "source_figures_attached": sum(1 for page in pages for visual in page["visuals"]
                                           if visual.get("type") == "source_figure"),
            "derived_charts": sum(1 for page in pages for visual in page["visuals"] if visual.get("type") == "chart")}
    if available == 0:
        pages.append({"id": f"p{len(pages) + 1:02d}", "role": "content",
                      "claim": "No extractable scientific prose was found in the supplied material.",
                      "layout": "title_and_content",
                      "slots": {"title": "Source unavailable", "body": []},
                      "notes": "State that the case material could not be parsed and identify which file failed.",
                      "evidence": [], "visuals": []})
        meta["warning"] = "No readable scientific source; the deck records the gap instead of inventing content."
    return {"schema_version": "1", "meta": meta, "pages": pages}


def _layout_for(presentation, page: dict, role: str):
    requested = page.get("layout")
    layouts = list(presentation.slide_layouts)
    if isinstance(requested, int) and 0 <= requested < len(layouts):
        return layouts[requested]
    if requested:
        for layout in layouts:
            if layout.name.lower() == str(requested).lower():
                return layout
        aliases = {"title": ("title slide", "title"), "title_and_content": ("title and content", "content"),
                   "section": ("section header",), "closing": ("title and content", "blank")}
        for layout in layouts:
            if any(alias in layout.name.lower() for alias in aliases.get(str(requested), (str(requested).lower(),))):
                return layout
    desired = 0 if role == "title" else 1
    return layouts[min(desired, len(layouts) - 1)]


def _clear_slides(presentation) -> None:
    slide_ids = list(presentation.slides._sldIdLst)
    for slide_id in slide_ids:
        try:
            presentation.part.drop_rel(slide_id.rId)
        except Exception:
            pass
        presentation.slides._sldIdLst.remove(slide_id)


BODY_TYPES = {2, 7, 21, 22}  # BODY, OBJECT, VERTICAL_TITLE-free body variants
SUBTITLE_TYPE = 4


def _body_placeholder(slide):
    """Prefer a real body/content placeholder; never return footer/date/slide-number boxes."""
    fallback = None
    for shape in slide.placeholders:
        if shape == slide.shapes.title:
            continue
        try:
            if not shape.has_text_frame:
                continue
            kind = int(shape.placeholder_format.type)
            if kind in {13, 14, 15, 16, 17, 18}:
                continue
            if kind in BODY_TYPES:
                return shape
            if kind == SUBTITLE_TYPE:
                fallback = shape
        except Exception:
            continue
    return fallback


def _set_shape_geometry(shape, *, left=None, top=None, width=None, height=None) -> None:
    """Placeholders inherit geometry; writing only one axis drops the others in python-pptx.

    Always reassert the effective rectangle so a width change cannot zero the height.
    """
    from pptx.util import Inches  # type: ignore
    current = (shape.left, shape.top, shape.width, shape.height)
    values = [current[0] if left is None else left, current[1] if top is None else top,
              current[2] if width is None else width, current[3] if height is None else height]
    for axis, value in zip(("left", "top", "width", "height"), values):
        if value is not None:
            setattr(shape, axis, value)


def _tokens_for_wrap(text: str) -> list[str]:
    if re.search(r"[\u3400-\u9fff]", text):
        return list(text)
    return re.findall(r"\S+\s*", text)


def _line_count(text: str, metrics: FontMetrics, max_width_pt: float) -> int:
    if not text:
        return 1
    lines, current = 1, ""
    for token in _tokens_for_wrap(text):
        if metrics.width(current + token) <= max_width_pt or not current:
            current += token
        else:
            lines += 1
            current = token.lstrip()
        while metrics.width(current) > max_width_pt and len(current) > 1:
            # Long unbroken tokens are conservatively wrapped by measured characters.
            lines += 1
            current = current[1:]
    return lines


def _simulate_fit(items: list[str], font_path: str | None, width_in: float, height_in: float,
                  initial: float = 22, maximum_reduction: int = 4) -> dict:
    """Evaluate fit for a hypothetical rectangle before changing any shape geometry."""
    width_pt = max(40, width_in * 72 - 24)
    height_pt = max(20, height_in * 72 - 10)
    detail: dict = {}
    for reduction in range(maximum_reduction + 1):
        chosen = initial - reduction
        metrics = FontMetrics(font_path, chosen)
        line_height = metrics.line_height()
        line_counts = [_line_count(item, metrics, width_pt) for item in items]
        required = sum(lines * line_height + chosen * 0.35 for lines in line_counts)
        detail = {"result": "pass" if required <= height_pt else "fail", "font_size_pt": chosen,
                  "estimated_lines": line_counts, "estimated_height_pt": round(required, 2),
                  "available_height_pt": round(height_pt, 2)}
        if detail["result"] == "pass":
            break
    return detail


def _fit_body(shape, items: list[str], font_path: str | None, initial: float = 22, maximum_reduction: int = 4) -> dict:
    from pptx.util import Pt  # type: ignore
    width_pt = max(40, shape.width / 12700 - 24)
    height_pt = max(20, shape.height / 12700 - 10)
    chosen = initial
    detail: dict = {}
    line_counts, required = [], 0.0
    for reduction in range(maximum_reduction + 1):
        chosen = initial - reduction
        metrics = FontMetrics(font_path, chosen)
        line_height = metrics.line_height()
        line_counts = [_line_count(item, metrics, width_pt) for item in items]
        required = sum(lines * line_height + chosen * 0.35 for lines in line_counts)
        if required <= height_pt:
            detail = {"result": "pass", "font_size_pt": chosen, "estimated_lines": line_counts,
                      "estimated_height_pt": round(required, 2), "available_height_pt": round(height_pt, 2)}
            break
    else:
        detail = {"result": "fail", "font_size_pt": chosen, "estimated_lines": line_counts,
                  "estimated_height_pt": round(required, 2), "available_height_pt": round(height_pt, 2),
                  "detail": "Text still exceeds the placeholder after the maximum 4 pt reduction; split the page "
                            "only if the slide-count constraint permits, otherwise shorten the wording."}
    for paragraph in shape.text_frame.paragraphs:
        paragraph.space_after = Pt(chosen * 0.35)
        for run in paragraph.runs:
            run.font.size = Pt(chosen)
    return detail


def _inherited_font_size(shape) -> float | None:
    """Read the placeholder's own list-style default size instead of overriding template hierarchy."""
    try:
        element = shape.text_frame._txBody
        for path in ("./a:lstStyle/a:lvl1pPr/a:defRPr", "./a:pPr/a:defRPr"):
            nodes = element.xpath(path)
            if nodes and nodes[0].get("sz"):
                return int(nodes[0].get("sz")) / 100.0
        # A layout placeholder carries the default when the slide placeholder is empty.
        if shape.is_placeholder:
            try:
                layout_shape = shape.slide_layout.placeholders[shape.placeholder_format.idx]
            except Exception:
                layout_shape = None
            if layout_shape is not None and layout_shape.has_text_frame:
                return _inherited_font_size(layout_shape)
    except Exception:
        return None
    return None


def _set_body(shape, items: list[str], font_path: str | None, initial_size: float | None = None) -> dict:
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    if not items:
        items = [""]
    for index, item in enumerate(items):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = str(item)
        paragraph.level = 0
    inherited = _inherited_font_size(shape)
    start = initial_size or inherited or 22
    # A large template default is respected but never allowed to force an overflow silently.
    start = float(min(max(start, 12), 32))
    return _fit_body(shape, [str(item) for item in items], font_path, initial=start)


def _add_picture_contain(slide, image_path: str, box: tuple[float, float, float, float]):
    from pptx.util import Inches  # type: ignore
    left, top, width, height = box
    image_width, image_height = image_size(image_path)
    scale = min(width / image_width, height / image_height)
    shown_width, shown_height = image_width * scale, image_height * scale
    return slide.shapes.add_picture(image_path, Inches(left + (width - shown_width) / 2),
                                    Inches(top + (height - shown_height) / 2),
                                    width=Inches(shown_width), height=Inches(shown_height))


def _source_path(visual: dict, context: dict) -> str | None:
    name = Path(str(visual.get("file", ""))).name.lower()
    for item in context.get("files", []):
        if item["name"].lower() == name:
            return item["path"]
    return None


def _materialize_figure(visual: dict, context: dict, work: Path) -> str:
    import fitz  # type: ignore
    source = _source_path(visual, context)
    if not source:
        raise FileNotFoundError(f"Source figure file not found: {visual.get('file')}")
    # The crop is part of the cache key: refining a rectangle must never reuse the previous bitmap.
    signature = repr((visual.get("id"), source, visual.get("page"), visual.get("rect")))
    target = work / "assets" / f"figure-{hashlib.sha256(signature.encode('utf-8')).hexdigest()[:16]}.png"
    target.parent.mkdir(parents=True, exist_ok=True)
    with fitz.open(source) as document:
        number = int(visual["page"])
        if not 1 <= number <= document.page_count:
            raise ValueError(f"Figure page {number} is outside 1-{document.page_count} for {Path(source).name}.")
        page = document[number - 1]
        clip = page.rect
        if visual.get("rect"):
            requested = fitz.Rect([float(value) for value in visual["rect"]])
            clip = requested & page.rect  # intersection only; never draw outside the original page
            if clip.is_empty or clip.width < 2 or clip.height < 2:
                raise ValueError(f"Crop rectangle {visual['rect']} does not intersect page {number} of {Path(source).name}.")
        pixmap = page.get_pixmap(matrix=fitz.Matrix(1.8, 1.8), clip=clip, alpha=False)
        pixmap.save(target)
    return str(target)


CHART_COLORS = ("235789", "C56A1A", "4B7F52", "7A4E86", "8C2F39")


def _add_shape_chart(slide, visual: dict, box: tuple[float, float, float, float]):
    """Editable PowerPoint-shape chart used when the chart part needs an unavailable dependency.

    Bars, markers, and labels are real shapes derived from the same source-bound values, so the
    fallback never fabricates or smooths data and every mark stays editable and auditable.
    """
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    categories = [str(item) for item in visual.get("categories", [])]
    series = visual.get("series", [])
    values = [float(value) for item in series for value in item.get("values", [])]
    if not categories or not values:
        raise ValueError("Chart requires categories and at least one numeric series.")
    left, top, width, height = box
    kind = str(visual.get("chart", "column")).lower()
    plot_left, plot_top = left + 0.35, top + 0.35
    plot_width, plot_height = max(1.0, width - 0.6), max(1.0, height - 0.95)
    maximum = max(max(values), 0.0)
    minimum = min(min(values), 0.0)
    span = (maximum - minimum) or (abs(maximum) or 1.0)

    def text(x, y, w, h, content, size=10, color="26354A"):
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        shape.text_frame.word_wrap = False
        shape.text = content
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(size)
                run.font.color.rgb = RGBColor.from_string(color)
        return shape

    if visual.get("caption"):
        text(left, top, width, 0.3, str(visual["caption"]), size=12, color="17233C")
        plot_top += 0.25
    text(left, plot_top + plot_height + 0.42, width, 0.28,
         " | ".join(f"{item.get('name', 'Series')}" for item in series), size=9, color="5D6B7A")
    if kind == "line":
        for series_index, item in enumerate(series):
            points = []
            for index, value in enumerate(item.get("values", [])):
                x = plot_left + (plot_width * (index + 0.5) / len(categories))
                y = plot_top + plot_height * (1 - (float(value) - minimum) / span)
                points.append((x, y))
                marker = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x - 0.05), Inches(y - 0.05), Inches(0.1), Inches(0.1))
                marker.fill.solid()
                marker.fill.fore_color.rgb = RGBColor.from_string(CHART_COLORS[series_index % len(CHART_COLORS)])
                marker.line.fill.background()
                text(x - 0.45, y - 0.3, 0.9, 0.22, str(value), size=9)
            for (x1, y1), (x2, y2) in zip(points, points[1:]):
                connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
                connector.line.color.rgb = RGBColor.from_string(CHART_COLORS[series_index % len(CHART_COLORS)])
                connector.line.width = Pt(1.5)
    else:
        horizontal = kind == "bar"
        groups = len(categories)
        lanes = max(1, len(series))
        for series_index, item in enumerate(series):
            for index, value in enumerate(item.get("values", [])):
                ratio = (float(value) - minimum) / span
                color = RGBColor.from_string(CHART_COLORS[series_index % len(CHART_COLORS)])
                if horizontal:
                    lane = plot_height / groups
                    bar_length = max(0.02, plot_width * ratio)
                    x, y = plot_left, plot_top + lane * index + lane * series_index / lanes + lane * 0.12
                    w, h = bar_length, lane / lanes * 0.7
                    label_x, label_y = x + w + 0.05, y
                else:
                    lane = plot_width / groups
                    bar_height = max(0.02, plot_height * ratio)
                    x = plot_left + lane * index + lane * series_index / lanes + lane * 0.12
                    y = plot_top + plot_height - bar_height
                    w, h = lane / lanes * 0.7, bar_height
                    label_x, label_y = x - 0.1, y - 0.25
                bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
                bar.fill.solid()
                bar.fill.fore_color.rgb = color
                bar.line.fill.background()
                text(label_x, label_y, max(0.6, w + 0.2), 0.22, str(value), size=9)
    for index, category in enumerate(categories):
        if kind == "bar":
            text(left - 0.05, plot_top + plot_height * index / len(categories), 0.4, 0.3, category, size=9)
        else:
            text(plot_left + plot_width * index / len(categories), plot_top + plot_height + 0.06,
                 plot_width / len(categories), 0.3, category, size=9)
    return {"renderer": "editable-shapes", "marks": len(values)}


def _add_chart(slide, visual: dict, box: tuple[float, float, float, float]) -> dict:
    try:
        from pptx.chart.data import CategoryChartData  # type: ignore
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION  # type: ignore
        from pptx.util import Inches  # type: ignore
        data = CategoryChartData()
        data.categories = [str(item) for item in visual.get("categories", [])]
        for series in visual.get("series", []):
            data.add_series(str(series.get("name", "Series")), series.get("values", []))
        kind = str(visual.get("chart", "column")).lower()
        chart_type = {"line": XL_CHART_TYPE.LINE_MARKERS, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                      "column": XL_CHART_TYPE.COLUMN_CLUSTERED}.get(kind, XL_CHART_TYPE.COLUMN_CLUSTERED)
        left, top, width, height = box
        chart = slide.shapes.add_chart(chart_type, Inches(left), Inches(top), Inches(width), Inches(height), data).chart
        chart.has_legend = len(data.series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        if visual.get("caption"):
            chart.has_title = True
            chart.chart_title.text_frame.text = str(visual["caption"])
        return {"renderer": "native-chart-part"}
    except Exception as error:
        result = _add_shape_chart(slide, visual, box)
        result["native_chart_unavailable"] = str(error)
        return result


def _add_table(slide, visual: dict, box: tuple[float, float, float, float]):
    from pptx.util import Inches, Pt  # type: ignore
    rows = visual.get("rows", [])
    if not rows:
        raise ValueError("A table visual requires source-derived rows.")
    columns = visual.get("columns") or list(rows[0].keys())
    left, top, width, height = box
    table = slide.shapes.add_table(len(rows) + 1, len(columns), Inches(left), Inches(top), Inches(width), Inches(height)).table
    for column_index, column in enumerate(columns):
        table.cell(0, column_index).text = str(column)
    for row_index, row in enumerate(rows, 1):
        for column_index, column in enumerate(columns):
            value = row.get(column, "") if isinstance(row, dict) else row[column_index]
            table.cell(row_index, column_index).text = str(value)
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(12)
    return table


def _effective_geometry(shape):
    try:
        values = (shape.left, shape.top, shape.width, shape.height)
        if all(value is not None for value in values):
            return values
    except Exception:
        pass
    try:
        layout_shape = shape.slide_layout.placeholders[shape.placeholder_format.idx]
        return (layout_shape.left, layout_shape.top, layout_shape.width, layout_shape.height)
    except Exception:
        return None


def _rescale_slide_placeholders(slide, scale_x: float, scale_y: float) -> None:
    for shape in slide.shapes:
        if not shape.is_placeholder:
            continue
        geometry = _effective_geometry(shape)
        if not geometry:
            continue
        left, top, width, height = geometry
        _set_shape_geometry(shape, left=int(left * scale_x), top=int(top * scale_y),
                            width=int(width * scale_x), height=int(height * scale_y))


def _rects_overlap(a, b, tolerance: float = 0.02) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return not (ax + aw <= bx + tolerance or bx + bw <= ax + tolerance
                or ay + ah <= by + tolerance or by + bh <= ay + tolerance)


def _reflow_visuals(entries: list[tuple[tuple[float, float, float, float], float]],
                    body: tuple[float, float, float, float], canvas_width: float, canvas_height: float,
                    obstacles: list[tuple[float, float, float, float]] = (),
                    gap: float = 0.2) -> list[tuple[float, float, float, float]] | None:
    """Pack visuals into the bands the body leaves free, treating other shapes as obstacles.

    Each entry is a (requested box, reserved caption height) pair. A visual is scaled down, never
    cropped, and the arrangement is rejected when even one visual cannot be placed legibly.
    """
    bands = []
    right = canvas_width - 0.2 - (body[0] + body[2] + gap)
    if right >= 2.0:
        bands.append({"x": body[0] + body[2] + gap, "top": body[1], "y": body[1], "w": right,
                      "bottom": min(body[1] + body[3], canvas_height - 0.3)})
    under = body[1] + body[3] + gap * 0.6
    if canvas_height - 0.3 - under >= 0.9:
        bands.append({"x": max(0.2, body[0]), "top": under, "y": under,
                      "w": min(body[2], canvas_width - 0.4 - max(0.2, body[0])), "bottom": canvas_height - 0.3})
    if not bands:
        return None
    occupied = list(obstacles)
    result = []
    for (x, y, w, h), reserve in entries:
        placed = False
        for band in bands:
            for _attempt in range(8):
                free = band["bottom"] - band["y"] - reserve
                if free < 0.7:
                    break
                scale = min(band["w"] / max(w, 0.01), free / max(h, 0.01), 1.0)
                if w * scale < 1.4 or h * scale < 0.7:
                    break
                rect = (band["x"], band["y"], w * scale, h * scale)
                blocking = [other for other in occupied if _rects_overlap(rect, other)]
                if blocking:
                    band["y"] = max(band["y"], max(other[1] + other[3] for other in blocking) + 0.15)
                    continue
                occupied.append(rect)
                result.append(rect)
                band["y"] += h * scale + reserve + 0.12
                placed = True
                break
            if placed:
                break
        if not placed:
            return None
    return result


def _avoid_visual_overlap(body_shape, planned: list[dict], body_items: list[str], font_path: str | None,
                          initial_size: float | None, canvas_width: float, canvas_height: float):
    """Resolve the body rectangle and the visual boxes together, before any text is written.

    Every conflicting visual may be avoided by ending the body to its left, ending it above the
    visual, or relocating the visual itself. All combinations are enumerated; the winner is the
    largest body rectangle that still fits the text within the allowed reduction and leaves every
    visual placeable. Overlaps are never hidden behind shapes, and the outcome is always reported.
    """
    from pptx.util import Inches  # type: ignore
    geometry = _effective_geometry(body_shape)
    if not geometry or not planned:
        return planned, []
    left, top = geometry[0] / 914400, geometry[1] / 914400
    width, height = geometry[2] / 914400, geometry[3] / 914400
    full = (left, top, width, height)
    boxes = [plan["box"] for plan in planned]
    reserves = [0.45 if plan["visual"].get("caption") else 0.2 for plan in planned]
    # Captions are drawn under the visual, so the reserved band counts as occupied space.
    effective = [(box[0], box[1], box[2], box[3] + reserves[index]) for index, box in enumerate(boxes)]
    conflicting = [index for index, box in enumerate(effective) if _rects_overlap(full, box)]
    if not conflicting:
        return planned, [{"result": "pass", "strategy": "none", "body_box_in": [round(v, 3) for v in full],
                          "detail": "Declared visuals do not overlap the body placeholder."}]
    gap = 0.25
    start = float(min(max(initial_size or 22, 12), 32))
    options = (0, 1, 2) if len(conflicting) <= 4 else (0, 1)
    best = None
    for combo in itertools.product(options, repeat=len(conflicting)):
        rect_w, rect_h = width, height
        relocating = []
        for index, option in zip(conflicting, combo):
            if option == 0:
                rect_w = min(rect_w, boxes[index][0] - left - gap)
            elif option == 1:
                rect_h = min(rect_h, boxes[index][1] - top - gap)
            else:
                relocating.append(index)
        rect = (left, top, rect_w, rect_h)
        if rect_w < 2.8 or rect_h < 1.3:
            continue
        # A visual left in place must not still cross the body rectangle.
        static_overlap = [index for index in range(len(boxes))
                          if index not in relocating and _rects_overlap(rect, effective[index])]
        if static_overlap:
            continue
        fit = _simulate_fit([str(item) for item in body_items], font_path, rect_w, rect_h, initial=start)
        if fit["result"] != "pass":
            continue
        obstacles = [effective[index] for index in range(len(boxes)) if index not in relocating]
        moved = _reflow_visuals([(boxes[index], reserves[index]) for index in relocating], rect,
                                canvas_width, canvas_height, obstacles) if relocating else []
        if moved is None:
            continue
        score = (rect_w * rect_h, -len(relocating), -fit["estimated_height_pt"])
        if best is None or score > best[0]:
            best = (score, rect, fit, relocating, moved, combo)
    if best is None:
        rect = full
        return planned, [{"result": "fail", "strategy": None, "body_box_in": [round(v, 3) for v in rect],
                          "detail": "No body rectangle both fits the displayed text and leaves every declared "
                                    "visual placeable; widen the boxes or shorten the page in pages.json."}]
    _score, rect, _fit, relocating, moved, combo = best
    for position, index in enumerate(relocating):
        planned[index]["box"], planned[index]["reflowed"] = moved[position], True
    _set_shape_geometry(body_shape, left=Inches(rect[0]), top=Inches(rect[1]),
                        width=Inches(rect[2]), height=Inches(rect[3]))
    strategy = "+".join(("avoid-left", "avoid-above", "relocate")[option] for option in combo)
    return planned, [{"result": "pass", "strategy": strategy, "body_box_in": [round(v, 3) for v in rect],
                      "relocated_visuals": planned and [planned[index]["visual"].get("id") for index in relocating],
                      "detail": f"Body set to {rect[2]:.2f}x{rect[3]:.2f} in on a {canvas_width:.2f}x{canvas_height:.2f} in "
                                f"canvas; {len(relocating)} visual box(es) rescaled into the free bands "
                                "without changing content."}]


def _auto_box(position: int, count: int) -> tuple[float, float, float, float]:
    """Deterministic slots for visuals that declare no geometry of their own.

    Previously every auto-placed visual shared one default box, so a page with an original
    figure and a derived chart drew them on top of each other. Slots are stacked with room
    for the caption band; declared coordinates are never overridden.
    """
    if count <= 1:
        return (7.15, 1.45, 5.45, 4.55)
    if count == 2:
        return (7.15, 1.45 + position * 2.45, 5.45, 2.0)
    column, row = position % 2, position // 2
    return (6.55 + column * 3.3, 1.45 + row * 2.45, 3.05, 2.0)


def _visual_pair_checks(page_id: str, planned: list[dict]) -> list[dict]:
    """Verify the final visual boxes do not cover each other, captions included."""
    checks = []
    boxes = [(plan["box"][0], plan["box"][1], plan["box"][2],
              plan["box"][3] + (0.45 if plan["visual"].get("caption") else 0.2)) for plan in planned]
    offenders = []
    for first in range(len(planned)):
        for second in range(first + 1, len(planned)):
            if _rects_overlap(boxes[first], boxes[second]):
                offenders.append([planned[first]["visual"].get("id"), planned[second]["visual"].get("id")])
    if planned:
        checks.append({"check": f"layout_visual_overlap:{page_id}", "result": "fail" if offenders else "pass",
                       "detail": offenders or "Visual boxes and their caption bands are disjoint."})
    return checks


def _fit_box_to_slide(box: tuple[float, float, float, float], slide_width: float, slide_height: float,
                      caption: bool) -> tuple[tuple[float, float, float, float], float]:
    """Scale a visual box uniformly into the actual slide, preserving its aspect and composition."""
    left, top, width, height = box
    reserved = 0.45 if caption else 0.2
    scale = min(1.0, (slide_width - 0.4) / max(left + width, 0.01),
                (slide_height - reserved - 0.2) / max(top + height, 0.01))
    if scale <= 0:
        scale = 0.2
    fitted = (max(0.2, left * scale), max(0.2, top * scale), width * scale, height * scale)
    # Final clamp guarantees no negative or overflowing coordinates even for degenerate boxes.
    left, top, width, height = fitted
    width = max(0.4, min(width, slide_width - left - 0.2))
    height = max(0.4, min(height, slide_height - top - reserved - 0.05))
    return (left, top, width, height), scale


def _bounds_checks(pptx_path: Path) -> list[dict]:
    """Re-open the saved file and verify every shape lies inside the slide canvas."""
    from pptx import Presentation  # type: ignore
    presentation = Presentation(str(pptx_path))
    checks = []
    tolerance = 2000  # EMU, absorbs rounding only
    for index, slide in enumerate(presentation.slides, 1):
        offenders = []
        for shape in slide.shapes:
            try:
                left, top = shape.left, shape.top
                width, height = shape.width or 0, shape.height or 0
            except Exception:
                continue
            if left is None or top is None:
                continue
            if (left < -tolerance or top < -tolerance or left + width > presentation.slide_width + tolerance
                    or top + height > presentation.slide_height + tolerance):
                offenders.append({"shape": shape.name, "left_in": round(left / 914400, 3),
                                  "top_in": round(top / 914400, 3), "width_in": round(width / 914400, 3),
                                  "height_in": round(height / 914400, 3)})
        checks.append({"check": f"layout_bounds:slide{index}", "result": "fail" if offenders else "pass",
                       "detail": offenders or "All shapes lie within the slide canvas."})
    return checks


def render_deck(pages_doc: dict, context: dict, work_dir: str | Path, destination: str | Path,
                template_settings: dict | None = None) -> tuple[dict, list[dict]]:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    settings = template_settings or {}
    work = Path(work_dir)
    template = context.get("template")
    presentation = Presentation(template) if template else Presentation()
    # Without an organizer template the default master ships at 10x7.5in; moving to 16:9
    # also requires scaling the inherited placeholder rectangles, otherwise the right
    # third of every slide stays empty.
    base_width = presentation.slide_width / 914400
    base_height = presentation.slide_height / 914400
    if not template:
        presentation.slide_width = Inches(settings.get("slide_width_inches", 13.333))
        presentation.slide_height = Inches(settings.get("slide_height_inches", 7.5))
    scale_x = (presentation.slide_width / 914400) / base_width
    scale_y = (presentation.slide_height / 914400) / base_height
    rescale = not template and (abs(scale_x - 1) > 0.01 or abs(scale_y - 1) > 0.01)
    _clear_slides(presentation)
    language = context.get("constraints", {}).get("language", "en")
    case_font = context.get("constraints", {}).get("font")
    # A case-declared font wins; otherwise an attached template keeps its theme fonts
    # and only the metrics estimator needs a concrete file.
    requested_font = case_font or (settings.get("font") if not template else None)
    font = choose_font(language, requested_font)
    bindings, checks = [], []
    for index, page in enumerate(pages_doc.get("pages", []), 1):
        slide = presentation.slides.add_slide(_layout_for(presentation, page, page.get("role", "content")))
        if rescale:
            _rescale_slide_placeholders(slide, scale_x, scale_y)
        title = slide.shapes.title
        title_text = str(page.get("slots", {}).get("title", page.get("claim", "")))
        if title is None:
            title = slide.shapes.add_textbox(Inches(0.55), Inches(0.3), Inches(12.2), Inches(0.65))
        title.text = title_text
        for paragraph in title.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(settings.get("title_size_pt", 30))
                if not template:
                    run.font.name = font["family"]
        visuals = page.get("visuals", [])
        canvas_width = presentation.slide_width / 914400
        canvas_height = presentation.slide_height / 914400
        planned = []
        automatic = [visual for visual in visuals
                     if not any(key in visual for key in ("left", "top", "width", "height"))]
        auto_positions = {id(visual): position for position, visual in enumerate(automatic)}
        for visual_index, visual in enumerate(visuals, 1):
            if id(visual) in auto_positions:
                raw_box = _auto_box(auto_positions[id(visual)], len(automatic))
            else:
                raw_box = (float(visual.get("left", 7.15)), float(visual.get("top", 1.45)),
                           float(visual.get("width", 5.45)), float(visual.get("height", 4.55)))
            box, scale = _fit_box_to_slide(raw_box, canvas_width, canvas_height, bool(visual.get("caption")))
            planned.append({"visual": visual, "index": visual_index, "box": box, "scale": scale,
                            "raw_box": raw_box})
        body = page.get("slots", {}).get("body", [])
        if isinstance(body, str):
            body = [body]
        body_shape = _body_placeholder(slide)
        if body_shape is None:
            body_shape = slide.shapes.add_textbox(Inches(0.7), Inches(1.35),
                                                  Inches(6.1 if planned else 11.9), Inches(4.9))
        if planned:
            planned, adjustments = _avoid_visual_overlap(body_shape, planned, body, font["path"],
                                                         settings.get("body_size_pt"), canvas_width, canvas_height)
            for adjustment in adjustments:
                checks.append({"check": f"layout_overlap:{page.get('id', index)}", **adjustment})
            checks.extend(_visual_pair_checks(str(page.get("id", index)), planned))
        fit = _set_body(body_shape, body, font["path"], initial_size=settings.get("body_size_pt"))
        checks.append({"check": f"text_overflow:{page.get('id', index)}", **fit})
        subtitle = page.get("slots", {}).get("subtitle")
        if subtitle:
            placed = False
            for placeholder in slide.placeholders:
                if placeholder == title or placeholder == body_shape or not placeholder.has_text_frame:
                    continue
                try:
                    if int(placeholder.placeholder_format.type) == SUBTITLE_TYPE:
                        placeholder.text = str(subtitle)
                        placed = True
                        break
                except Exception:
                    continue
            if not placed:
                checks.append({"check": f"subtitle_slot:{page.get('id', index)}", "result": "warning",
                               "detail": "The layout has no subtitle placeholder; the subtitle was not rendered."})
        visual_results = []
        for plan in planned:
            visual = plan["visual"]
            box, scale = plan["box"], plan["scale"]
            raw_box = plan["raw_box"]
            kind = visual.get("type", "image")
            visual_id = visual.get("id", f"v{plan['index']}")
            result: dict = {}
            try:
                if kind == "source_figure":
                    image_path = _materialize_figure(visual, context, work)
                    _add_picture_contain(slide, image_path, box)
                    result = {"rendered": True, "source": f"{visual.get('file')} p.{visual.get('page')}",
                              "asset_path": str(image_path)}
                elif kind == "image":
                    _add_picture_contain(slide, visual["path"], box)
                    result = {"rendered": True, "source": Path(str(visual.get("path"))).name,
                              "asset_path": str(visual["path"])}
                elif kind == "chart":
                    result = {"rendered": True, **_add_chart(slide, visual, box)}
                elif kind == "table":
                    _add_table(slide, visual, box)
                    result = {"rendered": True, "rows": len(visual.get("rows", []))}
                else:
                    raise ValueError(f"Visual type '{kind}' is not permitted; only source-bound figures, images, "
                                     "charts and tables may be inserted.")
                if kind in {"chart", "table"}:
                    # Keep the visual definition so a fallback renderer can reproduce it without Office.
                    result["definition"] = copy.deepcopy(visual)
                if visual.get("caption") and kind != "chart":
                    caption = slide.shapes.add_textbox(Inches(box[0]), Inches(box[1] + box[3] + 0.05), Inches(box[2]), Inches(0.4))
                    caption.text = str(visual["caption"])
                    for paragraph in caption.text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.size = Pt(10)
            except Exception as error:
                result = {"rendered": False, "reason": str(error)}
                checks.append({"check": f"visual:{page.get('id', index)}:{visual_id}", "result": "fail",
                               "detail": f"{kind} could not be inserted: {error}"})
            visual_results.append({"id": visual_id, "type": kind, "requested_box_in": raw_box,
                                   "fitted_box_in": box, "fit_scale": round(scale, 4),
                                   "relocated": bool(plan.get("reflowed")),
                                   "caption": visual.get("caption"), **result})
            if scale < 0.999:
                checks.append({"check": f"visual_fit:{page.get('id', index)}:{visual_id}", "result": "pass",
                               "detail": f"Box scaled to {scale:.3f} and clamped to the {canvas_width:.2f}x{canvas_height:.2f} in canvas."})
        evidence = page.get("evidence", [])
        body_geometry = _effective_geometry(body_shape)
        body_box = ([round(value / 914400, 4) for value in body_geometry] if body_geometry and
                    all(value is not None for value in body_geometry) else None)
        title_geometry = _effective_geometry(title)
        title_box = ([round(value / 914400, 4) for value in title_geometry] if title_geometry and
                     all(value is not None for value in title_geometry) else None)
        notes = str(page.get("notes", "")).strip()
        evidence_notes = []
        for item in evidence:
            locator = ", ".join(f"{key}={item[key]}" for key in ("file", "page", "slide", "row", "field") if key in item)
            evidence_notes.append(f"[{locator}] {item.get('quote', '')}")
        try:
            slide.notes_slide.notes_text_frame.text = notes + ("\n\nEvidence:\n" + "\n".join(evidence_notes) if evidence_notes else "")
        except Exception as error:
            checks.append({"check": f"notes_embedding:{page.get('id', index)}", "result": "fail", "detail": str(error)})
        bindings.append({"slide": index, "page_id": page.get("id"), "layout": slide.slide_layout.name,
                         "title_placeholder": title.placeholder_format.idx if title.is_placeholder else None,
                         "body_placeholder": body_shape.placeholder_format.idx if body_shape.is_placeholder else None,
                         "body_box_in": body_box, "title_box_in": title_box,
                         "title_font_size_pt": settings.get("title_size_pt", 30),
                         "body_font_size_pt": fit.get("font_size_pt"), "body_fit": fit.get("result"),
                         "visual_count": len(visuals), "notes_characters": len(notes),
                         "visuals": visual_results})
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(destination)
    checks.append({"check": "editable_pptx", "result": "pass" if destination.stat().st_size > 1000 else "fail",
                   "detail": f"{destination.stat().st_size} bytes"})
    checks.append({"check": "font_selection", "result": "pass" if font.get("path") else "warning",
                   "detail": font})
    checks.extend(_bounds_checks(destination))
    report = {"template": template_inventory(template), "bindings": bindings,
              "canvas_inches": [round(presentation.slide_width / 914400, 3), round(presentation.slide_height / 914400, 3)],
              "placeholders_rescaled": rescale,
              "master_modified": False, "auto_fit_used": False, "font": font,
              "slide_count": len(presentation.slides), "pptx": str(destination)}
    return report, checks
