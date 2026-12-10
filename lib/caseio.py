"""Input discovery, source extraction, and case-constraint parsing."""
from __future__ import annotations

import csv
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import zipfile
from xml.etree import ElementTree as ET

SUPPORTED = {".pdf", ".pptx", ".potx", ".md", ".txt", ".csv", ".json", ".docx", ".png", ".jpg", ".jpeg", ".webp"}
DECK_SUFFIXES = {".pptx", ".potx"}


def read_json(path: str | Path):
    with open(path, "r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def write_json(path: str | Path, value) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_name(target.name + ".tmp")
    with open(temporary, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    os.replace(temporary, target)


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _walk_strings(value, trail=()):
    if isinstance(value, dict):
        for key, item in value.items():
            yield from _walk_strings(item, trail + (str(key),))
    elif isinstance(value, list):
        for index, item in enumerate(value):
            yield from _walk_strings(item, trail + (str(index),))
    elif isinstance(value, str):
        yield value, trail


def _resolve_file(raw: str, case_dir: Path) -> Path | None:
    if not raw or "://" in raw or raw.startswith("wenyon:"):
        return None
    candidate = Path(raw.strip().strip("\"'"))
    if candidate.suffix.lower() not in SUPPORTED:
        return None
    trials = [candidate] if candidate.is_absolute() else [case_dir / candidate, Path("/input") / candidate, Path.cwd() / candidate]
    for trial in trials:
        try:
            if trial.is_file():
                return trial.resolve()
        except OSError:
            continue
    return None


def discover_files(case: dict, case_path: Path) -> list[dict]:
    case_dir = case_path.parent
    found: dict[str, dict] = {}

    def add(path: Path, context: str) -> None:
        key = str(path).lower()
        if key in found:
            if context and context not in found[key]["context"]:
                found[key]["context"] += " " + context
            return
        try:
            size = path.stat().st_size
        except OSError:
            return
        found[key] = {"path": str(path), "name": path.name, "suffix": path.suffix.lower(), "size": size, "context": context.lower()}

    referenced = 0
    for raw, trail in _walk_strings(case):
        path = _resolve_file(raw, case_dir)
        if path and path.name != case_path.name:
            add(path, " ".join(trail))
            referenced += 1
    try:
        for path in case_dir.iterdir():
            if not path.is_file() or path.suffix.lower() not in SUPPORTED or path.name == case_path.name:
                continue
            # Explicit case references define the evidence scope. Unreferenced helper
            # documents/JSON (schemas, examples, operations) must not become sources.
            if referenced and path.suffix.lower() in {".md", ".txt", ".json"}:
                continue
            add(path, "input directory")
    except OSError:
        pass
    files = list(found.values())
    for item in files:
        words = (item["context"] + " " + item["name"]).lower()
        if item["suffix"] in DECK_SUFFIXES:
            if re.search(r"template|master|layout|模板|母版", words):
                item["role"] = "template"
            elif re.search(r"start|existing|draft|deck|edit|adapt|初始|原稿|现成|编辑", words):
                item["role"] = "starting_deck"
            else:
                item["role"] = "presentation_source"
        else:
            item["role"] = "source"
    return files


def task_text_for(case: dict, case_path: Path) -> tuple[str, str | None]:
    for key in ("task_file", "task_md", "instruction_file"):
        raw = case.get(key)
        if isinstance(raw, str):
            path = _resolve_file(raw, case_path.parent)
            if path:
                return path.read_text(encoding="utf-8-sig"), str(path)
    for path in (case_path.parent / "task.md", Path("/input/task.md")):
        if path.is_file():
            return path.read_text(encoding="utf-8-sig"), str(path.resolve())
    for key in ("task", "instruction", "instructions", "prompt", "description"):
        if isinstance(case.get(key), str):
            return case[key], None
    return "", None


def _page_text(page) -> tuple[str, str]:
    """Extract text in reading order, detecting a genuine two-column layout.

    PyMuPDF's default order can interleave the two columns of a paper, which would mix
    unrelated sentences into the same evidence quote. Column detection requires at least two
    blocks on each side; anything spanning the gutter stays a header or footer.
    """
    blocks = [block for block in page.get_text("blocks") if len(block) >= 5 and str(block[4]).strip()]
    if len(blocks) < 4:
        return page.get_text("text"), "single-column"
    width = page.rect.width or 1.0
    left, right, spanning = [], [], []
    for block in blocks:
        x0, _y0, x1 = block[0], block[1], block[2]
        if x1 <= width * 0.58:
            left.append(block)
        elif x0 >= width * 0.42:
            right.append(block)
        else:
            spanning.append(block)
    if len(left) < 2 or len(right) < 2:
        return page.get_text("text"), "single-column"
    top = min(block[1] for block in left + right)
    header = [block for block in spanning if block[1] <= top + 5]
    header_ids = {id(block) for block in header}
    footer = [block for block in spanning if id(block) not in header_ids]
    ordered = (sorted(header, key=lambda block: block[1]) + sorted(left, key=lambda block: block[1])
               + sorted(right, key=lambda block: block[1]) + sorted(footer, key=lambda block: block[1]))
    return "\n".join(str(block[4]).strip() for block in ordered), "two-column"


CAPTION_RE = re.compile(r"^\s*(?:figure|fig\.?|table|tab\.?|图|表|附图|附表)\s*[sS]?\d+", re.IGNORECASE)


def _merge_boxes(boxes: list, gap: float = 12.0) -> list:
    """Union nearby vector regions so a multi-path plot is offered as one crop candidate."""
    import fitz  # type: ignore
    merged: list[list] = []
    for box in boxes:
        if box.width < 1 or box.height < 1:
            continue
        target = None
        for entry in merged:
            grown = fitz.Rect(entry[0])
            grown.x0 -= gap
            grown.y0 -= gap
            grown.x1 += gap
            grown.y1 += gap
            if grown.intersects(box):
                target = entry
                break
        if target is None:
            merged.append([fitz.Rect(box), 1])
        else:
            target[0] = target[0] | box
            target[1] += 1
    return merged


def _page_figures(page) -> list[dict]:
    """Real figure regions on a PDF page, with the page coordinate system the cropper expects."""
    import fitz  # type: ignore
    candidates = []
    try:
        for info in page.get_image_info():
            box = fitz.Rect(info["bbox"])
            if box.width >= 45 and box.height >= 45:
                candidates.append({"kind": "raster", "rect": [round(v, 2) for v in box],
                                   "area": round(box.width * box.height, 1)})
    except Exception:
        pass
    try:
        drawings = page.get_drawings()
        capped = False
        if len(drawings) > 250:
            # Merging is quadratic; keep the largest regions so a path-heavy plot cannot stall a case.
            drawings = sorted(drawings, key=lambda item: abs(item["rect"].get_area()), reverse=True)[:250]
            capped = True
        boxes = [fitz.Rect(drawing["rect"]) for drawing in drawings]
        merged = _merge_boxes(boxes)
        for box, paths in merged:
            if box.width >= 60 and box.height >= 60:
                candidate = {"kind": "vector", "rect": [round(v, 2) for v in box],
                             "paths": paths, "area": round(box.width * box.height, 1)}
                if capped:
                    candidate["note"] = "Only the 250 largest vector regions were analysed on this path-heavy page."
                candidates.append(candidate)
    except Exception:
        pass
    if not candidates:
        return []
    try:
        blocks = [block for block in page.get_text("blocks") if len(block) >= 5 and CAPTION_RE.match(str(block[4]).strip())]
    except Exception:
        blocks = []
    for candidate in candidates:
        box = fitz.Rect(candidate["rect"])
        best = None
        for block in blocks:
            caption_box = fitz.Rect(block[:4])
            vertical = caption_box.y0 - box.y1 if caption_box.y0 >= box.y0 else box.y0 - caption_box.y1
            horizontal_overlap = min(caption_box.x1, box.x1) - max(caption_box.x0, box.x0)
            if vertical > 70 or horizontal_overlap < -30:
                continue
            score = abs(vertical)
            if best is None or score < best[0]:
                best = (score, str(block[4]).strip())
        if best:
            candidate["caption_hint"] = best[1][:300]
        candidate["rect_pt"] = candidate["rect"]
    return sorted(candidates, key=lambda item: (item["rect"][1], item["rect"][0]))


def _pdf_record(path: Path) -> dict:
    record = {"file": path.name, "path": str(path), "kind": "pdf", "pages": [], "text": ""}
    try:
        import fitz  # type: ignore
        with fitz.open(path) as document:
            for index, page in enumerate(document):
                text, layout = _page_text(page)
                record["pages"].append({"page": index + 1, "text": text, "layout": layout,
                                        "width_pt": round(page.rect.width, 2), "height_pt": round(page.rect.height, 2),
                                        "figures": _page_figures(page)})
        record["text"] = "\n\f\n".join(page["text"] for page in record["pages"])
        record["two_column_pages"] = [page["page"] for page in record["pages"] if page["layout"] == "two-column"]
        record["figure_count"] = sum(len(page["figures"]) for page in record["pages"])
        return record
    except Exception as fitz_error:
        executable = shutil.which("pdftotext")
        if not executable:
            raise RuntimeError(f"PDF parser unavailable: {fitz_error}")
        completed = subprocess.run([executable, "-layout", str(path), "-"], capture_output=True, timeout=180)
        if completed.returncode:
            raise RuntimeError(completed.stderr.decode("utf-8", "replace")[-1000:])
        text = completed.stdout.decode("utf-8", "replace")
        record["pages"] = [{"page": index + 1, "text": page} for index, page in enumerate(text.split("\f")) if page.strip()]
        record["text"] = text
        record["parser"] = "pdftotext"
        return record


def _pptx_record(path: Path) -> dict:
    from pptx import Presentation  # type: ignore
    presentation = Presentation(str(path))
    record = {"file": path.name, "path": str(path), "kind": "pptx", "slides": [], "text": ""}
    chunks = []
    for index, slide in enumerate(presentation.slides):
        texts = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                texts.append(shape.text.strip())
        notes = ""
        try:
            frame = slide.notes_slide.notes_text_frame
            if frame is not None:
                notes = frame.text.strip()
        except Exception:
            pass
        record["slides"].append({"slide": index + 1, "text": "\n".join(texts), "notes": notes})
        chunks.append("\n".join(texts + ([notes] if notes else [])))
    record["text"] = "\n\f\n".join(chunks)
    return record


def _docx_record(path: Path) -> dict:
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("word/document.xml")
    root = ET.fromstring(xml)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    paragraphs = []
    for paragraph in root.findall(".//w:p", ns):
        text = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))
        if text.strip():
            paragraphs.append(text)
    return {"file": path.name, "path": str(path), "kind": "docx", "paragraphs": paragraphs, "text": "\n".join(paragraphs)}


def extract_record(item: dict) -> dict:
    path = Path(item["path"])
    suffix = item["suffix"]
    if suffix == ".pdf":
        record = _pdf_record(path)
    elif suffix in DECK_SUFFIXES:
        record = _pptx_record(path)
    elif suffix == ".docx":
        record = _docx_record(path)
    elif suffix == ".csv":
        with open(path, "r", encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
        fields = list(rows[0].keys()) if rows else []
        record = {"file": path.name, "path": str(path), "kind": "csv", "fields": fields, "rows": rows}
        record["text"] = "\n".join([", ".join(fields)] + [", ".join(str(row.get(field, "")) for field in fields) for row in rows])
    elif suffix in {".png", ".jpg", ".jpeg", ".webp"}:
        record = {"file": path.name, "path": str(path), "kind": "image", "text": ""}
    else:
        text = path.read_text(encoding="utf-8-sig")
        record = {"file": path.name, "path": str(path), "kind": suffix.lstrip("."), "text": text,
                  "lines": [{"line": index + 1, "text": line} for index, line in enumerate(text.splitlines())]}
    record["sha256"] = sha256_file(path)
    record["role"] = item["role"]
    return record


def _numeric_constraint(case: dict, names: set[str]):
    for key, value in _walk_items(case):
        normalized = re.sub(r"[^a-z0-9]", "", key.lower())
        if normalized in names and isinstance(value, (int, float)) and not isinstance(value, bool):
            return value
    return None


def _walk_items(value, trail=()):
    if isinstance(value, dict):
        for key, item in value.items():
            yield str(key), item
            yield from _walk_items(item, trail + (str(key),))
    elif isinstance(value, list):
        for item in value:
            yield from _walk_items(item, trail)


def parse_constraints(case: dict, task_text: str) -> dict:
    exact = _numeric_constraint(case, {"slidecount", "numslides", "numberofslides", "pagecount", "targetslides"})
    maximum = _numeric_constraint(case, {"maxslides", "maximumslides", "slidelimit", "maxpages"})
    minimum = _numeric_constraint(case, {"minslides", "minimumslides", "minpages"})
    if exact is None:
        matches = list(re.finditer(r"(?<!\d)(\d{1,2})\s*(?:slides?|pages?|页)(?!\w)", task_text, re.I))
        if matches:
            match = matches[-1]
            exact = int(match.group(1))
            local = match.group(0).lower()
            if re.search(r"at most|no more than|up to|不超过|最多|以内", local):
                maximum, exact = exact, None
    duration = _numeric_constraint(case, {"durationminutes", "presentationminutes", "timelimitminutes"})
    if duration is None:
        match = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|分钟)", task_text, re.I)
        if match:
            duration = float(match.group(1))
    audience = None
    for key, value in _walk_items(case):
        if key.lower() in {"audience", "target_audience", "听众"} and isinstance(value, str):
            audience = value
            break
    language = "en"
    if re.search(r"中文|汉语|Chinese", task_text) or re.search(r"[\u4e00-\u9fff]", str(case.get("language", ""))):
        language = "zh"
    if re.search(r"英文|英语|in English|English-language", task_text, re.I):
        language = "en"
    font = None
    for key, value in _walk_items(case):
        if key.lower() in {"font", "font_family", "preferred_font", "typeface"} and isinstance(value, str) and value.strip():
            font = value.strip()
            break
    return {"slide_count": int(exact) if exact else None, "max_slides": int(maximum) if maximum else None,
            "min_slides": int(minimum) if minimum else None, "duration_minutes": duration,
            "audience": audience, "language": language, "font": font}


def prepare_case(case_file: str | Path, work_dir: str | Path) -> tuple[dict, list[dict], list[dict]]:
    case_path = Path(case_file).resolve()
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)
    case = read_json(case_path)
    missing: list[dict] = []
    notes: list[str] = []
    case_id = case.get("case_id", case.get("caseId", case.get("id")))
    if not case_id:
        missing.append({"field": "case_id", "reason": "Required case identifier is absent."})
    contract = case.get("output_contract", case.get("outputContract", case.get("contract", case.get("contracts", case.get("spec")))))
    if contract is None:
        missing.append({"field": "output_contract", "reason": "Required output contract is absent."})
    task_text, task_path = task_text_for(case, case_path)
    files = discover_files(case, case_path)
    sources, extracted = [], []
    for item in files:
        try:
            record = extract_record(item)
            sources.append(record)
            extracted.append({key: item[key] for key in ("name", "role", "size")})
        except Exception as error:
            notes.append(f"Could not parse {item['name']}: {error}")
            missing.append({"field": item["name"], "reason": f"Source parsing failed: {error}"})
    task_name = Path(task_path).name if task_path else None
    scientific = [record for record in sources
                  if record.get("file") != task_name and record.get("kind") not in {"image", "task"}]
    if not any(record["kind"] in {"pdf", "pptx", "docx", "md", "txt", "csv", "json"}
               and record.get("text", "").strip() for record in scientific):
        missing.append({"field": "source_material",
                        "reason": "No readable scientific source or starting deck was found; the task instruction file alone cannot supply scientific content."})
    deck_candidates = [item for item in files if item["role"] == "starting_deck"]
    template_candidates = [item for item in files if item["role"] == "template"]
    if not deck_candidates and re.search(r"edit|adapt|revise|compress|translate|编辑|修改|压缩|翻译", task_text, re.I):
        deck_candidates = [item for item in files if item["role"] == "presentation_source"]
    starting_deck = deck_candidates[0]["path"] if deck_candidates else None
    template = (template_candidates[0]["path"] if template_candidates else starting_deck)
    constraints = parse_constraints(case, task_text)
    context = {
        "case_id": str(case_id) if case_id is not None else "",
        "title": case.get("title", case.get("title_zh", "Academic presentation")),
        "case_path": str(case_path), "task_path": task_path, "task_text": task_text,
        "output_contract": contract, "constraints": constraints, "files": files,
        "starting_deck": starting_deck, "template": template,
        "parse": {"status": "partial" if notes else "ok", "notes": notes},
    }
    write_json(work / "case_context.json", context)
    write_json(work / "source_text.json", {"sources": sources})
    write_json(work / "source_inventory.json", {"files": extracted, "task": Path(task_path).name if task_path else None})
    figure_map = []
    for record in sources:
        if record.get("kind") != "pdf":
            continue
        pages = [{"page": page["page"], "width_pt": page.get("width_pt"), "height_pt": page.get("height_pt"),
                  "figures": page.get("figures", [])} for page in record.get("pages", [])]
        if any(page["figures"] for page in pages):
            figure_map.append({"file": record["file"], "path": record["path"], "pages": pages})
    write_json(work / "figure_map.json", {"sources": figure_map,
                                          "note": "rect is in PDF points in the source page coordinate system; "
                                                  "caption_hint is text found near the region, not a verified figure label."})
    return context, sources, missing


def render_source_previews(sources: list[dict], work_dir: str | Path, max_pages: int = 24) -> dict:
    """Render original PDF pages so the agent can verify figures visually before cropping.

    Never a substitute for text extraction: it is an inspection aid with its own provenance,
    and pages beyond the cap are listed instead of silently dropped.
    """
    work = Path(work_dir)
    previews: dict[str, list] = {}
    notes: list[str] = []
    try:
        import fitz  # type: ignore
    except Exception as error:
        return {"previews": {}, "notes": [f"Source page previews unavailable: {error}"]}
    for record in sources:
        if record.get("kind") != "pdf" or not record.get("path"):
            continue
        figures_by_page = {int(page["page"]): [figure["rect"] for figure in page.get("figures", [])]
                           for page in record.get("pages", [])}
        try:
            with fitz.open(record["path"]) as document:
                target = work / "source_pages" / Path(record["file"]).stem
                target.mkdir(parents=True, exist_ok=True)
                limit = min(document.page_count, max_pages)
                entries = []
                for index in range(limit):
                    page = document[index]
                    pixmap = page.get_pixmap(matrix=fitz.Matrix(1.3, 1.3), alpha=False)
                    path = target / f"page-{index + 1:02d}.png"
                    pixmap.save(path)
                    entries.append({"page": index + 1, "image": str(path),
                                    "figures": figures_by_page.get(index + 1, [])})
                if document.page_count > limit:
                    notes.append(f"{record['file']}: only the first {limit} of {document.page_count} pages were rendered for inspection.")
                previews[record["file"]] = entries
        except Exception as error:
            notes.append(f"{record.get('file')}: page preview failed: {error}")
    return {"previews": previews, "notes": notes}

