#!/usr/bin/env python3
"""One-case entry point for evidence-bound academic presentation generation/editing."""
from __future__ import annotations

import argparse
import copy
from datetime import datetime, timezone
import json
from pathlib import Path
import re
import shutil
import sys
import traceback

from lib.caseio import prepare_case, read_json, render_source_previews, write_json
from lib.deck import automatic_draft, ingest_starting_deck, render_deck, template_inventory
from lib.evidence import apply_operations, diff_pages, outline_from_pages, verify_pages
from lib.export import export_deck
from lib.fonts import probe
from lib.verify import completion_status, contract_fields, mirror_contract, public_sources


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def latest_version(out: Path) -> int:
    versions = []
    root = out / "versions"
    if root.is_dir():
        for path in root.iterdir():
            match = re.fullmatch(r"v(\d+)", path.name)
            if match and path.is_dir():
                versions.append(int(match.group(1)))
    return max(versions, default=0)


def base_result(context: dict, sources: list[dict], missing: list[dict], status: str = "incomplete") -> dict:
    return {"case_id": context.get("case_id", ""),
            "parse": context.get("parse", {"status": "failed", "notes": []}),
            "case_status": status, "status": status,
            "artifact": {"editable_source": "deck.pptx", "page_source": "pages.json", "exports": [], "preview": None,
                         "previews": [], "run_log": "run_log.json", "figure_map": "figure_map.json"},
            "pages": [], "evidence": [], "verification": [], "change_log": [],
            "missing_information": copy.deepcopy(missing), "uncertainty": [],
            "sources": public_sources(sources), "versions": [], "diff": "diff.json",
            "started_at": utc_now()}


def validate_pages_doc(document: dict) -> None:
    if not isinstance(document, dict) or not isinstance(document.get("pages"), list) or not document["pages"]:
        raise ValueError("pages.json must be an object with a non-empty pages array.")
    identifiers = set()
    for index, page in enumerate(document["pages"], 1):
        if not isinstance(page, dict):
            raise ValueError(f"Page {index} is not an object.")
        page.setdefault("id", f"p{index:02d}")
        if page["id"] in identifiers:
            raise ValueError(f"Duplicate page id: {page['id']}")
        identifiers.add(page["id"])
        page.setdefault("role", "content")
        page.setdefault("claim", page.get("slots", {}).get("title", ""))
        page.setdefault("layout", "title_and_content")
        page.setdefault("slots", {})
        page.setdefault("notes", "")
        page.setdefault("evidence", [])
        page.setdefault("visuals", [])
        if not isinstance(page["slots"], dict) or not isinstance(page["evidence"], list) or not isinstance(page["visuals"], list):
            raise ValueError(f"Invalid slots/evidence/visuals on {page['id']}.")


def _deduplicate_missing(rows: list[dict]) -> list[dict]:
    seen, output = set(), []
    for row in rows:
        key = (row.get("field"), row.get("reason"))
        if key not in seen:
            seen.add(key)
            output.append(row)
    return output


def dependency_from_error(error: BaseException) -> str | None:
    """Map an import failure onto the missing optional/required dependency."""
    if not isinstance(error, ImportError):
        return None
    message = str(error)
    match = re.search(r"No module named '([^']+)'", message)
    return match.group(1) if match else message[:120]


def package_fingerprint() -> str:
    """Hash the shipped text resources so a result can be tied to an exact Skill version."""
    import hashlib
    root = Path(__file__).resolve().parent
    digest = hashlib.sha256()
    for path in sorted(root.rglob("*")):
        if path.is_file() and "__pycache__" not in path.parts:
            digest.update(str(path.relative_to(root)).replace("\\", "/").encode("utf-8"))
            digest.update(path.read_bytes())
    return digest.hexdigest()


def add_timing_plan(outline: list[dict], constraints: dict) -> int:
    """Allocate the requested talk time across the pages that actually exist; returns planned seconds."""
    minutes = constraints.get("duration_minutes")
    if not minutes or not isinstance(outline, list) or not outline:
        return 0
    weights = []
    for page in outline:
        body = page.get("body") or page.get("bullets") or page.get("slots", {}).get("body", []) or []
        weights.append(0.6 if page.get("role") == "title" else 1.0 + 0.35 * len(body))
    total = sum(weights) or 1.0
    budget = float(minutes) * 60.0
    for page, weight in zip(outline, weights):
        page["planned_seconds"] = int(round(budget * weight / total / 5.0) * 5)
    return sum(page["planned_seconds"] for page in outline)


def run(args: argparse.Namespace) -> int:
    out = Path(args.out).resolve()
    work = Path(args.work).resolve() if args.work else out / "work"
    out.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)
    write_json(out / "probe.json", probe())
    run_log = {"stage": args.stage, "case": str(args.case), "out": str(out), "work": str(work),
               "operations": args.operations, "reason": args.reason, "rollback_version": args.version,
               "started_at": utc_now(), "python": sys.version.split()[0], "platform": sys.platform,
               "package_sha256": package_fingerprint(), "invocation": " ".join(sys.argv)}
    write_json(out / "run_log.json", run_log)
    context, sources, input_missing = {}, [], []
    # Define the page source before anything can fail so the failure path can preserve it.
    pages_path = Path(args.pages).resolve() if args.pages else work / "pages.json"
    try:
        if args.stage in {"all", "prepare"}:
            context, sources, input_missing = prepare_case(args.case, work)
            if context.get("starting_deck"):
                starting = ingest_starting_deck(context["starting_deck"], work)
            else:
                starting = None
            if starting:
                write_json(work / "starting_pages.json", starting)
            layout_map = template_inventory(context.get("template"))
            write_json(out / "layout_map.json", layout_map)
            write_json(out / "source_inventory.json", read_json(work / "source_inventory.json"))
            # Real source coordinates and page renders let the agent cite figures instead of guessing.
            if (work / "figure_map.json").is_file():
                shutil.copyfile(work / "figure_map.json", out / "figure_map.json")
            preview_info = render_source_previews(sources, work)
            write_json(work / "source_previews.json", preview_info)
            for note in preview_info.get("notes", []):
                context["parse"].setdefault("notes", []).append(note)
            write_json(work / "case_context.json", context)
            pages_path = Path(args.pages).resolve() if args.pages else work / "pages.json"
            if not pages_path.exists():
                draft = automatic_draft(context, sources, starting)
                write_json(pages_path, draft)
            skeleton = base_result(context, sources, input_missing, "blocked" if input_missing else "incomplete")
            skeleton["verification"].append({"check": "prepare", "result": "fail" if input_missing else "pass",
                                             "detail": "Inputs extracted; scientific synthesis and final rendering remain."})
            mirror_contract(skeleton, context.get("output_contract"), {})
            write_json(out / "result.json", skeleton)
            if args.stage == "prepare" or input_missing:
                return 0
        else:
            context = read_json(work / "case_context.json")
            sources = read_json(work / "source_text.json").get("sources", [])
            pages_path = Path(args.pages).resolve() if args.pages else work / "pages.json"
        if args.stage == "rollback":
            if args.version is None:
                raise ValueError("Rollback requires --version N.")
            source_version = out / "versions" / f"v{args.version}" / "pages.json"
            if not source_version.is_file():
                raise FileNotFoundError(f"Rollback version not found: {source_version}")
            shutil.copyfile(source_version, pages_path)
            args.reason = args.reason or f"Rollback to version {args.version}; rendered as a new auditable version."
        if not pages_path.is_file():
            raise FileNotFoundError(f"Page source not found: {pages_path}")
        pages_doc = read_json(pages_path)
        operations = []
        if args.operations:
            pages_doc, operations = apply_operations(pages_doc, read_json(args.operations))
        validate_pages_doc(pages_doc)
        write_json(pages_path, pages_doc)
        write_json(out / "pages.json", pages_doc)
        outline = outline_from_pages(pages_doc)
        planned_seconds = add_timing_plan(outline, context.get("constraints", {}))
        write_json(out / "outline.json", outline)
        previous_number = latest_version(out)
        previous_doc = read_json(out / "versions" / f"v{previous_number}" / "pages.json") if previous_number else None
        unchanged = previous_doc == pages_doc and (out / "versions" / f"v{previous_number}" / "deck.pptx").is_file()
        version_number = previous_number if unchanged else previous_number + 1
        version_dir = out / "versions" / f"v{version_number}"
        version_dir.mkdir(parents=True, exist_ok=True)
        write_json(version_dir / "pages.json", pages_doc)
        reason = args.reason or ("Revalidated unchanged page source." if unchanged else
                                 "Initial source-grounded generation." if version_number == 1 else "Localized page-source edit and full-deck rerender.")
        diff = diff_pages(previous_doc if not unchanged else pages_doc, pages_doc,
                          previous_number if not unchanged else version_number, version_number, reason, operations)
        if unchanged:
            diff.update({"from_version": version_number, "to_version": version_number, "changed_pages": [],
                         "reason": reason, "operations": []})
        write_json(version_dir / "diff.json", diff)
        write_json(out / "diff.json", diff)
        settings_path = Path(__file__).parent / "templates" / "academic.json"
        settings = read_json(settings_path) if settings_path.is_file() else {}
        if unchanged:
            shutil.copyfile(version_dir / "deck.pptx", out / "deck.pptx")
            previous_render = read_json(version_dir / "render.json")
            render_report = {"template": template_inventory(context.get("template")), "bindings": previous_render.get("bindings", []),
                             "canvas_inches": previous_render.get("canvas_inches"),
                             "font": previous_render.get("font"),
                             "master_modified": False, "auto_fit_used": False, "slide_count": len(pages_doc["pages"]),
                             "reused_version": version_number}
            render_checks = [{"check": "editable_pptx", "result": "pass", "detail": "Reused unchanged editable deck."}]
        else:
            render_report, render_checks = render_deck(pages_doc, context, work, version_dir / "deck.pptx", settings)
            write_json(version_dir / "render.json", render_report)
            shutil.copyfile(version_dir / "deck.pptx", out / "deck.pptx")
        write_json(out / "render.json", render_report)
        result = base_result(context, sources, input_missing)
        result["pages"] = [{"slide": index, **page} for index, page in enumerate(pages_doc["pages"], 1)]
        result["versions"] = [{"version": number, "pages": f"versions/v{number}/pages.json",
                               "deck": f"versions/v{number}/deck.pptx", "diff": f"versions/v{number}/diff.json",
                               "rollback": f"--stage rollback --version {number}"}
                              for number in range(1, version_number + 1)]
        result["render"] = render_report
        result["change_log"] = [{"version": version_number, "file": "pages.json", "change": diff["changed_pages"],
                                 "reason": reason, "rerendered": not unchanged}]
        write_json(out / "change_log.json", result["change_log"])
        result["verification"].extend(render_checks)
        if planned_seconds:
            result["verification"].append({"check": "timing_plan", "result": "pass",
                                           "detail": f"Allocated {planned_seconds}s over {len(outline)} pages for the requested "
                                                     f"{context.get('constraints', {}).get('duration_minutes')} minute talk; see outline.json."})
        write_json(out / "result.json", result)
        export_artifact, export_checks = export_deck(out / "deck.pptx", pages_doc, out, work,
                                                     (render_report.get("canvas_inches") or [13.333, 7.5])[:2],
                                                     render_report.get("bindings", []))
        result["verification"].extend(export_checks)
        result["artifact"].update({"exports": ([export_artifact["pdf"]] if export_artifact.get("pdf") else []) + export_artifact["previews"],
                                   "preview": export_artifact["previews"][0] if export_artifact["previews"] else None,
                                   "previews": export_artifact["previews"], "renderer": export_artifact["renderer"],
                                   "pdf_fonts": export_artifact.get("pdf_fonts", [])})
        task_record = {"file": Path(context["task_path"]).name if context.get("task_path") else "task.md",
                       "kind": "task", "text": context.get("task_text", "")}
        evidence_sources = sources + ([task_record] if task_record["text"] else [])
        evidence_rows, evidence_checks, visual_missing, data_map = verify_pages(pages_doc, evidence_sources)
        result["evidence"] = evidence_rows
        result["verification"].extend(evidence_checks)
        write_json(out / "evidence_map.json", evidence_rows)
        write_json(out / "data_map.json", data_map)
        constraints = context.get("constraints", {})
        count = len(pages_doc["pages"])
        expected = constraints.get("slide_count")
        if expected:
            result["verification"].append({"check": "slide_count", "result": "pass" if count == expected else "fail",
                                           "detail": f"Required {expected}; generated {count}."})
        if constraints.get("max_slides"):
            result["verification"].append({"check": "slide_count_max", "result": "pass" if count <= constraints["max_slides"] else "fail",
                                           "detail": f"Maximum {constraints['max_slides']}; generated {count}."})
        supplied_path = work / "contract_values.json"
        supplied = read_json(supplied_path) if supplied_path.is_file() else {}
        preliminary = completion_status(context.get("parse", {}).get("status", "failed"), input_missing + visual_missing, [], result["verification"])
        result["case_status"] = result["status"] = preliminary
        contract_missing = mirror_contract(result, context.get("output_contract"), supplied)
        result["verification"].append({"check": "output_contract_fields", "result": "fail" if contract_missing else "pass",
                                       "detail": f"{len(contract_fields(context.get('output_contract')))} declared fields; {len(contract_missing)} unresolved."})
        final_status = completion_status(context.get("parse", {}).get("status", "failed"), input_missing + visual_missing,
                                         contract_missing, result["verification"])
        result["case_status"] = result["status"] = final_status
        for field in contract_fields(context.get("output_contract")):
            if "status" in re.sub(r"[^a-z0-9]", "", field["name"].lower()) and isinstance(result.get(field["name"]), str):
                result[field["name"]] = final_status
        result["missing_information"] = _deduplicate_missing(result["missing_information"] + visual_missing + contract_missing)
        if export_artifact["renderer"] == "pages-json-pillow-fallback":
            result["uncertainty"].append("PPTX rendering fidelity remains unchecked because no Office renderer completed.")
        if not context.get("template"):
            result["uncertainty"].append("No organizer template was discovered; the built-in academic layout was used.")
        # Additive review metadata only: these summaries never alter page content or completion status.
        counts = {"pass": 0, "fail": 0, "warning": 0}
        for check in result["verification"]:
            outcome = check.get("result")
            counts[outcome] = counts.get(outcome, 0) + 1
        result["verification_summary"] = {**counts, "total": len(result["verification"])}
        content_pages = [page for page in pages_doc["pages"] if page.get("role") != "title"]
        result["evidence_coverage"] = {
            "content_pages": len(content_pages),
            "pages_with_evidence": sum(1 for page in content_pages if page.get("evidence")),
            "evidence_rows": len(evidence_rows),
            "failed_number_checks": sum(1 for check in result["verification"]
                                        if str(check.get("check", "")).startswith("number")
                                        and check.get("result") == "fail"),
            "figures": sum(1 for page in content_pages for visual in page.get("visuals", [])
                           if visual.get("type") == "source_figure"),
            "charts": sum(1 for page in content_pages for visual in page.get("visuals", [])
                          if visual.get("type") == "chart")}
        result["finished_at"] = utc_now()
        write_json(out / "result.json", result)
        return 0
    except Exception as error:
        parse = dict(context.get("parse", {"status": "failed", "notes": []}))
        dependency = dependency_from_error(error)
        if dependency:
            # A missing library is an environment limitation, not a corrupt input: keep parse.status
            # intact and record exactly which package blocked the run.
            parse.setdefault("notes", []).append(f"Dependency unavailable: {dependency}")
            status = "blocked"
        else:
            parse["status"] = "failed"
            parse.setdefault("notes", []).append(str(error))
            status = "failed"
        result = base_result(context, sources, input_missing, status)
        result["parse"] = parse
        if dependency:
            result["missing_information"].append({"field": f"dependency:{dependency}", "reason": str(error)})
        else:
            result["missing_information"].append({"field": "runtime", "reason": str(error)})
        result["verification"].append({"check": "runtime", "result": "fail", "detail": traceback.format_exc(limit=5)})
        # Preserve whatever the pipeline already produced so a partial run stays reviewable.
        if pages_path.is_file() and not (out / "pages.json").is_file():
            shutil.copyfile(pages_path, out / "pages.json")
        # Even on failure the result must mirror the case's own output contract keys.
        supplied_path = work / "contract_values.json"
        supplied = read_json(supplied_path) if supplied_path.is_file() else {}
        unresolved = mirror_contract(result, context.get("output_contract"), supplied)
        result["missing_information"] = _deduplicate_missing(result["missing_information"] + unresolved)
        for field in contract_fields(context.get("output_contract")):
            if "status" in re.sub(r"[^a-z0-9]", "", field["name"].lower()) and isinstance(result.get(field["name"]), str):
                result[field["name"]] = status
        write_json(out / "result.json", result)
        return 0
    finally:
        # The run log survives failures and ties the artifacts to an exact package hash.
        run_log["finished_at"] = utc_now()
        try:
            if (out / "result.json").is_file():
                run_log["case_status"] = read_json(out / "result.json").get("case_status")
        except Exception:
            pass
        write_json(out / "run_log.json", run_log)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True, help="One case.json; never a multi-case batch.")
    parser.add_argument("--out", required=True, help="Final artifact directory.")
    parser.add_argument("--work", help="Intermediate directory; default: <out>/work.")
    parser.add_argument("--stage", choices=("all", "prepare", "finalize", "rollback"), default="all")
    parser.add_argument("--pages", help="Page-source JSON; default: <work>/pages.json.")
    parser.add_argument("--operations", help="Localized edit-operation JSON applied before finalization.")
    parser.add_argument("--reason", help="Human-auditable reason for this revision.")
    parser.add_argument("--version", type=int, help="Source version for rollback.")
    args = parser.parse_args()
    return run(args)


if __name__ == "__main__":
    sys.exit(main())
