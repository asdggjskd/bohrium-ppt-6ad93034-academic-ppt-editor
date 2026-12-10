"""Output-contract mirroring and conservative completion decisions."""
from __future__ import annotations

import re


RESERVED = {"title", "description", "type", "required", "properties", "additionalproperties", "$schema", "definitions"}


def contract_fields(contract) -> list[dict]:
    if contract is None:
        return []
    if isinstance(contract, list):
        rows = []
        for item in contract:
            if isinstance(item, str):
                rows.append({"name": item, "required": True, "descriptor": {}})
            elif isinstance(item, dict):
                name = item.get("name", item.get("key", item.get("field", item.get("id"))))
                if name:
                    rows.append({"name": str(name), "required": item.get("required", True), "descriptor": item})
        return rows
    if not isinstance(contract, dict):
        return [{"name": "result", "required": True, "descriptor": {"type": "object"}}]
    if isinstance(contract.get("properties"), dict):
        required = set(contract.get("required", []))
        return [{"name": str(name), "required": name in required, "descriptor": descriptor}
                for name, descriptor in contract["properties"].items()]
    fields = contract.get("fields", contract.get("outputs"))
    if fields is not None and fields is not contract:
        return contract_fields(fields)
    if isinstance(contract.get("output_contract"), (dict, list)):
        return contract_fields(contract["output_contract"])
    rows = []
    for name, descriptor in contract.items():
        if str(name).lower() in RESERVED:
            continue
        if isinstance(descriptor, dict) and any(key in descriptor for key in ("fields", "properties", "outputs")) and not descriptor.get("type"):
            continue
        rows.append({"name": str(name), "required": descriptor.get("required", True) if isinstance(descriptor, dict) else True,
                     "descriptor": descriptor if isinstance(descriptor, dict) else {"description": str(descriptor)}})
    return rows


def _key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def semantic_value(name: str, descriptor: dict, result: dict) -> tuple[bool, object]:
    if name in result:
        return True, result[name]
    key, kind = _key(name), descriptor.get("type") if isinstance(descriptor, dict) else None
    artifact = result.get("artifact", {})
    if any(word in key for word in ("missinginformation", "missinginfo")):
        return True, result.get("missing_information", [])
    if "uncertaint" in key or "limitation" in key:
        return True, result.get("uncertainty", [])
    if "evidence" in key or "citation" in key or "sourcemap" in key:
        return True, result.get("evidence", [])
    if "verification" in key or "validation" in key or "qualitycheck" in key:
        return True, result.get("verification", [])
    if "changelog" in key or "changerecord" in key or "revisionhistory" in key:
        return True, result.get("change_log", [])
    if "diff" in key:
        return True, "diff.json"
    if "version" in key or "rollback" in key:
        return True, result.get("versions", [])
    if "outline" in key or "timing" in key or "duration" in key:
        return True, "outline.json"
    if "runlog" in key or "executionlog" in key or "reproducibility" in key or key == "log":
        return True, "run_log.json"
    if "datamap" in key:
        return True, "data_map.json"
    if "layoutmap" in key or "templatemap" in key:
        return True, "layout_map.json"
    if "templatereport" in key or "renderreport" in key:
        return True, result.get("render", {})
    if "notes" in key or "speaker" in key:
        return True, [{"slide": page["slide"], "page_id": page["id"], "notes": page.get("notes", "")}
                      for page in result.get("pages", [])]
    if "preview" in key or "png" in key:
        return True, artifact.get("preview") or artifact.get("previews", [])
    if "pdf" in key or "export" in key:
        return True, "deck.pdf" if "deck.pdf" in artifact.get("exports", []) else artifact.get("exports", [])
    if "pptx" in key or "editablepresentation" in key or "editabledeck" in key or key in {"deck", "presentation", "presentationfile"}:
        return True, artifact.get("editable_source", "deck.pptx")
    if "count" in key and ("slide" in key or "page" in key):
        return True, len(result.get("pages", []))
    if "pages" in key or "slides" in key or "pagestructure" in key:
        return True, result.get("pages", []) if kind == "array" else "pages.json"
    if "summary" in key or "abstract" in key or "narrative" in key or "storyline" in key or key == "overview":
        # A summary is assembled from the page claims that actually shipped, never written from memory.
        claims = [str(page.get("claim") or page.get("slots", {}).get("title", "")).strip()
                  for page in result.get("pages", [])]
        claims = [claim for claim in claims if claim]
        if claims:
            return True, claims if kind == "array" else " | ".join(claims)
    if "claim" in key or "takeaway" in key or "keymessage" in key:
        return True, [{"slide": page["slide"], "page_id": page["id"], "role": page.get("role"),
                       "claim": page.get("claim")} for page in result.get("pages", [])]
    if "role" in key or "narrativerole" in key:
        return True, [{"slide": page["slide"], "role": page.get("role")} for page in result.get("pages", [])]
    if "figure" in key or "chart" in key or "visual" in key:
        return True, "data_map.json"
    if "template" in key or "master" in key:
        return True, result.get("render", {}).get("template", {})
    if "font" in key:
        return True, result.get("render", {}).get("font", {})
    if "title" in key and result.get("pages"):
        return True, result["pages"][0].get("slots", {}).get("title", "")
    if "source" in key:
        return True, result.get("sources", [])
    if "status" in key:
        return True, result.get("case_status")
    if "caseid" in key:
        return True, result.get("case_id")
    return False, None


def mirror_contract(result: dict, contract, supplied: dict | None) -> list[dict]:
    supplied = supplied or {}
    missing = []
    for field in contract_fields(contract):
        name = field["name"]
        if name in supplied:
            result[name] = supplied[name]
            continue
        found, value = semantic_value(name, field["descriptor"], result)
        if found:
            result[name] = value
        else:
            entry = {"field": name, "reason": "No evidence-backed value was supplied for this declared output_contract field. Populate work/contract_values.json; do not invent content."}
            result[name] = {"missing_information": entry}
            missing.append(entry)
    return missing


def completion_status(parse_status: str, input_missing: list[dict], contract_missing: list[dict], checks: list[dict]) -> str:
    if parse_status == "failed":
        return "failed"
    if input_missing or contract_missing:
        return "blocked"
    critical_prefixes = ("evidence", "page_evidence", "number", "speaker_notes", "text_overflow", "editable_pptx",
                         "office_pdf_export", "pptx_preview_fidelity", "preview", "slide_count", "chart", "visual",
                         "layout_bounds", "layout_overlap", "layout_visual_overlap", "notes_embedding")
    failed = [check for check in checks if check.get("result") == "fail" and str(check.get("check", "")).startswith(critical_prefixes)]
    return "incomplete" if failed else "complete"


def public_sources(sources: list[dict]) -> list[dict]:
    rows = []
    for source in sources:
        row = {"file": source.get("file"), "kind": source.get("kind"), "sha256": source.get("sha256"), "role": source.get("role")}
        if source.get("pages"):
            row["pages"] = len(source["pages"])
        if source.get("slides"):
            row["slides"] = len(source["slides"])
        if source.get("rows") is not None:
            row["rows"] = len(source["rows"])
        rows.append(row)
    return rows
