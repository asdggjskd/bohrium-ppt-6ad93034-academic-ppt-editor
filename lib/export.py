"""PPTX export, real page rendering, and honestly labelled page-source fallback previews."""
from __future__ import annotations

import base64
import html
import os
from pathlib import Path
import shutil
import subprocess
import time

from .fonts import FontMetrics, choose_font

CHART_COLORS = ("#235789", "#C56A1A", "#4B7F52", "#7A4E86", "#8C2F39")


def _log(path: Path, message: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "a", encoding="utf-8", newline="\n") as handle:
        handle.write(time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()) + " " + message.rstrip() + "\n")


def _png_dimensions(path: Path) -> tuple[int, int]:
    data = path.read_bytes()[:32]
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
    return 0, 0


def _png_checks(paths: list[Path]) -> list[dict]:
    checks = []
    try:
        import pymupdf  # type: ignore
    except Exception:
        pymupdf = None
    for path in paths:
        detail = {"bytes": path.stat().st_size if path.is_file() else 0}
        if not path.is_file() or path.stat().st_size < 1024:
            checks.append({"check": f"preview:{path.name}", "result": "fail",
                           "detail": {**detail, "reason": "Preview is missing or below 1 KB."}})
            continue
        width, height = _png_dimensions(path)
        detail["size"] = [width, height]
        if pymupdf is not None:
            try:
                pixmap = pymupdf.Pixmap(str(path))
                samples = pixmap.samples
                # Subsample for a bounded, deterministic non-blank test on the luminance proxy.
                stride = max(1, len(samples) // 200000)
                values = samples[::stride]
                spread = (max(values) - min(values)) if values else 0
                detail["sampled_value_range"] = int(spread)
                nonblank = spread > 8 and width > 0 and height > 0
                checks.append({"check": f"preview:{path.name}", "result": "pass" if nonblank else "fail", "detail": detail})
                continue
            except Exception as error:
                detail["pixel_check_error"] = str(error)
        checks.append({"check": f"preview:{path.name}", "result": "pass" if width and height else "fail",
                       "detail": {**detail, "note": "PNG container validated; pixel-variance check unavailable."}})
    return checks


def _render_pdf(pdf_path: Path, pages_dir: Path) -> list[Path]:
    pages_dir.mkdir(parents=True, exist_ok=True)
    executable = shutil.which("pdftoppm")
    if executable:
        prefix = pages_dir / "page"
        completed = subprocess.run([executable, "-r", "110", "-png", str(pdf_path), str(prefix)],
                                   capture_output=True, timeout=240)
        if completed.returncode == 0:
            generated = sorted(pages_dir.glob("page-*.png"), key=lambda path: int(path.stem.split("-")[-1]))
            renamed = []
            for index, path in enumerate(generated, 1):
                target = pages_dir / f"page-{index:02d}.png"
                if path != target:
                    os.replace(path, target)
                renamed.append(target)
            if renamed:
                return renamed
    import pymupdf  # type: ignore
    output = []
    with pymupdf.open(pdf_path) as document:
        for index, page in enumerate(document, 1):
            target = pages_dir / f"page-{index:02d}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(target)
            output.append(target)
    return output


def _wrap(text: str, metrics: FontMetrics, width_pt: float) -> list[str]:
    words = list(text) if any("\u3400" <= char <= "\u9fff" for char in text) else text.split()
    separator = "" if any("\u3400" <= char <= "\u9fff" for char in text) else " "
    lines, current = [], ""
    for word in words:
        trial = current + (separator if current else "") + word
        if current and metrics.width(trial) > width_pt:
            lines.append(current)
            current = word
        else:
            current = trial
    if current:
        lines.append(current)
    return lines or [""]


def _image_data_uri(path: str | Path) -> str | None:
    candidate = Path(path)
    if not candidate.is_file():
        return None
    suffix = candidate.suffix.lower()
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif"}.get(suffix)
    if not mime:
        return None
    return f"data:{mime};base64," + base64.b64encode(candidate.read_bytes()).decode("ascii")


def _chart_svg(visual: dict, x: float, y: float, w: float, h: float, unit: float) -> list[str]:
    """Draw the declared values only; this is the same data used by the editable PPTX chart."""
    categories = [str(item) for item in visual.get("categories", [])]
    series = visual.get("series", [])
    values = [float(value) for item in series for value in item.get("values", [])]
    if not categories or not values:
        return []
    kind = str(visual.get("chart", visual.get("chart_type", "column"))).lower()
    maximum, minimum = max(max(values), 0.0), min(min(values), 0.0)
    span = (maximum - minimum) or (abs(maximum) or 1.0)
    # Title and caption are both drawn, and each reserves its own row above the plot area.
    headers = [str(visual.get("title") or ""), str(visual.get("caption") or "")]
    headers = [line for line in headers if line]
    parts = []
    for row, line in enumerate(headers):
        parts.append(f'<text x="{x:.1f}" y="{y + (0.2 + 0.2 * row) * unit:.1f}" font-size="{0.14 * unit:.1f}" '
                     f'fill="#17233C">{html.escape(line)[:160]}</text>')
    left = x + 0.25 * unit
    top = y + (0.35 + 0.22 * len(headers)) * unit
    plot_w = max(unit, w - 0.5 * unit)
    plot_h = max(unit * 0.7, h - (0.75 + 0.22 * len(headers)) * unit)
    parts.append(f'<line x1="{left:.1f}" y1="{top + plot_h:.1f}" x2="{left + plot_w:.1f}" y2="{top + plot_h:.1f}" '
                 f'stroke="#9AA7B5" stroke-width="1"/>')
    label_size = 0.115 * unit
    for series_index, item in enumerate(series):
        color = CHART_COLORS[series_index % len(CHART_COLORS)]
        points = []
        for index, value in enumerate(item.get("values", [])):
            ratio = (float(value) - minimum) / span
            if kind == "line":
                px = left + plot_w * (index + 0.5) / len(categories)
                py = top + plot_h * (1 - ratio)
                points.append((px, py))
                parts.append(f'<circle cx="{px:.1f}" cy="{py:.1f}" r="{0.045 * unit:.1f}" fill="{color}"/>')
                parts.append(f'<text x="{px - 0.28 * unit:.1f}" y="{py - 0.09 * unit:.1f}" font-size="{label_size:.1f}" fill="#26354A">{html.escape(str(value))}</text>')
            else:
                lanes = max(1, len(series))
                if kind == "bar":
                    lane = plot_h / len(categories)
                    bar_w = max(unit * 0.02, plot_w * ratio)
                    bx, by = left, top + lane * index + lane * series_index / lanes + lane * 0.12
                    bw, bh = bar_w, lane / lanes * 0.7
                    tx, ty = bx + bw + 0.06 * unit, by + bh * 0.8
                else:
                    lane = plot_w / len(categories)
                    bar_h = max(unit * 0.02, plot_h * ratio)
                    bx = left + lane * index + lane * series_index / lanes + lane * 0.12
                    by = top + plot_h - bar_h
                    bw, bh = lane / lanes * 0.7, bar_h
                    tx, ty = bx, by - 0.07 * unit
                parts.append(f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bh:.1f}" fill="{color}"/>')
                parts.append(f'<text x="{tx:.1f}" y="{ty:.1f}" font-size="{label_size:.1f}" fill="#26354A">{html.escape(str(value))}</text>')
        if len(points) > 1:
            polyline = " ".join(f"{px:.1f},{py:.1f}" for px, py in points)
            parts.append(f'<polyline points="{polyline}" fill="none" stroke="{color}" stroke-width="2"/>')
    for index, category in enumerate(categories):
        if kind == "bar":
            parts.append(f'<text x="{x:.1f}" y="{top + plot_h * index / len(categories) + 0.18 * unit:.1f}" font-size="{label_size:.1f}" fill="#26354A">{html.escape(category)}</text>')
        else:
            cx = left + plot_w * (index + 0.5) / len(categories)
            parts.append(f'<text x="{cx - 0.3 * unit:.1f}" y="{top + plot_h + 0.2 * unit:.1f}" font-size="{label_size:.1f}" fill="#26354A">{html.escape(category)}</text>')
    return parts


def _visual_svg(visual: dict, unit: float, family: str) -> list[str]:
    box = visual.get("fitted_box_in") or [0, 0, 0, 0]
    x, y, w, h = (float(value) * unit for value in box)
    parts = []
    if not visual.get("rendered"):
        parts.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="none" stroke="#B42318" stroke-dasharray="6 4"/>')
        parts.append(f'<text x="{x:.1f}" y="{y + 0.25 * unit:.1f}" font-size="{0.14 * unit:.1f}" fill="#B42318">Visual not rendered: {html.escape(str(visual.get("reason", ""))[:110])}</text>')
        return parts
    uri = _image_data_uri(visual["asset_path"]) if visual.get("asset_path") else None
    if uri:
        # Contain-fit is applied by preserveAspectRatio so source figures are never distorted.
        parts.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="#F5F7FA" stroke="#D4DBE3"/>')
        parts.append(f'<image x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" preserveAspectRatio="xMidYMid meet" href="{uri}"/>')
    definition = visual.get("definition") or {}
    if visual.get("type") == "chart" and definition:
        parts.extend(_chart_svg(definition, x, y, w, h, unit))
    elif visual.get("type") == "table" and definition:
        columns = [str(item) for item in definition.get("columns", [])]
        rows = definition.get("rows", [])
        if columns:
            cell_w = w / len(columns)
            cell_h = min(0.4 * unit, h / max(1, len(rows) + 1))
            for row_index, row in enumerate([dict(zip(columns, columns))] + rows):
                for column_index, column in enumerate(columns):
                    value = column if row_index == 0 else (row.get(column, "") if isinstance(row, dict) else row[column_index])
                    parts.append(f'<rect x="{x + cell_w * column_index:.1f}" y="{y + cell_h * row_index:.1f}" width="{cell_w:.1f}" height="{cell_h:.1f}" fill="{"#E7EDF5" if row_index == 0 else "#FFFFFF"}" stroke="#C7D1DC"/>')
                    parts.append(f'<text x="{x + cell_w * column_index + 0.05 * unit:.1f}" y="{y + cell_h * row_index + cell_h * 0.7:.1f}" font-size="{0.13 * unit:.1f}" fill="#26354A">{html.escape(str(value))[:60]}</text>')
    if definition.get("caption") and visual.get("type") != "chart":
        parts.append(f'<text x="{x:.1f}" y="{y + h + 0.22 * unit:.1f}" font-size="{0.13 * unit:.1f}" fill="#5D6B7A">{html.escape(str(definition["caption"]))[:150]}</text>')
    elif uri and visual.get("caption"):
        parts.append(f'<text x="{x:.1f}" y="{y + h + 0.22 * unit:.1f}" font-size="{0.13 * unit:.1f}" fill="#5D6B7A">{html.escape(str(visual["caption"]))[:150]}</text>')
    return parts


def _page_svg(page: dict, width: int, height: int, font_info: dict, label: str,
              visuals: list[dict] | None = None, unit: float = 96.0,
              binding: dict | None = None) -> str:
    """Reproduce the rendered geometry: placeholder rectangles and the fitted font size."""
    family = html.escape(font_info.get("family") or "sans-serif")
    binding = binding or {}
    pt = unit / 72.0
    title_box = binding.get("title_box_in") or [0.55, 0.3, (width - 110) / unit, 0.9]
    body_box = binding.get("body_box_in") or [0.7, 1.35, (width - 190) / unit, (height - 240) / unit]
    title_pt = float(binding.get("title_font_size_pt") or 30)
    body_pt = float(binding.get("body_font_size_pt") or 20)
    title_metrics = FontMetrics(font_info.get("path"), title_pt)
    body_metrics = FontMetrics(font_info.get("path"), body_pt)
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
             f'<rect id="background" width="{width}" height="{height}" fill="#FFFFFF"/>',
             f'<rect id="accent" width="{width}" height="12" fill="#235789"/>',
             f'<g id="title" fill="#17233C">']
    x, y = title_box[0] * unit, title_box[1] * unit + title_pt * pt
    for line in _wrap(str(page.get("slots", {}).get("title", "")), title_metrics, title_box[2] * 72 - 4)[:3]:
        parts.append(f'<text x="{x:.1f}" y="{y:.1f}" font-family="{family}" font-size="{title_pt * pt:.1f}">{html.escape(line)}</text>')
        y += title_pt * pt * 1.2
    parts.append('</g><g id="body" fill="#26354A">')
    body = page.get("slots", {}).get("body", [])
    if isinstance(body, str):
        body = [body]
    bottom = (body_box[1] + body_box[3]) * unit
    y = body_box[1] * unit + body_pt * pt
    line_height = body_pt * pt * 1.35
    for item in body:
        # Metrics are in points, so the wrap width must be converted from inches, not pixels.
        for line in _wrap(str(item), body_metrics, body_box[2] * 72 - 8):
            if y > bottom:
                break
            parts.append(f'<text x="{body_box[0] * unit:.1f}" y="{y:.1f}" font-family="{family}" font-size="{body_pt * pt:.1f}">{html.escape(line)}</text>')
            y += line_height
        y += line_height * 0.5
        if y > bottom:
            break
    parts.append('</g>')
    for visual in visuals or []:
        parts.extend(_visual_svg(visual, unit, family))
    parts.append(f'<text id="preview-provenance" x="75" y="{height - 40}" font-family="{family}" font-size="16" fill="#8A4B00">{html.escape(label)}</text>')
    parts.append('</svg>')
    return "".join(parts)


def _fallback_previews(pages_doc: dict, out: Path, work: Path, canvas: tuple[float, float],
                       bindings: list[dict] | None = None) -> tuple[list[Path], Path | None, list[dict]]:
    """Render the page source itself to PDF/PNG; this is not a PPTX-fidelity check."""
    checks = []
    try:
        import pymupdf  # type: ignore
    except Exception as error:
        return [], None, [{"check": "fallback_preview", "result": "fail",
                           "detail": f"Neither Office rendering nor MuPDF preview is available: {error}"}]
    pages_dir = out / "pages"
    assets = work / "preview-svg"
    pages_dir.mkdir(parents=True, exist_ok=True)
    assets.mkdir(parents=True, exist_ok=True)
    font_info = choose_font(pages_doc.get("meta", {}).get("language", "en"))
    label = ("Fallback preview from the page source and source-bound figures (MuPDF, not a PPTX export); "
             "PPTX layout fidelity unverified.")
    width = 1280
    height = max(720, int(round(width * canvas[1] / canvas[0])))
    combined = pymupdf.open()
    paths = []
    unit = width / max(canvas[0], 1.0)
    by_page = {binding.get("page_id"): binding for binding in (bindings or [])}
    for index, page in enumerate(pages_doc.get("pages", []), 1):
        binding = by_page.get(page.get("id"), {})
        visuals = binding.get("visuals", [])
        svg = _page_svg(page, width, height, font_info, label, visuals=visuals, unit=unit, binding=binding)
        svg_path = assets / f"page-{index:02d}.svg"
        svg_path.write_text(svg, encoding="utf-8")
        source = pymupdf.open(stream=svg.encode("utf-8"), filetype="svg")
        pdf = pymupdf.open("pdf", source.convert_to_pdf())
        combined.insert_pdf(pdf)
        target = pages_dir / f"page-{index:02d}.png"
        pdf[0].get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25), alpha=False).save(target)
        paths.append(target)
    pdf_path = out / "deck.pdf"
    if paths:
        combined.save(pdf_path)
    checks.append({"check": "fallback_preview", "result": "pass" if paths else "fail",
                   "detail": f"SVG/MuPDF previews of the page source at {width}x{height}px; the deck itself was not rendered."})
    return paths, pdf_path if paths else None, checks


def export_deck(pptx_path: str | Path, pages_doc: dict, out_dir: str | Path, work_dir: str | Path,
                canvas: tuple[float, float] = (13.333, 7.5), bindings: list[dict] | None = None) -> tuple[dict, list[dict]]:
    out, work = Path(out_dir), Path(work_dir)
    pptx_path = Path(pptx_path)
    log_path = out / "run.log"
    checks: list[dict] = []
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    pdf_path, previews, renderer = None, [], "unavailable"
    if executable:
        profile = work / "libreoffice-profile"
        profile.mkdir(parents=True, exist_ok=True)
        command = [executable, "--headless", f"-env:UserInstallation={profile.resolve().as_uri()}",
                   "--convert-to", "pdf", "--outdir", str(out), str(pptx_path)]
        try:
            completed = subprocess.run(command, capture_output=True, text=True, timeout=240)
            _log(log_path, "LibreOffice stdout: " + completed.stdout)
            _log(log_path, "LibreOffice stderr: " + completed.stderr)
            candidate = out / (pptx_path.stem + ".pdf")
            if completed.returncode == 0 and candidate.is_file() and candidate.stat().st_size > 1000:
                pdf_path, renderer = candidate, "libreoffice+pdftoppm"
                previews = _render_pdf(candidate, out / "pages")
                checks.append({"check": "office_pdf_export", "result": "pass", "detail": candidate.name})
            else:
                checks.append({"check": "office_pdf_export", "result": "fail",
                               "detail": f"LibreOffice returned {completed.returncode}; PDF unavailable."})
        except Exception as error:
            checks.append({"check": "office_pdf_export", "result": "fail", "detail": str(error)})
            _log(log_path, "LibreOffice failure: " + str(error))
    else:
        checks.append({"check": "office_pdf_export", "result": "fail",
                       "detail": "LibreOffice/soffice unavailable; PPTX-to-PDF fidelity is unverified."})
    if not previews:
        previews, pdf_path, fallback_checks = _fallback_previews(pages_doc, out, work, canvas, bindings)
        checks.extend(fallback_checks)
        renderer = "pages-json-mupdf-fallback"
        checks.append({"check": "pptx_preview_fidelity", "result": "fail",
                       "detail": "Fallback images render pages.json, not the PPTX; export consistency remains unchecked."})
    else:
        checks.append({"check": "pptx_preview_fidelity", "result": "pass", "detail": "PNG pages rendered from the exported PDF."})
    checks.extend(_png_checks(previews))
    font_rows: list[str] = []
    if pdf_path and pdf_path.is_file():
        pdffonts = shutil.which("pdffonts")
        if pdffonts:
            completed = subprocess.run([pdffonts, str(pdf_path)], capture_output=True, text=True, timeout=30)
            font_rows = completed.stdout.splitlines()
            _log(log_path, "pdffonts:\n" + completed.stdout)
        else:
            try:
                import pymupdf  # type: ignore
                with pymupdf.open(pdf_path) as document:
                    font_rows = sorted({font[3] for page in document for font in page.get_fonts()})
            except Exception:
                pass
    artifact = {"renderer": renderer, "pdf": pdf_path.name if pdf_path and pdf_path.is_file() else None,
                "preview_dir": "pages", "previews": [str(path.relative_to(out)) for path in previews],
                "pdf_fonts": font_rows}
    return artifact, checks
