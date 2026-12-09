"""Runtime dependency discovery, font selection, and dependency-light text metrics."""
from __future__ import annotations

import importlib.util
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys


MODULES = ("pptx", "PIL", "fitz", "pymupdf", "fontTools", "lxml", "yaml", "cairosvg", "matplotlib")
COMMANDS = ("libreoffice", "soffice", "pdftoppm", "pdftotext", "pdffonts", "fc-list", "tesseract")
CJK_PREFERENCES = ("msyh", "Microsoft YaHei", "simhei", "SimHei", "simsun", "Noto Sans CJK",
                   "NotoSansCJK", "Source Han Sans", "WenQuanYi", "PingFang", "Hiragino Sans GB")
LATIN_PREFERENCES = ("DejaVu Sans", "Liberation Sans", "Arial", "Helvetica", "Noto Sans", "Calibri")


def _font_roots() -> list[Path]:
    roots: list[Path] = []
    if os.name == "nt":
        for candidate in (os.environ.get("WINDIR"), os.environ.get("SystemRoot"), r"C:\Windows"):
            if candidate:
                path = Path(candidate) / "Fonts"
                if path.is_dir():
                    roots.append(path)
                    break
    else:
        roots.extend([Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
                      Path.home() / ".local" / "share" / "fonts"])
    return [root for root in roots if root.is_dir()]


def _family_from_file(path: Path) -> str:
    try:
        from fontTools.ttLib import TTFont  # type: ignore
        font = TTFont(str(path), lazy=True, fontNumber=0)
        for record in font["name"].names:
            if record.nameID == 1:
                return record.toUnicode().strip() or path.stem
    except Exception:
        pass
    return _display_name(path.stem)


def discover_fonts() -> list[dict]:
    fonts: list[dict] = []
    seen: set[str] = set()

    def add(path: str, family: str = "") -> None:
        if not path:
            return
        key = str(path).lower()
        if key not in seen and Path(path).is_file():
            seen.add(key)
            fonts.append({"path": str(path), "family": (family or "").strip() or _family_from_file(Path(path))})

    executable = shutil.which("fc-list")
    if executable:
        try:
            completed = subprocess.run([executable, ":", "file", "family"], capture_output=True, text=True, timeout=20)
            for line in completed.stdout.splitlines():
                if ":" in line:
                    path, family = line.split(":", 1)
                    add(path.strip(), family.strip().split(",")[0])
        except Exception:
            pass
    preferred = (*CJK_PREFERENCES, *LATIN_PREFERENCES)
    for root in _font_roots():
        for pattern in ("*.ttf", "*.ttc", "*.otf"):
            for path in sorted(root.rglob(pattern)):
                token = path.name.lower()
                if any(item.lower() in token for item in preferred) or len(fonts) < 120:
                    add(str(path))
    return fonts


def _display_name(stem: str) -> str:
    """Best-effort family name when fontTools is unavailable in the runtime."""
    known = {"msyh": "Microsoft YaHei", "msyhbd": "Microsoft YaHei", "msyhl": "Microsoft YaHei Light",
             "simhei": "SimHei", "simsun": "SimSun", "simkai": "SimKai", "simfang": "SimFang",
             "arial": "Arial", "arialuni": "Arial Unicode MS", "calibri": "Calibri",
             "times": "Times New Roman", "georgia": "Georgia", "verdana": "Verdana",
             "tahoma": "Tahoma", "cour": "Courier New", "dejavu": "DejaVu Sans",
             "liberation": "Liberation Sans", "noto": "Noto Sans"}
    token = stem.lower().split("-")[0].split("regular")[0].strip()
    for key, value in known.items():
        if token.startswith(key):
            return value
    return stem.replace("_", " ").strip().title() or "Sans Serif"


CJK_FAMILIES = ("msyh", "yahei", "simhei", "simsun", "simkai", "simfang", "cjk", "sourcehansans",
                "source han", "notoserifcjk", "notosanscjk", "pingfang", "hiragino", "wenquanyi", "wqy",
                "droidsansfallback", "songti", "heiti", "kaiti", "fangsong", "mingliu", "msjhenghei")


def has_cjk(path: str | None) -> bool:
    if not path:
        return False
    try:
        from fontTools.ttLib import TTFont  # type: ignore
        font = TTFont(path, lazy=True, fontNumber=0)
        cmap = font.getBestCmap() or {}
        return any(code in cmap for code in (0x4E2D, 0x6587, 0x8F93))
    except Exception:
        # fontTools may be absent; a known CJK family name is still a reliable signal.
        identity = Path(path).name.lower()
        return any(token in identity for token in CJK_FAMILIES)


def choose_font(language: str = "en", requested: str | None = None) -> dict:
    fonts = discover_fonts()
    lowered = (requested or "").lower()
    if requested:
        for font in fonts:
            if lowered in (font["family"] + " " + Path(font["path"]).name).lower():
                return {**font, "substituted": False, "reason": f"Requested font '{requested}' found in runtime."}
    ordered = (CJK_PREFERENCES, LATIN_PREFERENCES) if language == "zh" else (LATIN_PREFERENCES, CJK_PREFERENCES)
    for preference_group in ordered:
        for preference in preference_group:
            for font in fonts:
                identity = (font["family"] + " " + Path(font["path"]).name).lower()
                if preference.lower() in identity:
                    if language == "zh" and not has_cjk(font["path"]):
                        continue
                    return {**font,
                            "substituted": bool(requested),
                            "reason": (f"'{requested}' was unavailable; selected the runtime font "
                                       f"'{font['family']}' for compatible metrics.") if requested
                            else f"Runtime font '{font['family']}' selected."}
    for font in fonts:
        if language != "zh" or has_cjk(font["path"]):
            return {**font, "substituted": True,
                    "reason": "No preferred family was installed; an available runtime font was used."}
    return {"path": None, "family": "DejaVu Sans", "substituted": True,
            "reason": "No font file could be discovered; renderer defaults remain unverified."}


class FontMetrics:
    """Advance-width measurement using PIL if present, otherwise fontTools only."""

    def __init__(self, path: str | None, size_pt: float):
        self.path, self.size_pt = path, float(size_pt)
        self.size_px = size_pt * 96 / 72
        self.truetype, self.tt = None, None
        self.cmap, self.hmtx = {}, {}
        self.upem, self.line_pt = 1000, None
        if not path:
            return
        try:
            from PIL import ImageFont  # type: ignore
            self.truetype = ImageFont.truetype(path, int(round(self.size_px)))
            return
        except Exception:
            self.truetype = None
        try:
            from fontTools.ttLib import TTFont  # type: ignore
            candidate = TTFont(path, lazy=True, fontNumber=0)
            self.cmap = candidate.getBestCmap() or {}
            self.upem = candidate["head"].unitsPerEm or 1000
            self.hmtx = candidate["hmtx"]
            self.line_pt = (candidate["hhea"].ascent + abs(candidate["hhea"].descent)) / self.upem * self.size_pt
            self.tt = candidate
        except Exception:
            self.tt = None

    def width(self, text: str) -> float:
        """Width in points at this font size (consistent across backends)."""
        if not text:
            return 0.0
        if self.truetype is not None:
            try:
                return float(self.truetype.getlength(text)) * 72 / 96
            except Exception:
                pass
        if self.tt is not None:
            total = 0.0
            for character in text:
                name = self.cmap.get(ord(character)) or ".notdef"
                advance = self.hmtx[name][0] if name in self.hmtx else self.upem // 2
                total += advance / self.upem * self.size_pt
            return total
        wide = sum(1 for character in text if "\u1100" <= character <= "\uFF60" or "\uFFE0" <= character <= "\uFFE6")
        return (len(text) * 0.62 + wide * 0.38) * self.size_pt

    def line_height(self) -> float:
        if self.line_pt:
            return self.line_pt
        if self.truetype is not None:
            try:
                ascent, descent = self.truetype.getmetrics()
                return (ascent + descent) * 72 / 96
            except Exception:
                pass
        return self.size_pt * 1.25


def measure(text: str, font_path: str | None, size_pt: float) -> float:
    return FontMetrics(font_path, size_pt).width(text)


def probe() -> dict:
    modules = {}
    for name in MODULES:
        entry = {"available": importlib.util.find_spec(name) is not None}
        if entry["available"]:
            try:
                module = __import__(name)
                entry["version"] = str(getattr(module, "__version__", "unknown"))
            except Exception as error:
                entry["import_error"] = str(error)
        modules[name] = entry
    return {"python": sys.version, "platform": platform.platform(), "modules": modules,
            "commands": {name: shutil.which(name) for name in COMMANDS},
            "font_roots": [str(root) for root in _font_roots()],
            "selected_fonts": discover_fonts()[:80]}
