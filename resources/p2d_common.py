#!/usr/bin/env python3
"""Shared, deterministic helpers for the paper-to-deck Skill.

Only stdlib plus python-pptx/PyMuPDF/Pillow where explicitly imported by callers.
No network access and no case-specific data are embedded here.
"""
from __future__ import annotations

import hashlib
import json
import math
import re
import unicodedata
from pathlib import Path

PDF_EXT = {".pdf"}
PPT_EXT = {".pptx", ".pptm", ".potx", ".potm", ".ppt", ".pot"}
TEXT_EXT = {".txt", ".md", ".markdown"}
DOC_EXT = {".docx"}

NUMBER = r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?"
UNIT = (
    r"(?:%|‰|ppm|ppb|-?fold|times|°[CFK]|"
    r"(?!(?:in|of|from|to|and|or|than|with|without|was|were|is|are|at|on|for|by|as|into|across|"
    r"between|lower|higher|more|less|compared|via|per|the|a|an|we|our|this|that|"
    r"introduction|background|methods?|methodology|results?|findings|discussion|conclusions?|"
    r"limitations?|figure|fig\.?|table|section|chapter|appendix|page|pages)\b)"
    r"[A-Za-zµμΩ°][A-Za-z0-9µμΩ°·*+\-]{0,24}"
    r"(?:\s*(?:/|\^)\s*[-+]?(?:\d+|[A-Za-z][A-Za-z0-9]*))?)"
)
MEASURE_RE = re.compile(r"(?<![\w.])(" + NUMBER + r"\s*" + UNIT + r")(?![\w])")
NUMBER_RE = re.compile(r"(?<![\w.])(" + NUMBER + r")(?![\w.])")
CAPTION_RE = re.compile(
    r"^\s*(?:fig(?:ure)?\.?|table|图|表|scheme|algorithm|box|plate)\s*"
    r"(?:[A-Za-z]?[0-9]+[A-Za-z]?(?:[.\-–][0-9A-Za-z]+)*|[IVXLC]+)\b",
    re.I,
)
SECTION_RE = re.compile(
    r"^\s*(?:\d+(?:\.\d+)*\.?\s+)?(?:abstract|summary|introduction|background|related work|"
    r"methods?|methodology|materials? and methods?|experimental|results?|findings|discussion|"
    r"conclusions?|limitations?|future work|references|appendix|"
    r"摘要|引言|绪论|背景|相关工作|方法|材料与方法|实验|结果|讨论|结论|局限|展望|参考文献|附录)\s*[:：]?\s*$",
    re.I,
)


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def dump_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha256_bytes(raw):
    return hashlib.sha256(raw).hexdigest()


def sha256(path):
    return sha256_bytes(Path(path).read_bytes())


def norm(text):
    text = unicodedata.normalize("NFKC", str(text or ""))
    text = text.replace("\u00ad", "").replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    return re.sub(r"\s+", " ", text).strip()


def compact(text):
    return re.sub(r"\s+", "", norm(text)).lower()


def clean_space(text):
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    return re.sub(r"(\d),\s+(\d{3})", r"\1,\2", text)


def truncate(text, limit, ellipsis="…"):
    text = clean_space(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    boundary = max(cut.rfind("; "), cut.rfind(", "), cut.rfind("。"), cut.rfind("；"), cut.rfind("，"), cut.rfind(" "))
    if boundary < limit * 0.55:
        boundary = limit - 1
    return cut[:boundary].rstrip(" ,;，；。") + ellipsis


def unique_preserve(items):
    seen, out = set(), []
    for item in items:
        key = compact(item)
        if key and key not in seen:
            seen.add(key)
            out.append(item)
    return out


def walk_strings(value):
    if isinstance(value, dict):
        for v in value.values():
            yield from walk_strings(v)
    elif isinstance(value, list):
        for v in value:
            yield from walk_strings(v)
    elif isinstance(value, str):
        yield value


def deep_find_values(obj, keys, path=""):
    """Return (path, value) for every scalar whose normalized key is in keys."""
    keys = {re.sub(r"[^a-z0-9]+", "_", k.lower()).strip("_") for k in keys}
    hits = []

    def walk(node, current):
        if isinstance(node, dict):
            for k, v in node.items():
                p = f"{current}.{k}" if current else str(k)
                nk = re.sub(r"[^a-z0-9]+", "_", str(k).lower()).strip("_")
                if nk in keys and not isinstance(v, (dict, list)):
                    hits.append((p, v))
                walk(v, p)
        elif isinstance(node, list):
            for i, v in enumerate(node):
                walk(v, f"{current}[{i}]")

    walk(obj, path)
    return hits


def first_deep_value(obj, keys, default=None):
    for _, value in deep_find_values(obj, keys):
        if value not in (None, ""):
            return value
    return default


def first_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"(\d+(?:\.\d+)?)", str(value or ""))
    return float(match.group(1)) if match else None


def resolve_path(raw, bases):
    raw = str(raw or "").strip().strip('"\'')
    if not raw:
        return None
    p = Path(raw)
    choices = [p] if p.is_absolute() else [Path(b) / p for b in bases]
    for candidate in choices:
        try:
            if candidate.is_file():
                return candidate.resolve()
        except OSError:
            pass
    return None


def numeric_tokens(text):
    measures, spans = [], []
    for match in MEASURE_RE.finditer(str(text or "")):
        measures.append(norm(match.group(1)))
        spans.append(match.span(1))
    numbers = []
    for match in NUMBER_RE.finditer(str(text or "")):
        if not any(a <= match.start(1) and match.end(1) <= b for a, b in spans):
            numbers.append(match.group(1))
    return measures + numbers


def is_number_token(token):
    return bool(re.fullmatch(NUMBER, str(token).strip()))


def contains_token(haystack, token):
    """Whitespace/NFKC tolerant containment; unit tokens also accept no-space form."""
    h, t = compact(haystack), compact(token)
    if t and t in h:
        return True
    # "80 ms" vs "80ms": compact already handles it.  Comma thousands likewise.
    return False


def coefficient_after_percent(old, new):
    return (float(new) - float(old)) / float(old) * 100.0 if float(old) else None


def parse_case_constraints(case, task_text, input_root):
    """Extract audience/language/time/count/template roles without inventing values."""
    text = str(task_text or "")
    case = case if isinstance(case, dict) else {}
    exact = None
    maximum = None
    # Prefer explicit case keys.
    for _, value in deep_find_values(case, {
        "target_slide_count", "total_slides", "exact_slide_count", "slide_count",
        "slides_count", "num_slides", "number_of_slides", "target_pages", "fixed_slides"}):
        n = first_number(value)
        if n and n >= 1:
            exact = int(round(n))
            break
    if exact is None:
        for _, value in deep_find_values(case, {
                "max_slides", "max_slide_count", "slide_limit", "slide_count_max",
                "max_pages", "page_limit", "max_page_count"}):
            n = first_number(value)
            if n and n >= 1:
                maximum = int(round(n))
                break
    # Task text: explicit exact forms first.
    if exact is None:
        patterns = [
            r"(?i)(?:exactly|precisely|fixed(?:\s+at)?|total\s+of|at\s+least)\s*(\d+)\s*(?:slides?|pages?)",
            r"(?:固定(?:为)?|恰好|正好|总共?|共|准确(?:地)?)\s*(\d+)\s*(?:页|张|页幻灯片)",
            r"(\d+)\s*(?:页|张)(?:的)?(?:定稿|成品|汇报)?(?:幻灯片)?(?:，|,)?\s*(?:固定|必须|不多不少)",
            r"(?i)(?:create|make|prepare|build|deliver|produce|generate|design)\s+(?:a|an|the)?\s*(?:[\w-]+\s+){0,3}?(\d+)[\s-]*(?:slides?|pages?)",
            r"(?i)(\d+)[\s-]*(?:slides?|pages?)\s+(?:deck|presentation|ppt|talk)",
            r"(\d+)\s*页(?:的)?\s*(?:PPT|幻灯片|汇报|演示)",
        ]
        for pat in patterns:
            m = re.search(pat, text, re.I)
            if m:
                exact = int(m.group(1))
                break
    if exact is None:
        range_match = re.search(
            r"(?i)(\d+)\s*(?:[-–—~～至到]|to)\s*(\d+)\s*(?:slides?|pages?|页|张)", text)
        if range_match:
            maximum = int(range_match.group(2))
    if maximum is None:
        patterns = [
            r"(?i)(?:no\s+more\s+than|at\s+most|up\s+to|maximum(?:\s+of)?|max(?:imum)?\s*[:=]?)\s*(\d+)\s*(?:slides?|pages?)",
            r"(?:最多|不超过|至多|上限(?:为)?)\s*(\d+)\s*(?:页|张)",
            r"(\d+)\s*(?:页|张)(?:以内|以下)",
        ]
        for pat in patterns:
            m = re.search(pat, text, re.I)
            if m:
                maximum = int(m.group(1))
                break
    slide_count_kind = "exact" if exact is not None else ("max" if maximum is not None else "default")
    target_count = exact if exact is not None else (maximum if maximum is not None else 12)
    if target_count < 1:
        target_count = 1

    duration = None
    for _, value in deep_find_values(case, {
            "duration_minutes", "time_minutes", "talk_minutes", "duration_min", "time_limit_minutes",
            "length_minutes", "talk_length_minutes"}):
        n = first_number(value)
        if n and n > 0:
            duration = n
            break
    if duration is None:
        for pat in (
                r"(?i)(\d+(?:\.\d+)?)\s*(?:-|–|—|to)?\s*(?:minutes?|mins?\.?)(?:\s+(?:talk|presentation|slot))?",
                r"(\d+(?:\.\d+)?)\s*分钟"):
            m = re.search(pat, text)
            if m:
                duration = float(m.group(1))
                break
    if duration is None:
        for _, value in deep_find_values(case, {"duration", "time_limit", "talk_time", "time"}):
            n = first_number(value)
            if n and n > 0:
                duration = n
                break

    language = None
    for _, value in deep_find_values(case, {"language", "talk_language", "locale", "output_language"}):
        raw = str(value).strip().lower()
        if raw:
            if raw.startswith("zh") or "中文" in raw or "chinese" in raw or raw in {"cn", "cmn"}:
                language = "zh"
            elif raw.startswith("en") or "english" in raw or "英文" in raw:
                language = "en"
            break
    if language is None:
        cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
        latin = len(re.findall(r"[A-Za-z]", text))
        language = "zh" if cjk > max(20, latin * 0.15) else "en"

    audience = None
    for _, value in deep_find_values(case, {
            "audience", "target_audience", "occasion", "talk_type", "presentation_type", "venue_type"}):
        if isinstance(value, str) and value.strip():
            audience = value.strip()
            break
    if audience is None:
        audience = "学术汇报听众 / academic seminar audience" if language == "zh" else "academic seminar audience"

    title_min, body_min = 26.0, 18.0
    for _, value in deep_find_values(case, {"title_min_pt", "min_title_pt", "title_font_min_pt"}):
        n = first_number(value)
        if n:
            title_min = n
    for _, value in deep_find_values(case, {"body_min_pt", "min_body_pt", "body_font_min_pt", "min_font_pt"}):
        n = first_number(value)
        if n:
            body_min = n

    # Discover referenced files.
    bases = [Path(input_root).resolve(), Path(input_root).resolve().parent, Path.cwd().resolve()]
    found = {ext: [] for ext in ("pdf", "pptx", "potx", "docx", "text")}
    for raw in walk_strings(case):
        p = resolve_path(raw, bases)
        if not p:
            continue
        suffix = p.suffix.lower()
        if suffix in PDF_EXT:
            found["pdf"].append(p)
        elif suffix in PPT_EXT:
            if suffix == ".potx":
                found["potx"].append(p)
            else:
                found["pptx"].append(p)
        elif suffix in DOC_EXT:
            found["docx"].append(p)
        elif suffix in TEXT_EXT:
            found["text"].append(p)
    if Path(input_root).is_dir():
        for p in Path(input_root).rglob("*"):
            try:
                if not p.is_file() or p.is_symlink():
                    continue
                suffix = p.suffix.lower()
                if suffix in PDF_EXT:
                    found["pdf"].append(p.resolve())
                elif suffix in PPT_EXT:
                    (found["potx"] if suffix == ".potx" else found["pptx"]).append(p.resolve())
                elif suffix in DOC_EXT:
                    found["docx"].append(p.resolve())
                elif suffix in TEXT_EXT:
                    found["text"].append(p.resolve())
            except OSError:
                pass
    for key in found:
        found[key] = sorted(set(found[key]), key=lambda p: (len(p.parts), str(p).lower()))

    # Explicit role hints from keys first.
    template_raw = None
    starting_raw = None
    for _, value in deep_find_values(case, {"template", "template_path", "template_file", "ppt_template",
                                             "master_template", "presentation_template"}):
        p = resolve_path(value, bases)
        if p and p.suffix.lower() in PPT_EXT:
            template_raw = p
            break
    for _, value in deep_find_values(case, {"starting_deck", "start_deck", "starting_presentation",
                                             "source_deck", "edit_deck", "deck_path", "presentation_path"}):
        p = resolve_path(value, bases)
        if p and p.suffix.lower() in PPT_EXT:
            starting_raw = p
            break
    decks = found["potx"] + found["pptx"]
    template = template_raw
    starting = starting_raw
    if starting is None and template is None and decks:
        if len(decks) == 1:
            name = decks[0].name.lower()
            if any(x in name for x in ("start", "deck", "edit", "sample", "example")):
                starting = decks[0]
            else:
                template = decks[0]
        else:
            for p in decks:
                name = p.name.lower()
                if template is None and any(x in name for x in ("templ", "master", "layout")):
                    template = p
                elif starting is None and any(x in name for x in ("start", "deck", "edit")):
                    starting = p
            if template is None:
                template = decks[0]
            if starting is template and len(decks) > 1:
                starting = next((p for p in decks if p != template), None)
    if template and starting and template == starting:
        # One physical file can serve as both; keep roles explicit.
        starting = None

    input_paper = found["pdf"][0] if found["pdf"] else (found["docx"][0] if found["docx"] else (found["text"][0] if found["text"] else None))
    return {
        "language": language,
        "audience": audience,
        "duration_minutes": duration,
        "target_slide_count": target_count,
        "slide_count_kind": slide_count_kind,
        "max_slide_count": maximum,
        "exact_slide_count": exact,
        "title_min_pt": title_min,
        "body_min_pt": body_min,
        "input_root": str(Path(input_root).resolve()),
        "paper_path": str(input_paper) if input_paper else None,
        "template_path": str(template) if template else None,
        "starting_deck_path": str(starting) if starting else None,
        "pdfs": [str(p) for p in found["pdf"]],
        "presentations": [str(p) for p in decks],
        "documents": [str(p) for p in found["docx"]],
        "texts": [str(p) for p in found["text"]],
    }


# ---------------------------------------------------------------------------
# Theme / text measurement
# ---------------------------------------------------------------------------

def parse_hex_color(value, default=(31, 78, 121)):
    value = str(value or "").strip().lstrip("#")
    if len(value) == 6 and re.fullmatch(r"[0-9a-fA-F]{6}", value):
        return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))
    return default


def relative_luminance(rgb):
    def channel(v):
        v = float(v) / 255.0
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)


def mix(rgb, other, ratio):
    ratio = max(0.0, min(1.0, float(ratio)))
    return tuple(int(round(a * (1.0 - ratio) + b * ratio)) for a, b in zip(rgb, other))


def tint(rgb, ratio):
    return mix(rgb, (255, 255, 255), ratio)


def shade(rgb, ratio):
    return mix(rgb, (0, 0, 0), ratio)


def read_theme(prs):
    """Read theme colours/fonts without modifying the presentation."""
    info = {
        "major_font": "Arial",
        "minor_font": "Arial",
        "major_ea": None,
        "minor_ea": None,
        "colors": {
            "dk1": (0, 0, 0), "lt1": (255, 255, 255), "dk2": (31, 56, 100),
            "lt2": (231, 235, 240), "accent1": (31, 78, 121), "accent2": (192, 80, 77),
            "accent3": (155, 187, 89), "accent4": (128, 100, 162), "accent5": (75, 172, 198),
            "accent6": (247, 150, 70),
        },
        "source": "fallback",
        "errors": [],
    }
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from lxml import etree
        master = prs.slide_masters[0]
        part = master.part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        major = root.find(".//a:fontScheme/a:majorFont", ns)
        minor = root.find(".//a:fontScheme/a:minorFont", ns)
        if major is not None:
            latin = major.find("./a:latin", ns)
            ea = major.find("./a:ea", ns)
            if latin is not None and latin.get("typeface"):
                info["major_font"] = latin.get("typeface")
            if ea is not None and ea.get("typeface"):
                info["major_ea"] = ea.get("typeface")
        if minor is not None:
            latin = minor.find("./a:latin", ns)
            ea = minor.find("./a:ea", ns)
            if latin is not None and latin.get("typeface"):
                info["minor_font"] = latin.get("typeface")
            if ea is not None and ea.get("typeface"):
                info["minor_ea"] = ea.get("typeface")
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is not None:
            for tag in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                        "accent4", "accent5", "accent6"):
                el = scheme.find(f"./a:{tag}", ns)
                if el is None:
                    continue
                rgb = None
                child = el.find("./a:srgbClr", ns)
                if child is not None:
                    rgb = parse_hex_color(child.get("val"), info["colors"][tag])
                else:
                    child = el.find("./a:sysClr", ns)
                    if child is not None:
                        rgb = parse_hex_color(child.get("lastClr"), info["colors"][tag])
                if rgb:
                    info["colors"][tag] = rgb
        info["source"] = "template_theme"
    except Exception as exc:  # noqa: BLE001
        info["errors"].append(str(exc))
    # Choose a readable accent when theme accent is very pale/almost white.
    candidates = [info["colors"][k] for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")]
    accent = info["colors"]["accent1"]
    for candidate in candidates:
        lum = relative_luminance(candidate)
        if 0.03 <= lum <= 0.55:
            accent = candidate
            break
    info["accent"] = accent
    ink = info["colors"]["dk1"]
    if relative_luminance(ink) > 0.45:
        ink = (31, 41, 55)
    info["ink"] = ink
    paper = info["colors"]["lt1"]
    if relative_luminance(paper) < 0.4:
        paper = (255, 255, 255)
    info["paper"] = paper
    info["muted"] = (90, 100, 114)
    if relative_luminance(accent) > 0.72:
        info["accent"] = shade(accent, 0.35)
    return info


def char_width(ch, pt):
    if ch.isspace():
        return 0.30 * pt
    if "\u3000" <= ch <= "\u9fff" or "\uff00" <= ch <= "\uffef":
        return 1.0 * pt
    if ch in "ilI.,:;'|!":
        return 0.30 * pt
    if ch in "mwMW":
        return 0.82 * pt
    if ch.isupper():
        return 0.64 * pt
    if ch.isdigit():
        return 0.56 * pt
    return 0.52 * pt


def text_width_pt(text, pt):
    return sum(char_width(c, pt) for c in str(text or ""))


def wrapped_lines(text, width_pt, pt):
    text = str(text or "")
    if not text.strip():
        return 1
    usable = max(12.0, width_pt)
    total = 0
    for para in text.split("\n"):
        words = para.split(" ") if " " in para and not re.search(r"[\u4e00-\u9fff]", para) else list(para)
        lines, current = 1, 0.0
        for piece in words:
            token = piece if " " not in para else piece + " "
            w = text_width_pt(token, pt)
            if current + w > usable and current > 0:
                lines += 1
                current = 0.0
            if w > usable:
                # Long CJK run or URL: wrap by characters.
                extra = math.ceil(w / usable) - 1
                lines += extra
                current = w - extra * usable
            else:
                current += w
        total += lines
    return total


def text_height_pt(text, width_pt, pt, spacing=1.18):
    return wrapped_lines(text, width_pt, pt) * pt * spacing


def fit_pt(text, width_in, height_in, max_pt, min_pt, spacing=1.18, step=0.5):
    """Largest point size in [min,max] that fits its box; never shrinks below min."""
    width_pt = max(4.0, float(width_in) * 72.0 - 4.0)
    height_pt = max(4.0, float(height_in) * 72.0 - 2.0)
    pt = float(max_pt)
    while pt >= float(min_pt) - 1e-6:
        if text_height_pt(text, width_pt, pt, spacing) <= height_pt:
            return pt, True
        pt -= step
    return float(min_pt), False


def layout_ph_map(slide):
    return {ph.placeholder_format.idx: ph for ph in slide.placeholders}


def is_title_type(ph_type_text):
    return "TITLE" in str(ph_type_text).upper() and "SUB" not in str(ph_type_text).upper()


def shape_bbox(shape):
    return [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]


def slide_shape_bounds(slide, prs):
    """Return the content region in EMU, inherited-derived when placeholders have zero size."""
    width, height = prs.slide_width, prs.slide_height
    title = None
    body = None
    for ph in slide.placeholders:
        t = str(ph.placeholder_format.type)
        if is_title_type(t) and title is None:
            title = ph
        elif any(x in t for x in ("BODY", "OBJECT", "CONTENT")) and body is None:
            body = ph
    if body is not None and body.width > 0 and body.height > 0:
        left, top = int(body.left), int(body.top)
        w, h = int(body.width), int(body.height)
    else:
        margin = int(min(width, height) * 0.055)
        top = int(height * 0.19)
        if title is not None and title.top > 0 and title.height > 0:
            top = int(title.top + title.height + height * 0.035)
        left, w, h = margin, width - 2 * margin, height - top - int(height * 0.075)
    # Keep inside page, avoid surprise geometry.
    margin = int(min(width, height) * 0.025)
    left = max(margin, left)
    top = max(margin, top)
    w = min(w, width - left - margin)
    h = min(h, height - top - margin)
    if w < int(width * 0.25) or h < int(height * 0.18):
        left, top = margin, int(height * 0.20)
        w, h = width - 2 * margin, height - top - int(height * 0.08)
    return left, top, w, h


def find_layout(prs, kind):
    """Choose a real layout by semantic kind, preferring one whose placeholders fit the job."""
    layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    if not layouts:
        raise ValueError("Template has no slide layout")
    normalized = [(i, l, (l.name or "").lower(), l) for i, l in enumerate(layouts)]
    title_ph = lambda l: any(is_title_type(ph.placeholder_format.type) for ph in l.placeholders)
    subtitle_ph = lambda l: any("SUBTITLE" in str(ph.placeholder_format.type) or "BODY" in str(ph.placeholder_format.type)
                                for ph in l.placeholders)

    def pick(patterns, require_extra=None, fallback_first=True):
        for pattern in patterns:
            for _, _, name, layout in normalized:
                if pattern in name:
                    if require_extra is None or require_extra(layout):
                        return layout
        if fallback_first:
            for _, layout, _, _ in normalized:
                if title_ph(layout):
                    return layout
            return layouts[0]
        return None

    if kind == "cover":
        layout = pick(("title slide", "title page", "cover", "标题页", "封面"), require_extra=subtitle_ph, fallback_first=False)
        if layout is not None:
            return layout
        return pick(("title slide", "title page", "cover", "标题页", "封面", ""), require_extra=title_ph)
    if kind == "section":
        layout = pick(("section header", "section", "chapter", "章节", "过渡"), require_extra=title_ph, fallback_first=False)
        if layout is not None:
            return layout
        return pick(("section header", "section", "title only", "仅标题", "标题"), require_extra=title_ph)
    if kind == "content":
        layout = pick(("title and content", "title, content", "title and text", "标题和内容", "标题与内容",
                       "content", "内容"), require_extra=lambda l: title_ph(l) and any(
                           any(x in str(ph.placeholder_format.type) for x in ("BODY", "OBJECT", "CONTENT"))
                           for ph in l.placeholders))
        if layout is not None:
            return layout
        return pick(("title only", "仅标题", "title", "标题"))
    return layouts[0]


# ---------------------------------------------------------------------------
# Notes / evidence validation helpers
# ---------------------------------------------------------------------------

def normalize_notes(notes):
    if isinstance(notes, str):
        return {"transition": notes.strip(), "emphasis": "", "question": "", "supplemental_evidence": ""}
    if not isinstance(notes, dict):
        return {"transition": "", "emphasis": "", "question": "", "supplemental_evidence": ""}
    result = {}
    aliases = {
        "transition": ("transition", "lead", "引入", "过渡"),
        "emphasis": ("emphasis", "key_point", "stress", "强调"),
        "question": ("question", "qa", "anticipated_question", "anticipated questions", "可能的追问", "追问"),
        "supplemental_evidence": ("supplemental_evidence", "supplement", "backup", "evidence", "补充证据"),
    }
    for target, keys in aliases.items():
        value = ""
        for key in keys:
            if isinstance(notes.get(key), str) and notes[key].strip():
                value = notes[key].strip()
                break
        result[target] = value
    return result


def notes_to_text(notes):
    n = normalize_notes(notes)
    parts = []
    if n["transition"]:
        parts.append("TRANSITION\n" + n["transition"])
    if n["emphasis"]:
        parts.append("EMPHASIS\n" + n["emphasis"])
    if n["question"]:
        parts.append("ANTICIPATED QUESTION\n" + n["question"])
    if n["supplemental_evidence"]:
        parts.append("SUPPLEMENTAL EVIDENCE\n" + n["supplemental_evidence"])
    return "\n\n".join(parts)


def notes_overlap(slide_text, notes_text):
    """Fraction of note word bigrams/trigrams that already appear on the visible page."""
    c_page, c_notes = compact(slide_text), compact(notes_text)
    if not c_notes:
        return 1.0
    # character 4-gram overlap is robust for both English and CJK
    grams = [c_notes[i:i + 4] for i in range(max(0, len(c_notes) - 3))]
    if not grams:
        return 0.0 if c_page != c_notes else 1.0
    hits = sum(1 for g in grams if g in c_page)
    return hits / len(grams)


def deep_copy_json(value):
    return json.loads(json.dumps(value, ensure_ascii=False))


def ensure_list(value):
    if value is None:
        return []
    if isinstance(value, list):
        return value
    return [value]
