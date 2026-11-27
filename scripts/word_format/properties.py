"""Single owners for atomic Word properties and their independent XML readers."""

from __future__ import annotations

import colorsys
import copy
from functools import lru_cache
from xml.etree import ElementTree

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.styles.style import StyleFactory

from .constants import (
    CHAR_UNITS_SCALE,
    LINE_UNITS_PER_MULTIPLE,
    TWIPS_PER_PT,
    mm_to_twips,
    pt_to_half_points,
    pt_to_twips,
    twips_to_mm,
)
from .contracts import FormatError
from .namespaces import NS_A, qn

FONT_TAGS = {
    "font_east_asia": ("rFonts",),
    "font_latin": ("rFonts",),
    "font_size_pt": ("sz", "szCs"),
    "bold": ("b", "bCs"),
    "italic": ("i", "iCs"),
    "color": ("color",),
}
PARAGRAPH_TAGS = {
    "outline_level": ("outlineLvl",),
    "numbering_suppressed": ("numPr",),
    "alignment": ("jc",),
    "space_before_pt": ("spacing",),
    "space_after_pt": ("spacing",),
    "line_spacing": ("spacing",),
    "first_line_indent": ("ind",),
    "left_indent": ("ind",),
    "right_indent": ("ind",),
    "hanging_indent": ("ind",),
    "keep_with_next": ("keepNext",),
    "keep_together": ("keepLines",),
    "page_break_before": ("pageBreakBefore",),
    "widow_control": ("widowControl",),
    "contextual_spacing": ("contextualSpacing",),
    "snap_to_grid": ("snapToGrid",),
    "mirror_indents": ("mirrorIndents",),
    "tabs": ("tabs",),
    "border_bottom": ("pBdr",),
}
ATTRIBUTES = {
    "font_east_asia": {"rFonts": ("eastAsia", "eastAsiaTheme")},
    "font_latin": {"rFonts": ("ascii", "hAnsi", "asciiTheme", "hAnsiTheme")},
    "space_before_pt": {"spacing": ("before", "beforeLines", "beforeAutospacing")},
    "space_after_pt": {"spacing": ("after", "afterLines", "afterAutospacing")},
    "line_spacing": {"spacing": ("line", "lineRule")},
    "first_line_indent": {"ind": ("firstLine", "firstLineChars", "hanging", "hangingChars")},
    "hanging_indent": {"ind": ("firstLine", "firstLineChars", "hanging", "hangingChars")},
    "left_indent": {"ind": ("left", "leftChars", "start", "startChars")},
    "right_indent": {"ind": ("right", "rightChars", "end", "endChars")},
}


def xml_value(node) -> str:
    """Semantic representation independent of namespace prefix/attribute ordering."""
    if node is None:
        return ""

    def value(n):
        return (n.tag, tuple(sorted(n.attrib.items())), n.text or "", tuple(value(c) for c in n))

    return repr(value(node))


def element(parent, name: str):
    child = parent.find(qn("w:" + name))
    is_leading_pr = name in {"pPr", "rPr", "tblPr", "trPr", "tcPr"} and parent.tag in {
        qn("w:p"),
        qn("w:r"),
        qn("w:tbl"),
        qn("w:tr"),
        qn("w:tc"),
    }
    if child is None:
        child = OxmlElement("w:" + name)
        if is_leading_pr:
            parent.insert(0, child)
        else:
            from .ooxml import insert_child

            insert_child(parent, child)
    elif is_leading_pr and parent.index(child) != 0:
        parent.insert(0, child)
    return child


def sanitize_properties(pr, property_name: str):
    clone = copy.deepcopy(pr)
    if clone is None:
        return ""
    tags = ("vertAlign",) if property_name == "citation_display" else FONT_TAGS.get(
        property_name, PARAGRAPH_TAGS.get(property_name, ())
    )
    for tag in tags:
        node = clone.find(qn("w:" + tag))
        if node is None:
            continue
        if property_name == "border_bottom":
            for bottom in list(node.findall(qn("w:bottom"))):
                node.remove(bottom)
            if not node.attrib and not len(node):
                clone.remove(node)
            continue
        if property_name in ATTRIBUTES:
            for attr in ATTRIBUTES[property_name].get(tag, ()):
                node.attrib.pop(qn("w:" + attr), None)
            if not node.attrib and not len(node):
                clone.remove(node)
        else:
            clone.remove(node)
    return xml_value(clone) if len(clone) or clone.attrib else ""


def style_map(document):
    part = document.part
    root = document.styles.element
    cached = getattr(part, "_wfm_style_map", None)
    if cached is None or cached[0] is not root or cached[1] != len(root):
        cached = (root, len(root), {s.style_id: s for s in document.styles})
        part._wfm_style_map = cached
    return cached[2]


def paragraph_style(document, paragraph):
    """Resolve an explicit paragraph style or the package's actual default."""
    pr = paragraph.find(qn("w:pPr"))
    node = pr.find(qn("w:pStyle")) if pr is not None else None
    style = style_map(document).get(node.get(qn("w:val"))) if node is not None else None
    if style is not None and style.type == WD_STYLE_TYPE.PARAGRAPH:
        return style
    # Filter in lxml before decoding Python style properties. The live XML keeps
    # the result current even when a writer changes a flag without adding a style.
    candidates = document.styles.element.xpath("w:style[@w:type='paragraph'][@w:default]")
    defaults = [candidate for candidate in candidates if candidate.default]
    return StyleFactory(defaults[-1]) if defaults else None


def paragraph_style_name(document, paragraph):
    style = paragraph_style(document, paragraph)
    return (style.name or "") if style is not None else ""


@lru_cache(maxsize=16)
def _theme_root(blob):
    return ElementTree.fromstring(blob)


@lru_cache(maxsize=16)
def _theme_fonts(blob, settings=None):
    from analyze_docx import parse_theme_fonts

    class Parts:
        def read(self, path):
            if path == "word/theme/theme1.xml":
                return blob
            if path == "word/settings.xml" and settings is not None:
                return settings
            raise KeyError(path)

    return parse_theme_fonts(Parts())


def theme_blob(document):
    part = document.part
    theme = getattr(part, "_wfm_theme_part", None)
    if theme is None:
        theme = next(p for p in part.package.parts if str(p.partname) == "/word/theme/theme1.xml")
        part._wfm_theme_part = theme
    return theme.blob


def settings_blob(document):
    try:
        return document.settings.element.xml.encode("utf-8")
    except AttributeError:
        return None


def rpr_sources(document, paragraph, run=None):
    if run is not None:
        pr = run.find(qn("w:rPr"))
        if pr is not None:
            yield pr
            char_style = pr.find(qn("w:rStyle"))
            if char_style is not None:
                style_id = char_style.get(qn("w:val"))
                style = style_map(document).get(style_id)
                seen = set()
                while style is not None and style.style_id not in seen:
                    seen.add(style.style_id)
                    yield style.element.find(qn("w:rPr"))
                    style = style.base_style
    ppr = paragraph.find(qn("w:pPr"))
    if ppr is not None:
        if run is None:
            yield ppr.find(qn("w:rPr"))
    style = paragraph_style(document, paragraph)
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style.element.find(qn("w:rPr"))
        style = style.base_style
    defaults = document.styles.element.find(qn("w:docDefaults"))
    if defaults is not None:
        yield defaults.find("./" + qn("w:rPrDefault") + "/" + qn("w:rPr"))


def _numbering_ppr(document, num_id, ilvl):
    if num_id in (None, "0"):
        return None
    try:
        root = document.part.numbering_part.element
        num = next(
            (n for n in root.findall(qn("w:num")) if n.get(qn("w:numId")) == num_id), None
        )
        if num is None:
            return None
        override = next(
            (
                n.find(qn("w:lvl"))
                for n in num.findall(qn("w:lvlOverride"))
                if n.get(qn("w:ilvl")) == ilvl and n.find(qn("w:lvl")) is not None
            ),
            None,
        )
        if override is not None:
            return override.find(qn("w:pPr"))
        abstract_id = num.find(qn("w:abstractNumId"))
        abstract_id = abstract_id.get(qn("w:val")) if abstract_id is not None else None
        for abstract in root.findall(qn("w:abstractNum")):
            if abstract.get(qn("w:abstractNumId")) == abstract_id:
                for level in abstract.findall(qn("w:lvl")):
                    if level.get(qn("w:ilvl")) == ilvl:
                        return level.find(qn("w:pPr"))
    except (KeyError, AttributeError, NotImplementedError):
        pass
    return None


def _iter_ppr_sources_with_origin(document, paragraph):
    pr = paragraph.find(qn("w:pPr"))
    yield "direct", pr
    style_sources = []
    style = paragraph_style(document, paragraph)
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        style_sources.append(style.element.find(qn("w:pPr")))
        style = style.base_style
    # numPr children inherit independently (a paragraph may specify only ilvl).
    # In Word OOXML, numbering lvl pPr overrides base styles below the numId owner,
    # while explicit pPr on the style defining numId (and its children) beats lvl pPr.
    num_sources = [p.find(qn("w:numPr")) for p in [pr, *style_sources] if p is not None]
    num_id = None
    num_owner_style_idx = None
    for idx, layer_pr in enumerate([pr, *style_sources]):
        np = layer_pr.find(qn("w:numPr")) if layer_pr is not None else None
        nid = np.find(qn("w:numId")) if np is not None else None
        if nid is not None and nid.get(qn("w:val")) is not None:
            num_id = nid.get(qn("w:val"))
            if idx > 0:
                num_owner_style_idx = idx - 1
            break
    ilvl = _attr(num_sources, "ilvl") or "0"
    numbering_pr = _numbering_ppr(document, num_id, ilvl)
    if numbering_pr is not None and num_owner_style_idx is None:
        yield "numbering", numbering_pr
    for idx, style_pr in enumerate(style_sources):
        yield "style", style_pr
        if numbering_pr is not None and num_owner_style_idx == idx:
            yield "numbering", numbering_pr
    defaults = document.styles.element.find(qn("w:docDefaults"))
    if defaults is not None:
        yield "default", defaults.find("./" + qn("w:pPrDefault") + "/" + qn("w:pPr"))


def ppr_sources(document, paragraph):
    for _, pr in _iter_ppr_sources_with_origin(document, paragraph):
        yield pr


def _attr(sources, tag, attr="val"):
    for pr in sources:
        node = pr.find(qn("w:" + tag)) if pr is not None else None
        if node is not None:
            value = node.get(qn("w:" + attr))
            if value is not None:
                return value
    return None


def outline_level(document, paragraph):
    raw = _attr(ppr_sources(document, paragraph), "outlineLvl")
    return int(raw) if raw is not None else None


def resolved_color(document, node):
    """Theme color overrides the cached RGB value in the same OOXML layer."""
    theme = node.get(qn("w:themeColor"))
    if not theme or theme == "none":
        value = node.get(qn("w:val"), "auto")
        return value.upper() if value != "auto" else "auto"
    aliases = {
        "dark1": "dk1",
        "light1": "lt1",
        "dark2": "dk2",
        "light2": "lt2",
        "text1": "dk1",
        "background1": "lt1",
        "text2": "dk2",
        "background2": "lt2",
        "hyperlink": "hlink",
        "followedHyperlink": "folHlink",
    }
    try:
        ns = {"a": NS_A}
        scheme = _theme_root(theme_blob(document)).find("a:themeElements/a:clrScheme", ns)
        slot = scheme.find("a:" + aliases.get(theme, theme), ns) if scheme is not None else None
        color = slot[0] if slot is not None and len(slot) else None
        rgb = (
            (color.get("val") if color.tag.endswith("}srgbClr") else color.get("lastClr"))
            if color is not None
            else None
        )
        if rgb is None or len(rgb) != 6:
            raise ValueError("Unresolved theme color")
        channels = [int(rgb[i : i + 2], 16) / 255 for i in (0, 2, 4)]
        hue, luminance, saturation = colorsys.rgb_to_hls(*channels)
        shade = node.get(qn("w:themeShade"))
        tint = node.get(qn("w:themeTint"))
        if shade is not None:
            luminance *= int(shade, 16) / 255
        if tint is not None:
            luminance = 1 - (1 - luminance) * int(tint, 16) / 255
        return "".join(
            f"{int(round(max(0, min(1, c)) * 255)):02X}"
            for c in colorsys.hls_to_rgb(hue, luminance, saturation)
        )
    except (StopIteration, ElementTree.ParseError, ValueError):
        # Never accept a cached black value when an unresolved theme may render
        # blue. A concrete color request must execute and remove the theme.
        return "theme:" + theme


def _toggle_value(sources, tag):
    state = False
    for pr in reversed(sources):
        node = pr.find(qn("w:" + tag)) if pr is not None else None
        if node is not None and node.get(qn("w:val"), "1") not in {"0", "false", "off"}:
            state = not state
    return state


def read_font(document, paragraph, run, name):
    sources = list(rpr_sources(document, paragraph, run))
    if name in {"font_east_asia", "font_latin"}:

        def channel(attr):
            # Resolve each channel independently through the inheritance chain.
            for pr in sources:
                node = pr.find(qn("w:rFonts")) if pr is not None else None
                if node is None:
                    continue
                theme = node.get(qn("w:" + attr + "Theme"))
                if theme:
                    try:
                        return _theme_fonts(theme_blob(document), settings_blob(document)).get(
                            theme, "theme:" + theme
                        )
                    except (StopIteration, KeyError):
                        return "theme:" + theme
                value = node.get(qn("w:" + attr))
                if value:
                    return value
            return None

        if name == "font_east_asia":
            return channel("eastAsia")
        ascii_font, hansi_font = channel("ascii"), channel("hAnsi")
        return (
            ascii_font if ascii_font == hansi_font else {"ascii": ascii_font, "hAnsi": hansi_font}
        )
    if name == "font_size_pt":
        from analyze_docx import half_points

        raw = _attr(sources, "sz")
        return half_points(raw)
    if name in {"bold", "italic"}:
        # OOXML style b/i are toggle properties; direct rPr values are absolute.
        tag = "b" if name == "bold" else "i"
        direct = (
            run.find(qn("w:rPr"))
            if run is not None
            else paragraph.find("./" + qn("w:pPr") + "/" + qn("w:rPr"))
        )
        node = direct.find(qn("w:" + tag)) if direct is not None else None
        if node is not None:
            return node.get(qn("w:val"), "1") not in {"0", "false", "off"}
        return _toggle_value(sources, tag)
    for pr in sources:
        node = pr.find(qn("w:color")) if pr is not None else None
        if node is not None:
            return resolved_color(document, node)
    return "auto"


def write_font(pr, name, value):
    if name in {"font_east_asia", "font_latin"}:
        fonts = element(pr, "rFonts")
        attrs = ("eastAsia",) if name == "font_east_asia" else ("ascii", "hAnsi")
        for attr in attrs:
            fonts.set(qn("w:" + attr), value)
            fonts.attrib.pop(qn("w:" + attr + "Theme"), None)
    elif name == "font_size_pt":
        for tag in ("sz", "szCs"):
            element(pr, tag).set(qn("w:val"), str(pt_to_half_points(value)))
    elif name in {"bold", "italic"}:
        for tag in ("b", "bCs") if name == "bold" else ("i", "iCs"):
            element(pr, tag).set(qn("w:val"), "1" if value else "0")
    elif name == "color":
        node = element(pr, "color")
        node.set(qn("w:val"), value.lstrip("#").upper() if value != "auto" else value)
        for attr in ("themeColor", "themeTint", "themeShade"):
            node.attrib.pop(qn("w:" + attr), None)


def write_style_font(document, style, name, value):
    """Set an effective style value; b/i in styles are relative toggles."""
    pr = element(style.element, "rPr")
    if name not in {"bold", "italic"}:
        write_font(pr, name, value)
        return
    paragraph = OxmlElement("w:p")
    element(element(paragraph, "pPr"), "pStyle").set(qn("w:val"), style.style_id)
    inherited = [source for source in rpr_sources(document, paragraph) if source is not pr]
    for tag in ("b", "bCs") if name == "bold" else ("i", "iCs"):
        toggle = value != _toggle_value(inherited, tag)
        element(pr, tag).set(qn("w:val"), "1" if toggle else "0")


def read_paragraph(document, paragraph, name):
    if name == "border_bottom":
        for pr in ppr_sources(document, paragraph):
            bottom = pr.find("./" + qn("w:pBdr") + "/" + qn("w:bottom")) if pr is not None else None
            if bottom is not None:
                return bottom.get(qn("w:val")) not in {"none", "nil"}
        return False
    origin_sources = list(_iter_ppr_sources_with_origin(document, paragraph))
    sources = [pr for _, pr in origin_sources]
    if name == "outline_level":
        return int(_attr(sources, "outlineLvl") or 9)
    if name == "numbering_suppressed":
        for pr in sources:
            node = pr.find("./" + qn("w:numPr") + "/" + qn("w:numId")) if pr is not None else None
            if node is not None:
                return node.get(qn("w:val")) == "0"
        return False
    if name == "alignment":
        value = _attr(sources, "jc") or "left"
        return "justify" if value == "both" else value
    if name == "tabs":
        # Tab sets accumulate through the style chain; a clear entry removes
        # just the inherited stop at its exact twip position.
        stops = {}
        malformed = []
        for pr in reversed(sources):
            tabs = pr.find(qn("w:tabs")) if pr is not None else None
            if tabs is None:
                continue
            for node in tabs.findall(qn("w:tab")):
                raw = node.get(qn("w:pos"))
                try:
                    position = int(raw)
                except (TypeError, ValueError):
                    malformed.append({"alignment": node.get(qn("w:val")), "position": raw,
                                      "unit": "twips", "leader": node.get(qn("w:leader"), "none")})
                    continue
                alignment = node.get(qn("w:val"))
                if alignment == "clear":
                    stops.pop(position, None)
                else:
                    stops[position] = {"alignment": alignment, "position": position,
                                       "unit": "twips", "leader": node.get(qn("w:leader"), "none")}
        return [stops[position] for position in sorted(stops)] + malformed
    if name in {"space_before_pt", "space_after_pt"}:
        side = "before" if name == "space_before_pt" else "after"
        automatic = _attr(sources, "spacing", side + "Autospacing")
        if automatic is not None and automatic not in {"0", "false", "off"}:
            return {"kind": "auto"}
        for pr in sources:
            spacing = pr.find(qn("w:spacing")) if pr is not None else None
            if spacing is None:
                continue
            auto = spacing.get(qn("w:" + side + "Autospacing"))
            lines = spacing.get(qn("w:" + side + "Lines"))
            points = spacing.get(qn("w:" + side))
            if auto is not None and auto not in {"0", "false", "off"}:
                return {"kind": "auto"}
            if lines is not None:
                return {"value": float(lines) / CHAR_UNITS_SCALE, "unit": "lines"}
            if points is not None:
                return float(points) / TWIPS_PER_PT
        return 0.0
    if name == "line_spacing":
        rule = _attr(sources, "spacing", "lineRule") or "auto"
        raw = float(_attr(sources, "spacing", "line") or LINE_UNITS_PER_MULTIPLE)
        return {
            "kind": {"auto": "multiple", "exact": "exact", "atLeast": "at_least"}.get(rule, rule),
            "value": raw / (LINE_UNITS_PER_MULTIPLE if rule == "auto" else TWIPS_PER_PT),
            "unit": "multiple" if rule == "auto" else "pt",
        }
    if name.endswith("indent"):
        base = {
            "first_line_indent": "firstLine",
            "left_indent": "left",
            "right_indent": "right",
            "hanging_indent": "hanging",
        }[name]
        numbering_hanging = any(
            origin == "numbering"
            and pr is not None
            and pr.find(qn("w:ind")) is not None
            and any(
                float(pr.find(qn("w:ind")).get(qn("w:" + attr), "0")) > 0
                for attr in ("hanging", "hangingChars")
            )
            for origin, pr in origin_sources
        )
        first_line_chars_cancelled = False
        for origin, pr in origin_sources:
            ind = pr.find(qn("w:ind")) if pr is not None else None
            if ind is None:
                continue
            if (
                origin == "direct"
                and base in {"firstLine", "hanging"}
                and ind.get(qn("w:firstLineChars")) == "0"
                and all(
                    ind.get(qn("w:" + attr)) is None
                    for attr in ("firstLine", "hanging", "hangingChars")
                )
                and numbering_hanging
            ):
                first_line_chars_cancelled = True
                continue
            # A direct first-line/hanging declaration replaces the mutually
            # exclusive property inherited from a style. Hanging wins when a
            # malformed layer declares both (including hanging="0").
            if base in {"firstLine", "hanging"}:
                opposite = "hanging" if base == "firstLine" else "firstLine"
                own_suffixes = (
                    ("",) if (first_line_chars_cancelled and base == "firstLine") else ("", "Chars")
                )
                opp_suffixes = (
                    ("",)
                    if (first_line_chars_cancelled and opposite == "firstLine")
                    else ("", "Chars")
                )
                has_opposite = any(
                    ind.get(qn("w:" + opposite + suffix)) is not None for suffix in opp_suffixes
                )
                has_own = any(
                    ind.get(qn("w:" + base + suffix)) is not None for suffix in own_suffixes
                )
                if has_opposite and base == "firstLine":
                    chars = ind.get(qn("w:hangingChars"))
                    raw = ind.get(qn("w:hanging"))
                    # A hanging indent is a negative first-line offset. Reading
                    # it as zero would incorrectly skip a request to clear it.
                    if chars is not None:
                        val = -float(chars) / CHAR_UNITS_SCALE
                        return {"value": 0.0 if val == 0 else val, "unit": "chars"}
                    val = -twips_to_mm(raw or 0)
                    return {"value": 0.0 if val == 0 else val, "unit": "mm"}
                if has_opposite and not has_own:
                    chars = (
                        None if first_line_chars_cancelled else ind.get(qn("w:firstLineChars"))
                    )
                    raw = ind.get(qn("w:firstLine"))
                    if chars is not None:
                        val = -float(chars) / CHAR_UNITS_SCALE
                        return {"value": 0.0 if val == 0 else val, "unit": "chars"}
                    val = -twips_to_mm(raw or 0)
                    return {"value": 0.0 if val == 0 else val, "unit": "mm"}
            chars = (
                None
                if (first_line_chars_cancelled and base == "firstLine")
                else ind.get(qn("w:" + base + "Chars"))
            )
            raw = ind.get(qn("w:" + base))
            if chars is not None:
                return {"value": float(chars) / CHAR_UNITS_SCALE, "unit": "chars"}
            if raw is not None:
                return {"value": twips_to_mm(raw), "unit": "mm"}
        return {"value": 0, "unit": "mm"}
    tag = PARAGRAPH_TAGS[name][0]
    for pr in sources:
        node = pr.find(qn("w:" + tag)) if pr is not None else None
        if node is not None:
            raw = node.get(qn("w:val"), "1")
            if name in {"contextual_spacing", "snap_to_grid", "mirror_indents"}:
                if raw not in {"0", "false", "off", "1", "true", "on"}:
                    # Preserve malformed evidence for profile validation; do
                    # not silently migrate an arbitrary lexical value as true.
                    return {"invalid_on_off": raw}
            return raw not in {"0", "false", "off"}
    return name in {"widow_control", "snap_to_grid"}


def write_effective_tabs(document, paragraph, pr, value):
    """Replace custom tabs, including positions hidden by existing clear entries."""
    requested_positions = {stop["position"] for stop in value}
    clear_positions = set()
    for source in ppr_sources(document, paragraph):
        tabs = source.find(qn("w:tabs")) if source is not None else None
        if tabs is None:
            continue
        for stop in tabs.findall(qn("w:tab")):
            try:
                position = int(stop.get(qn("w:pos")))
            except (TypeError, ValueError):
                continue
            if position not in requested_positions:
                clear_positions.add(position)
    write_paragraph(pr, "tabs", value, clear_positions)


def write_paragraph(pr, name, value, clear_tab_positions=()):
    if name == "border_bottom":
        bottom = element(element(pr, "pBdr"), "bottom")
        bottom.attrib.clear()
        bottom.set(qn("w:val"), "single" if value else "nil")
        return
    if name == "outline_level":
        element(pr, "outlineLvl").set(qn("w:val"), str(int(value)))
    elif name == "numbering_suppressed":
        node = pr.find(qn("w:numPr"))
        if value:
            node = element(pr, "numPr")
            for child in list(node):
                node.remove(child)
            element(node, "numId").set(qn("w:val"), "0")
        elif node is not None:
            pr.remove(node)
    elif name == "alignment":
        element(pr, "jc").set(qn("w:val"), "both" if value == "justify" else value)
    elif name == "tabs":
        node = element(pr, "tabs")
        for child in list(node):
            node.remove(child)
        for position in sorted(clear_tab_positions):
            stop = OxmlElement("w:tab")
            stop.set(qn("w:val"), "clear")
            stop.set(qn("w:pos"), str(position))
            node.append(stop)
        for item in value:
            stop = OxmlElement("w:tab")
            stop.set(qn("w:val"), item["alignment"])
            stop.set(qn("w:pos"), str(item["position"]))
            stop.set(qn("w:leader"), item["leader"])
            node.append(stop)
    elif name in {"space_before_pt", "space_after_pt"}:
        attr = "before" if name == "space_before_pt" else "after"
        spacing = element(pr, "spacing")
        for key in (attr + "Lines", attr + "Autospacing"):
            spacing.attrib.pop(qn("w:" + key), None)
        if isinstance(value, dict):
            spacing.attrib.pop(qn("w:" + attr), None)
            spacing.set(qn("w:" + attr + "Lines"), str(int(round(value["value"] * CHAR_UNITS_SCALE))))
        else:
            spacing.set(qn("w:" + attr), str(pt_to_twips(value)))
        # Explicitly disable automatic spacing inherited from a style.
        spacing.set(qn("w:" + attr + "Autospacing"), "0")
    elif name == "line_spacing":
        node = element(pr, "spacing")
        factor = LINE_UNITS_PER_MULTIPLE if value["kind"] == "multiple" else TWIPS_PER_PT
        node.set(qn("w:line"), str(int(round(value["value"] * factor))))
        node.set(
            qn("w:lineRule"),
            {"multiple": "auto", "exact": "exact", "at_least": "atLeast"}[value["kind"]],
        )
    elif name.endswith("indent"):
        node = element(pr, "ind")
        base = {
            "first_line_indent": "firstLine",
            "left_indent": "left",
            "right_indent": "right",
            "hanging_indent": "hanging",
        }[name]
        for attr in ATTRIBUTES[name]["ind"]:
            node.attrib.pop(qn("w:" + attr), None)
        # ATTRIBUTES removes the opposite indent. Do not write its zero value:
        # hanging="0" still takes precedence over a nonzero firstLineChars.
        # A direct declaration already replaces the opposite style declaration.
        if value["unit"] == "chars":
            node.set(qn("w:" + base + "Chars"), str(int(round(value["value"] * CHAR_UNITS_SCALE))))
            # Keep character units authoritative; a fixed 12pt conversion is
            # wrong for other font sizes and unnecessary in Word/WPS.
            if not value["value"]:
                node.set(qn("w:" + base), "0")
        else:
            node.set(qn("w:" + base + "Chars"), "0")
            # A zero character value can override a nonzero twips value in Word.
            # Remove it for positive physical indents, using 0 only when clearing.
            if value["value"]:
                node.attrib.pop(qn("w:" + base + "Chars"), None)
            node.set(qn("w:" + base), str(mm_to_twips(value["value"])))
    else:
        element(pr, PARAGRAPH_TAGS[name][0]).set(qn("w:val"), "1" if value else "0")


def text_runs(paragraph):
    """Visible text runs, including hyperlink runs, excluding fields/revisions."""
    for run in paragraph.iter(qn("w:r")):
        if any(
            a.tag in {qn("w:del"), qn("w:ins"), qn("w:txbxContent")}
            for a in run.iterancestors()
            if a is not paragraph
        ):
            continue
        yield run


def effective_range_bounds(paragraph, ref):
    start = ref.get("start", 0)
    end = ref.get("end", 10**12)
    if ref.get("kind") != "text_range":
        return start, end
    text = "".join(t.text or "" for r in text_runs(paragraph) for t in r.findall(qn("w:t")))
    quote = ref.get("quote")
    if quote is not None and text[start:end] != quote:
        from document_structure import keyword_label_ranges

        ranges = keyword_label_ranges(text)
        if ranges and start == ranges["value"][0]:
            return start, ranges["value"][1]
    return start, end


def simple_range(paragraph, start, end, split=False):
    runs = list(text_runs(paragraph))
    if any(child.tag not in {qn("w:rPr"), qn("w:t")} for r in runs for child in r):
        raise FormatError(
            "Text ranges containing fields, drawings, tabs or breaks require a supported explicit operation",
            "unsupported",
        )
    result = []
    offset = 0
    for run in runs:
        text = "".join(t.text or "" for t in run.findall(qn("w:t")))
        length = len(text)
        lo, hi = max(0, start - offset), min(length, end - offset)
        if lo < hi:
            if split and (lo or hi < length):
                parent = run.getparent()
                pos = parent.index(run)
                segments = [(text[:lo], False), (text[lo:hi], True), (text[hi:], False)]
                for segment, selected in segments:
                    if not segment:
                        continue
                    clone = copy.deepcopy(run)
                    for child in list(clone):
                        if child.tag != qn("w:rPr"):
                            clone.remove(child)
                    t = OxmlElement("w:t")
                    t.set(qn("xml:space"), "preserve")
                    t.text = segment
                    clone.append(t)
                    parent.insert(pos, clone)
                    pos += 1
                    if selected:
                        result.append(clone)
                parent.remove(run)
            else:
                result.append(run)
        offset += length
    return result


def strip_text_prefix(paragraph, count):
    """Remove only a plain text prefix, preserving bookmarks, hyperlinks and fields."""
    remaining = count
    for run in text_runs(paragraph):
        for child in run:
            if child.tag == qn("w:rPr"):
                continue
            if not remaining:
                return
            if child.tag != qn("w:t"):
                raise FormatError("Numbering prefix crosses a field or drawing", "unsupported")
            text = child.text or ""
            removed = min(remaining, len(text))
            child.text = text[removed:]
            remaining -= removed
    if remaining:
        raise FormatError("Numbering prefix could not be mapped to text nodes", "unsupported")


def read_table_row_cant_split(tbl) -> bool:
    """Return True when every row in the table enables <w:cantSplit/>."""
    rows = tbl.findall(qn("w:tr"))
    if not rows:
        return False
    return all(
        (node := row.find("./" + qn("w:trPr") + "/" + qn("w:cantSplit"))) is not None
        and node.get(qn("w:val"), "1") not in {"0", "false", "off"}
        for row in rows
    )


def write_table_row_cant_split(tbl, enabled: bool) -> None:
    """Apply or clear <w:cantSplit/> across every <w:tr> of a table."""
    rows = tbl.findall(qn("w:tr"))
    if not rows:
        raise FormatError("Table has no rows", "unsupported")
    for row in rows:
        if enabled:
            pr = element(row, "trPr")
            element(pr, "cantSplit").set(qn("w:val"), "1")
        else:
            pr = row.find(qn("w:trPr"))
            if pr is None:
                continue
            for node in list(pr.findall(qn("w:cantSplit"))):
                pr.remove(node)
            if not len(pr) and not pr.attrib:
                row.remove(pr)


def read_table_header_keep_with_next(document, tbl) -> dict[str, bool]:
    """Return applicability (>=2 rows) and effective keepNext state of row 0 paragraphs."""
    rows = tbl.findall(qn("w:tr"))
    header_paragraphs = (
        [p for cell in rows[0].findall(qn("w:tc")) for p in cell.findall(qn("w:p"))]
        if rows
        else []
    )
    enabled = bool(header_paragraphs) and all(
        bool(read_paragraph(document, p, "keep_with_next")) for p in header_paragraphs
    )
    return {"applicable": len(rows) >= 2, "enabled": enabled}


def write_table_header_keep_with_next(tbl, enabled: bool) -> None:
    """Keep row 0 attached to row 1 on multi-row tables; never bind 1-row tables to body text."""
    rows = tbl.findall(qn("w:tr"))
    if not rows:
        raise FormatError("Table has no rows", "unsupported")
    if enabled and len(rows) < 2:
        return
    for cell in rows[0].findall(qn("w:tc")):
        for paragraph in cell.findall(qn("w:p")):
            write_paragraph(element(paragraph, "pPr"), "keep_with_next", bool(enabled))
