"""Evidence-bearing format profiles compiled through the existing operation registry."""

from __future__ import annotations

import copy
import re
from collections import defaultdict
from pathlib import Path

from docx import Document

from .citation_display import DISPLAY_VALUES, CitationReader, citation_evidence
from .constants import pt_to_mm
from .contracts import (
    FormatError,
    json_hash,
    number,
    output_path,
    require_keys,
    sha256,
    source_path,
    text_value,
)
from .inspect import DocumentIndex
from .keywords import KEYWORD_SEPARATORS, keyword_separator_spans, keyword_separators
from .namespaces import qn
from .properties import FONT_TAGS, PARAGRAPH_TAGS, ppr_sources, read_paragraph, rpr_sources
from .registry import REGISTRY
from .requirement_rules import parse_blocks
from .requirement_sources import extract_requirements
from .spec import FONT, PAGE, PARA
from .template_structure import compare_template_structure, extract_template_structure


TABLE_DIRECT_ACTIONS = ("table.alignment.set", "table.header_repeat.set")
TABLE_ENABLE_ONLY_ACTIONS = (
    "table.three_line.apply",
    "table.row_cant_split.set",
    "table.header_keep_with_next.set",
)
BODY_TABLE_ACTIONS = (*TABLE_DIRECT_ACTIONS, *TABLE_ENABLE_ONLY_ACTIONS)


def _normalize_table_reader_value(action: str, raw_value):
    """Map reader state to (applicable, normalized_value) for uniform profile rules."""
    if action == "table.header_keep_with_next.set":
        if not raw_value.get("applicable"):
            return False, None
        return True, bool(raw_value.get("enabled"))
    return True, raw_value


def _profile(source):
    return {
        "schema_version": "1.0",
        "kind": "word-format-profile",
        "source": source,
        "rules": [],
        "issues": [],
        "coverage": {},
        "snapshot": {},
    }


def _issue(profile, reason, **details):
    profile["issues"].append({"id": f"i{len(profile['issues']) + 1}", "reason": reason, **details})


def _rule(profile, candidate):
    cap = REGISTRY.get(candidate.get("action"))
    if cap is None:
        raise FormatError("Profile rule must use a registered action", "unsupported")
    if candidate.get("target", {}).get("type") not in cap.targets:
        raise FormatError(
            "Profile rule target is not supported by its registered action", "unsupported"
        )
    candidate = copy.deepcopy(candidate)
    candidate["params"] = cap.validator(candidate["params"])
    candidate["id"] = f"r{len(profile['rules']) + 1}"
    profile["rules"].append(candidate)


def requirements_profile(path, *, document_kind="thesis"):
    extracted = extract_requirements(path)
    if document_kind not in {"thesis", "summary", "all"}:
        raise FormatError("Requirement document_kind must be thesis, summary or all")
    # Retain all evidence, but never combine a paper with its separately specified synopsis.
    active_kind = "thesis"
    active_scope = None
    selected, excluded = [], []
    for block in extracted["blocks"]:
        scope = block.get("scope")
        if scope != active_scope:
            active_kind, active_scope = "thesis", scope
        text = block["text"]
        if len(text) < 150 and "简介" in text and any(w in text for w in ("规格", "撰写要求")):
            active_kind = "summary"
        block["document_kind"] = active_kind
        (selected if document_kind == "all" or active_kind == document_kind else excluded).append(
            block
        )
    profile = _profile(extracted["source"])
    candidates, unresolved = parse_blocks(selected)
    grouped = defaultdict(list)
    for candidate in candidates:
        grouped[(json_hash(candidate["target"]), candidate["action"])].append(candidate)
    for group in grouped.values():
        choices = {json_hash(c["params"]): c for c in group}
        if len(choices) > 1:
            _issue(profile, "Conflicting requirements for one property", candidates=group)
            continue
        candidate = copy.deepcopy(group[0])
        candidate["evidence"] = [e for c in group for e in c["evidence"]]
        try:
            _rule(profile, candidate)
        except FormatError as exc:
            _issue(profile, str(exc), candidates=group)
    for item in extracted["issues"] + unresolved:
        reason = item.pop("reason")
        _issue(profile, reason, **item)
    for block in excluded:
        _issue(
            profile,
            "Separate document specification excluded from the selected document kind",
            anchor=block["anchor"],
            quote=block["text"],
            applicability=block["document_kind"],
            document_kind=document_kind,
        )
    profile["snapshot"] = {
        "blocks": extracted["blocks"],
        "document_kind": document_kind,
        "excluded_blocks": excluded,
    }
    profile["coverage"] = {
        "represented_rules": len(profile["rules"]),
        "read_blocks": len(extracted["blocks"]),
        "applicable_blocks": len(selected),
        "excluded_blocks": len(excluded),
        "unresolved": len(profile["issues"]),
        "policy": "No preset defaults; every unparsed phrase requires an explicit resolution",
    }
    return profile


def _template_document(path):
    from .doc_loader import open_word_document

    return open_word_document(path)


def _selector(record):
    if record.get("semantic_role") in {
        "cover_title",
        "cover_subject",
        "cover_student",
        "cover_college",
        "cover_major",
        "cover_advisor",
        "cover_student_id",
        "cover_date",
        "declaration_heading",
        "declaration_salutation",
        "declaration_body",
        "declaration_signature",
        "abstract_title",
        "abstract_heading",
        "abstract_inline",
        "abstract_body",
        "keywords",
        "toc_heading",
        "symbols_heading",
        "symbols_body",
        "reference_heading",
        "reference_item",
        "acknowledgements_heading",
        "acknowledgements_body",
        "appendix_heading",
        "appendix_body",
    }:
        target = {"type": "paragraph", "semantic_role": record["semantic_role"], "all": True}
        if record.get("language"):
            target["language"] = record["language"]
        if not record.get("top_level") and record.get("part") == "word/document.xml":
            target["part"] = "word/document.xml"
        return target
    target = {"type": "paragraph", "role": record["role"], "all": True}
    if record.get("module"):
        target["module"] = record["module"]
    if record.get("heading_level"):
        target["level"] = record["heading_level"]
    elif record.get("toc_level"):
        target["level"] = record["toc_level"]
    for field in ("semantic_role", "language"):
        if record.get(field):
            target[field] = record[field]
    if record["role"] == "table_text" or (
        not record.get("top_level") and record.get("part") == "word/document.xml"
    ):
        target["part"] = "word/document.xml"
    if record["role"] == "caption":
        match = re.match(r"\s*(图|表|Figure|Fig\.|Table)", record["text"], re.I)
        if match:
            target["contains"] = match[1]
    elif record.get("module") == "cover" and record.get("semantic_role") == "cover_body":
        if record.get("text", "").strip():
            target["text"] = record["text"]
    return target


def _atomic_candidate(target, name, value, evidence):
    action = (FONT | PARA).get(name, "paragraph." + name + ".set")
    if name.endswith("indent"):
        if value["value"] < 0:
            if name != "first_line_indent":
                raise FormatError(
                    "Negative effective indent cannot be represented by this operation"
                )
            action = "paragraph.hanging_indent.set"
            value = {**value, "value": -value["value"]}
        params = value
    else:
        params = value if name == "line_spacing" else {"value": value}
    return {"target": target, "action": action, "params": params, "evidence": evidence}


def _expanded_paragraph_evidence(pr):
    """Do not hide unknown attributes or malformed clear entries in known tags."""
    unknown, malformed = set(), set()
    for tag in ("contextualSpacing", "snapToGrid", "mirrorIndents", "tabs"):
        node = pr.find(qn("w:" + tag))
        if node is None:
            continue
        for attr in node.attrib:
            if tag == "tabs" or attr != qn("w:val"):
                unknown.add(tag + "@" + attr.split("}")[-1])
        if tag != "tabs":
            if node.get(qn("w:val"), "1") not in {"0", "1", "false", "true", "on", "off"}:
                malformed.add(tag)
            if len(node):
                unknown.update(tag + "/" + child.tag.split("}")[-1] for child in node)
            continue
        seen = set()
        for stop in node:
            if stop.tag != qn("w:tab"):
                unknown.add("tabs/" + stop.tag.split("}")[-1])
                continue
            unknown.update("tabs/tab@" + attr.split("}")[-1] for attr in stop.attrib
                           if attr not in {qn("w:val"), qn("w:pos"), qn("w:leader")})
            if len(stop):
                unknown.update("tabs/tab/" + child.tag.split("}")[-1] for child in stop)
            try:
                raw = stop.get(qn("w:pos"))
                if raw is None or not re.fullmatch(r"[+-]?\d+", raw):
                    raise FormatError("Malformed tab position")
                position = int(raw)
                if position in seen:
                    raise FormatError("Duplicate tab position")
                seen.add(position)
                alignment = stop.get(qn("w:val"))
                # Clear entries have no effective stop but still require valid
                # raw evidence before a profile may claim complete migration.
                REGISTRY["paragraph.tabs.set"].validator({"value": [{
                    "alignment": "left" if alignment == "clear" else alignment,
                    "position": position, "unit": "twips", "leader": stop.get(qn("w:leader"), "none")}]})
            except (FormatError, TypeError, ValueError):
                malformed.add("tabs")
    return unknown, malformed


def template_profile(path):
    from analyze_docx import analyze_docx

    from .doc_loader import SUPPORTED_WORD_SUFFIXES

    source = Path(path).resolve()
    if source.suffix.lower() not in SUPPORTED_WORD_SUFFIXES:
        raise FormatError(
            "Formatting samples must be DOCX, DOTX, DOC, DOT, or WPS", "unsupported"
        )
    analysis = analyze_docx(source)
    if analysis["package"]["ooxml_conformance"] == "strict":
        raise FormatError(
            "Convert Strict OOXML to Transitional before extracting an executable profile",
            "unsupported",
        )
    profile = _profile(
        {"kind": "template", "path": str(source), "sha256": analysis["source"]["sha256"]}
    )
    document = _template_document(source)
    index = DocumentIndex(document)
    # Use the same effective readers as inspect, rather than inferred_spec's
    # representative paragraph or first-section heuristics.
    records = index.public()
    usable_widths = [
        s.page_width.mm - s.left_margin.mm - s.right_margin.mm
        for s in document.sections
        if s.page_width is not None and s.left_margin is not None and s.right_margin is not None
    ]
    usable_width_mm = min(usable_widths, default=150.0)
    groups = defaultdict(list)
    citation_groups = defaultdict(list)
    keyword_separator_groups = defaultdict(list)
    citation_reader = CitationReader(index)
    snapshot = []
    unknown = set()
    malformed = set()
    for record in records:
        if record["kind"] != "paragraph" or record["part"] != "word/document.xml":
            continue
        p = index.elements[record["id"]]
        marks = citation_reader.marks(record["id"])
        if marks:
            target = _selector(record)
            citation_groups[json_hash(target)].extend((target, record["id"], mark) for mark in marks)
        if record.get("semantic_role") == "keywords":
            spans = keyword_separator_spans(record["text"])
            if spans:
                target = _selector(record)
                keyword_separator_groups[json_hash(target)].extend(
                    (target, record["id"], start, end, sep) for start, end, sep in spans
                )
        values = {n: index.font_values(record["id"], n) for n in FONT_TAGS}
        values.update({n: read_paragraph(document, p, n) for n in PARAGRAPH_TAGS})
        values["keyword_separator"] = keyword_separators(record["text"])
        snapshot.append(
            {
                **record,
                "format": values,
                "direct_pPr": str(p.pPr.xml) if p.pPr is not None else None,
                "direct_rPr": [str(r.rPr.xml) for r in p.iter(qn("w:r")) if r.rPr is not None],
                **citation_evidence(p, marks, record["text"]),
            }
        )
        covered = defaultdict(int)
        controls = {run for mark in marks for run in mark.controls}
        for mark in marks:
            for run, start, end in mark.slices:
                covered[run] += end - start
        properties = [(pr, False) for pr in [*ppr_sources(document, p), *rpr_sources(document, p)]]
        for run in p.iter(qn("w:r")):
            citation_only = run in controls or covered[run] and covered[run] == sum(
                len(node.text or "") for node in run.findall(qn("w:t"))
            )
            properties.extend((pr, citation_only) for pr in rpr_sources(document, p, run))
        for pr, citation_only in properties:
            if pr is None:
                continue
            known = {
                "pStyle",
                "rStyle",
                "rFonts",
                "sz",
                "szCs",
                "b",
                "bCs",
                "i",
                "iCs",
                "color",
                "jc",
                "spacing",
                "ind",
                "keepNext",
                "keepLines",
                "pageBreakBefore",
                "widowControl",
                "contextualSpacing",
                "snapToGrid",
                "mirrorIndents",
                "tabs",
                "sectPr",
                "outlineLvl",
                "lang",
                "noProof",
                "numPr",
                "rPr",
            }
            if citation_only:
                known.add("vertAlign")
            unknown.update(n.tag.split("}")[-1] for n in pr if n.tag.split("}")[-1] not in known)
            expanded_unknown, expanded_malformed = _expanded_paragraph_evidence(pr)
            unknown.update(expanded_unknown)
            malformed.update(expanded_malformed)
        if record.get("unsupported_container"):
            continue
        if not record.get("text", "").strip():
            # Empty abstract placeholders often retain the preceding title's
            # formatting. Record it, but require a decision before treating it
            # as evidence for actual abstract prose.
            if record.get("semantic_role") != "abstract_body":
                continue
            _issue(
                profile,
                "Empty abstract placeholder requires body-format interpretation",
                target=_selector(record),
                anchor=record["id"],
                observed=values,
            )
            continue
        selected = _selector(record)
        groups[json_hash(selected)].append((selected, record, values))
        if record.get("semantic_role") in {"keywords", "abstract_inline"}:
            from .spec import semantic_text_ranges

            ranges = semantic_text_ranges(record["text"], record.get("semantic_role"))
            if ranges:
                # Character formats of the label and content have independent
                # evidence. In particular a bold label says nothing about values.
                for segment, (start, end) in ranges.items():
                    if start == end:
                        _issue(
                            profile,
                            f"Empty {record['semantic_role']} segment has no sample font evidence",
                            target={**selected, "type": "text_range", "segment": segment},
                        )
                        continue
                    segment_target = {**selected, "type": "text_range", "segment": segment}
                    segment_values = {
                        name: index.font_values(record["id"], name, start, end)
                        for name in FONT_TAGS
                    }
                    groups[json_hash(segment_target)].append(
                        (segment_target, record, segment_values)
                    )
    for group in groups.values():
        target = group[0][0]
        for name in list(FONT_TAGS) + list(PARAGRAPH_TAGS):
            # Absence of numId=0 is not an instruction to delete target numbering.
            if name == "numbering_suppressed":
                continue
            if name == "outline_level" and target.get("role") == "heading":
                continue
            if target["type"] == "text_range" and name not in FONT_TAGS:
                continue
            if (
                target.get("semantic_role") in {"keywords", "abstract_inline"}
                and target["type"] == "paragraph"
                and name in FONT_TAGS
            ):
                continue
            # first-line is the signed offset; the opposite zero is redundant.
            if name == "hanging_indent":
                continue
            variants = defaultdict(list)
            raw = {}
            for _, record, values in group:
                value = values[name]
                if name in FONT_TAGS:
                    if len(value) != 1:
                        value = {"mixed": value}
                    else:
                        value = value[0]
                key = json_hash(value)
                raw[key] = value
                variants[key].append(
                    {"anchor": record["id"], "style_id": record.get("style_id"), "confidence": 1.0}
                )
            choices = []
            unrepresentable = []
            overflow = False
            if name == "first_line_indent":
                for _, _, values in group:
                    indent = values[name]
                    if indent and indent.get("value", 0) > 0:
                        if indent.get("unit") == "mm":
                            extent = indent["value"]
                        else:
                            sizes = [
                                v for v in values["font_size_pt"] if isinstance(v, (int, float))
                            ]
                            extent = pt_to_mm(indent["value"] * max(sizes, default=0))
                        overflow = overflow or extent >= usable_width_mm
            for key, evidence in variants.items():
                value = raw[key]
                if value is None:
                    unrepresentable.append({"value": None, "evidence": evidence})
                    continue
                try:
                    candidate = _atomic_candidate(target, name, value, evidence)
                    candidate["params"] = REGISTRY[candidate["action"]].validator(
                        candidate["params"]
                    )
                    choices.append(candidate)
                except (FormatError, TypeError, KeyError):
                    unrepresentable.append({"value": value, "evidence": evidence})
            if overflow:
                _issue(
                    profile,
                    "Sample indent exceeds usable page width; review before migration",
                    target=target,
                    property=name,
                    candidates=choices,
                    observed=unrepresentable,
                )
            elif len(choices) == 1 and not unrepresentable:
                _rule(profile, choices[0])
            else:
                _issue(
                    profile,
                    "Nonuniform or unrepresentable effective sample formatting",
                    target=target,
                    property=name,
                    candidates=choices,
                    observed=unrepresentable,
                )
    for group in citation_groups.values():
        group_target = group[0][0]
        evidence = defaultdict(list)
        for _, anchor, mark in group:
            evidence[mark.display].append({"anchor": anchor, "confidence": 1.0, **mark.evidence()})
        candidates = [
            {"target": group_target, "action": "citation.display.set", "params": {"value": value},
             "evidence": items}
            for value, items in evidence.items() if value in DISPLAY_VALUES
        ]
        if len(evidence) == len(candidates) == 1:
            _rule(profile, candidates[0])
        else:
            _issue(profile, "Sample citations have mixed or unsupported display formatting",
                   target=group_target, property="citation_display", candidates=candidates,
                   observed=[item for items in evidence.values() for item in items])
    for group in keyword_separator_groups.values():
        group_target = group[0][0]
        evidence = defaultdict(list)
        for _, anchor, start, end, sep in group:
            evidence[sep].append(
                {
                    "anchor": anchor,
                    "start": start,
                    "end": end,
                    "separator": sep,
                    "confidence": 1.0,
                }
            )
        candidates = [
            {
                "target": group_target,
                "action": "keywords.separator.set",
                "params": {"value": value},
                "evidence": items,
            }
            for value, items in evidence.items()
            if value in KEYWORD_SEPARATORS
        ]
        if len(evidence) == len(candidates) == 1:
            _rule(profile, candidates[0])
        else:
            _issue(
                profile,
                "Sample keywords have mixed or unsupported separators",
                target=group_target,
                property="keyword_separator",
                candidates=candidates,
                observed=[item for items in evidence.values() for item in items],
            )
    for section in analysis["document"]["sections"]:
        target = {"type": "section", "number": section["index"]}
        values = {k: section.get(k) for k in ("width_mm", "height_mm", "orientation")}
        for key, value in section["margins_mm"].items():
            name = {
                "header": "header_distance_mm",
                "footer": "footer_distance_mm",
                "gutter": "gutter_mm",
            }.get(key, "margin_" + key + "_mm")
            values[name] = value
        for name, value in values.items():
            if value is not None:
                _rule(
                    profile,
                    {
                        "target": target,
                        "action": PAGE[name],
                        "params": {"value": value},
                        "evidence": [{"anchor": f"section:{section['index']}", "confidence": 1.0}],
                    },
                )
        _rule(
            profile,
            {
                "target": target,
                "action": "header.first_page_different.set",
                "params": {"value": section["title_page"]},
                "evidence": [{"anchor": f"section:{section['index']}", "confidence": 1.0}],
            },
        )
        if section["columns"] != 1 or section["page_numbering"]:
            _issue(
                profile,
                "Section columns or page numbering require explicit configuration",
                section=section,
            )
        if section["section_type"] != "nextPage":
            _issue(
                profile, "Sample section boundary type requires explicit review", section=section
            )
    for i, section in enumerate(document.sections, 1):
        represented = {
            "pgSz",
            "pgMar",
            "titlePg",
            "headerReference",
            "footerReference",
            "type",
            "cols",
            "pgNumType",
        }
        extra = sorted({n.tag.split("}")[-1] for n in section._sectPr} - represented)
        if extra:
            _issue(
                profile,
                "Additional section layout properties require explicit review",
                anchor=f"section:{i}",
                properties=extra,
            )
    _rule(
        profile,
        {
            "target": {"type": "document"},
            "action": "header.odd_even_different.set",
            "params": {"value": document.settings.odd_and_even_pages_header_footer},
            "evidence": [{"anchor": "word/settings.xml#evenAndOddHeaders", "confidence": 1.0}],
        },
    )
    # Table readers can safely represent alignment and repeated header rows.
    # Group non-cover body tables so uniform sample table properties apply to all body tables.
    table_records = [r for r in records if r["kind"] == "table"]
    cover_tables = [r for r in table_records if r.get("module") == "cover"]
    body_tables = [r for r in table_records if r.get("module") != "cover"]
    for record in cover_tables:
        ordinal = int(record["id"][1:]) + 1
        for action in TABLE_DIRECT_ACTIONS:
            cap = REGISTRY[action]
            value = cap.reader(index, index.ref(record["id"]), cap)
            try:
                _rule(
                    profile,
                    {
                        "target": {"type": "table", "ordinal": ordinal},
                        "action": action,
                        "params": {"value": value},
                        "evidence": [{"anchor": record["id"], "confidence": 1.0}],
                    },
                )
            except FormatError:
                _issue(
                    profile,
                    "Table property requires explicit interpretation",
                    property=action,
                    anchor=record["id"],
                )
        for action in TABLE_ENABLE_ONLY_ACTIONS:
            cap = REGISTRY[action]
            applicable, enabled = _normalize_table_reader_value(
                action, cap.reader(index, index.ref(record["id"]), cap)
            )
            if applicable and enabled:
                _rule(
                    profile,
                    {
                        "target": {"type": "table", "ordinal": ordinal},
                        "action": cap.action,
                        "params": {"value": True},
                        "evidence": [{"anchor": record["id"], "confidence": 1.0}],
                    },
                )
        _issue(
            profile,
            "Table borders, widths, styles and cell geometry require review",
            anchor=record["id"],
        )
    if body_tables:
        body_table_target = (
            {"type": "table", "module": None, "all": True}
            if cover_tables
            else {"type": "table", "all": True}
        )
        for action in BODY_TABLE_ACTIONS:
            cap = REGISTRY[action]
            variants = defaultdict(list)
            raw_vals = {}
            unrepresentable = []
            enable_only = action in TABLE_ENABLE_ONLY_ACTIONS
            for record in body_tables:
                applicable, value = _normalize_table_reader_value(
                    action, cap.reader(index, index.ref(record["id"]), cap)
                )
                if not applicable:
                    continue
                if enable_only and not value:
                    key = json_hash(False)
                    raw_vals[key] = False
                    variants[key].append({"anchor": record["id"], "confidence": 1.0})
                    continue
                try:
                    validated = cap.validator({"value": value})
                    key = json_hash(validated)
                    raw_vals[key] = validated
                    variants[key].append({"anchor": record["id"], "confidence": 1.0})
                except FormatError:
                    unrepresentable.append({"anchor": record["id"], "value": value})
            if not variants and not unrepresentable:
                continue
            if unrepresentable:
                for item in unrepresentable:
                    _issue(
                        profile,
                        "Table property requires explicit interpretation",
                        property=action,
                        anchor=item["anchor"],
                    )
            elif len(variants) == 1:
                only_key = next(iter(variants))
                if enable_only and raw_vals[only_key] is False:
                    pass
                else:
                    _rule(
                        profile,
                        {
                            "target": copy.deepcopy(body_table_target),
                            "action": action,
                            "params": raw_vals[only_key],
                            "evidence": variants[only_key],
                        },
                    )
            else:
                choices = [
                    {
                        "target": copy.deepcopy(body_table_target),
                        "action": action,
                        "params": raw_vals[k],
                        "evidence": ev,
                    }
                    for k, ev in variants.items()
                    if not (enable_only and raw_vals[k] is False)
                ]
                _issue(
                    profile,
                    "Nonuniform sample body table formatting",
                    target=copy.deepcopy(body_table_target),
                    property=action,
                    candidates=choices,
                )
        for record in body_tables:
            _issue(
                profile,
                "Table borders, widths, styles and cell geometry require review",
                anchor=record["id"],
            )
    _issue(
        profile,
        "Map header/footer content, formatting and fields explicitly, including empty variants; sample-specific text is not copied",
        fields=analysis["document"]["fields"],
        headers_footers=analysis["document"]["headers_footers"],
    )
    for feature in analysis["unsupported"]:
        _issue(
            profile,
            "Detected sample feature requires review or a supported explicit operation",
            feature=feature,
        )
    for feature in ("footnotes", "endnotes", "comments"):
        if analysis["features"].get(feature):
            _issue(
                profile,
                "Sample annotation formatting is recorded but not automatically migrated",
                feature=feature,
            )
    if unknown:
        _issue(
            profile,
            "Additional direct or inherited OOXML properties are recorded but not automatically migrated",
            properties=sorted(unknown),
        )
    if malformed:
        _issue(profile, "Malformed paragraph settings require explicit interpretation before migration",
               properties=sorted(malformed))
    used_ids = {r.get("style_id") for r in snapshot}
    used_styles = [s for s in document.styles if s.style_id in used_ids]
    if any(s.element.find(".//" + qn("w:numPr")) is not None for s in used_styles) or any(
        index.elements[r["id"]].find("./" + qn("w:pPr") + "/" + qn("w:numPr")) is not None
        for r in snapshot
    ):
        from .numbering import effective_numbering, extract_heading_scheme

        for record in snapshot:
            if record.get("role") == "heading" and record.get("module") != "chapters":
                if effective_numbering(document, index.elements[record["id"]]) is not None:
                    _issue(
                        profile,
                        "Numbered module heading requires an explicit numbering rule or preservation decision",
                        target_id=record["id"],
                        text=record.get("text", ""),
                    )

        try:
            scheme = extract_heading_scheme(index)
            if scheme:
                _rule(
                    profile,
                    {
                        "target": {"type": "document"},
                        "action": "heading.scheme.configure",
                        "params": scheme,
                        "evidence": [{"anchor": "word/numbering.xml", "confidence": 1.0}],
                    },
                )
            # Other lists and level geometry are recorded, never presumed migrated.
            _issue(
                profile,
                "Review non-heading numbering and level indentation/font properties",
                numbering=analysis["document"]["numbering"],
            )
        except FormatError as exc:
            _issue(profile, str(exc), numbering=analysis["document"]["numbering"])
    profile["snapshot"] = {
        "paragraphs": snapshot,
        "styles": analysis["styles"],
        "used_style_ids": sorted(used_ids),
        "sections": analysis["document"]["sections"],
        "document": analysis["document"],
        "features": analysis["features"],
        "package": analysis["package"],
        "styles_xml": str(document.styles.element.xml),
        "settings_xml": str(document.settings.element.xml),
        "sections_xml": [str(s._sectPr.xml) for s in document.sections],
        "section_state": [r for r in records if r["kind"] == "section"],
        "modules": analysis["inferred_spec"].get("document_structure", {}),
        "structure_contract": extract_template_structure(document),
    }
    profile["coverage"] = {
        "represented_rules": len(profile["rules"]),
        "unresolved": len(profile["issues"]),
        "sections": len(document.sections),
        "paragraphs": len(snapshot),
        "policy": "Uniform effective role properties only; mixed values and special structures require resolution",
    }
    validate_profile_source(profile["source"])
    return profile


def validate_profile(profile):
    require_keys(
        profile,
        {"schema_version", "kind", "source", "rules", "issues", "coverage", "snapshot"},
        {"schema_version", "kind", "source", "rules", "issues"},
        "profile",
    )
    if profile["schema_version"] != "1.0" or profile["kind"] != "word-format-profile":
        raise FormatError("Unsupported profile version")
    validate_profile_source(profile["source"])
    if not isinstance(profile["rules"], list) or not isinstance(profile["issues"], list):
        raise FormatError("Profile rules and issues must be arrays")
    identifiers = set()
    for item in profile["rules"] + profile["issues"]:
        if not isinstance(item, dict):
            raise FormatError("Profile rules and issues must be objects")
        identifier = text_value(item.get("id"), "profile item ID")
        if identifier in identifiers:
            raise FormatError("Duplicate profile item ID")
        identifiers.add(identifier)
    for rule in profile["rules"]:
        require_keys(
            rule,
            {"id", "target", "action", "params", "evidence"},
            {"id", "target", "action", "params", "evidence"},
            "profile rule",
        )
        text_value(rule["action"], "profile action")
        cap = REGISTRY.get(rule["action"])
        if cap is None:
            raise FormatError("Unregistered profile action", "unsupported")
        if not isinstance(rule["target"], dict) or rule["target"].get("type") not in cap.targets:
            raise FormatError("Invalid profile rule target", "unsupported")
        cap.validator(rule["params"])
        if not isinstance(rule["evidence"], list) or not rule["evidence"]:
            raise FormatError("Profile rules require evidence")
        for evidence in rule["evidence"]:
            if not isinstance(evidence, dict):
                raise FormatError("Rule evidence must be an object")
            text_value(evidence.get("anchor"), "evidence anchor")
            number(evidence.get("confidence"), 0, 1, "evidence confidence")
    for issue in profile["issues"]:
        text_value(issue.get("reason"), "issue reason")
    for key in ("coverage", "snapshot"):
        if key in profile and not isinstance(profile[key], dict):
            raise FormatError(f"Profile {key} must be an object")


def validate_profile_source(source):
    require_keys(source, {"kind", "path", "sha256"}, {"kind", "path", "sha256"}, "profile source")
    if source["kind"] not in {"requirements", "template"}:
        raise FormatError("Profile source kind must be requirements or template")
    path = Path(text_value(source["path"], "profile source path"))
    if not path.is_absolute() or not re.fullmatch(
        r"[0-9a-f]{64}", text_value(source["sha256"], "source SHA-256")
    ):
        raise FormatError("Profile source requires an absolute path and SHA-256")
    if not path.is_file() or sha256(path) != source["sha256"]:
        raise FormatError("Profile source changed or is missing; extract a fresh profile")


def profile_plan(
    input_path,
    destination,
    profile,
    *,
    resolutions=None,
    mapping=None,
    request_text="",
    match_structure=False,
    flexible_chapters=False,
):
    from .api import build_plan
    from .selectors import resolve_targets

    validate_profile(profile)
    source = Path(profile["source"]["path"]).resolve()
    target_path = source_path(input_path)
    target_hash = sha256(target_path)
    output = output_path(target_path, destination)
    if output == source or (output.exists() and output.samefile(source)):
        raise FormatError("Output must not overwrite the profile source")
    resolutions = {} if resolutions is None else resolutions
    mapping = {} if mapping is None else mapping
    require_keys(mapping, {"sections", "rules", "preserve"}, label="mapping")
    if not isinstance(resolutions, dict):
        raise FormatError("Resolutions must map issue IDs to explicit decisions")
    unknown = set(resolutions) - {i["id"] for i in profile["issues"]}
    if unknown:
        raise FormatError(f"Unknown resolution IDs: {sorted(unknown)}")
    rules = copy.deepcopy(profile["rules"])
    pending = []
    structure_contract = None
    if match_structure:
        structure_result = check_template_structure(
            target_path, profile, flexible_chapters=flexible_chapters
        )
        structure_contract = structure_result["contract"]
        if structure_result["status"] != "passed":
            pending.append(
                {
                    "id": "template-structure",
                    "reason": "Author the draft with exactly the sample's parts before formatting; mapping.preserve cannot waive structural differences",
                    "structure": structure_result,
                }
            )
    decisions = []
    superseded_by_resolution = {}
    for issue in profile["issues"]:
        resolution = resolutions.get(issue["id"])
        if resolution is None:
            pending.append(issue)
            continue
        require_keys(
            resolution,
            {"decision", "reason", "candidate", "rules"},
            {"decision", "reason"},
            "resolution",
        )
        text_value(resolution["reason"], "resolution reason")
        decision = resolution["decision"]
        if decision == "choose":
            candidate = resolution.get("candidate")
            choices = issue.get("candidates", [])
            if (
                isinstance(candidate, bool)
                or not isinstance(candidate, int)
                or not 0 <= candidate < len(choices)
            ):
                raise FormatError("Resolution candidate must be a valid zero-based index")
            additions = [choices[candidate]]
        elif decision == "replace":
            additions = resolution.get("rules")
            if not isinstance(additions, list) or not additions:
                raise FormatError("Replacement resolution requires nonempty rules")
        elif decision == "ignore":
            additions = []
        else:
            raise FormatError("Resolution decision must be choose, replace or ignore")
        for i, addition in enumerate(additions):
            require_keys(
                addition,
                {"id", "action", "target", "params", "evidence"},
                {"action", "target", "params"},
                "resolution rule",
            )
            if decision == "replace" and isinstance(addition.get("target"), dict):
                superseded_by_resolution[(addition["action"], json_hash(addition["target"]))] = (
                    issue["id"],
                    resolution["reason"],
                )
            rules.append(
                {
                    **addition,
                    "id": f"{issue['id']}-resolved-{i + 1}",
                    "evidence": issue.get("evidence", [])
                    or [{"issue_id": issue["id"], "resolution": resolution}],
                }
            )
        decisions.append({"issue": issue, "resolution": resolution})
    document = Document(target_path)
    index = DocumentIndex(document)
    section_count = profile.get("coverage", {}).get("sections", 0)
    sections = mapping.get("sections", {})
    if not isinstance(sections, dict):
        raise FormatError("mapping.sections must be an object")
    if set(sections) - {str(i) for i in range(1, section_count + 1)}:
        raise FormatError("mapping.sections contains unknown sample section numbers")
    for target_number in sections.values():
        number(target_number, 1, len(document.sections), "target section number", True)
    if section_count > 1 and set(sections) != {str(i) for i in range(1, section_count + 1)}:
        pending.append(
            {
                "id": "section-mapping",
                "reason": "Map every sample section explicitly using mapping.sections",
                "sample_sections": section_count,
                "target_sections": len(document.sections),
            }
        )
    preserve = mapping.get("preserve", {})
    if not isinstance(preserve, dict):
        raise FormatError("mapping.preserve must map target paragraph IDs to reasons")
    for oid, reason in preserve.items():
        if index.records.get(oid, {}).get("kind") != "paragraph":
            raise FormatError("Unknown preserved target paragraph ID")
        text_value(reason, "preserved paragraph reason")
    operations, matched = [], []
    preserved_rules = []
    rule_mapping = mapping.get("rules", {})
    if not isinstance(rule_mapping, dict) or set(rule_mapping) - {r["id"] for r in rules}:
        raise FormatError("mapping.rules contains unknown rule IDs")
    for rule in rules:
        cap = REGISTRY.get(rule.get("action"))
        if cap is None:
            raise FormatError("Unregistered profile action", "unsupported")
        params = cap.validator(rule["params"])
        target = copy.deepcopy(rule_mapping.get(rule["id"], rule["target"]))
        if not isinstance(target, dict):
            raise FormatError("Rule target mapping must be an object")
        if isinstance(target, dict) and set(target) == {"preserve"}:
            text_value(target["preserve"], "preserved rule reason")
            preserved_rules.append({"rule": rule, "reason": target["preserve"]})
            continue
        if (
            rule["id"] not in rule_mapping
            and "-resolved-" not in str(rule["id"])
            and (cap.action, json_hash(target)) in superseded_by_resolution
        ):
            issue_id, reason = superseded_by_resolution[(cap.action, json_hash(target))]
            preserved_rules.append(
                {"rule": rule, "reason": f"Superseded by resolution {issue_id}: {reason}"}
            )
            continue
        if (
            rule["id"] not in rule_mapping
            and target.get("type") == "section"
            and "number" in target
            and str(target["number"]) in sections
        ):
            target["number"] = sections[str(target["number"])]
        if rule["id"] not in rule_mapping and any(
            e.get("confidence", 1) < 1 for e in rule.get("evidence", [])
        ):
            pending.append(
                {
                    "id": rule["id"],
                    "reason": "Low-confidence evidence requires an explicit mapping.rules decision",
                    "evidence": rule["evidence"],
                }
            )
            continue
        try:
            refs = resolve_targets(index, target, cap.targets)
        except FormatError as exc:
            pending.append(
                {
                    "id": rule["id"],
                    "reason": str(exc),
                    "target": target,
                    "evidence": rule.get("evidence", []),
                }
            )
            continue
        if target["type"] in {"paragraph", "text_range"} and any(ref["id"] in preserve for ref in refs):
            refs = [ref for ref in refs if ref["id"] not in preserve]
            if not refs:
                preserved_rules.append({"rule": rule, "reason": "All matched paragraphs are explicitly preserved"})
                continue
            target = {**target, "ids": list(dict.fromkeys(ref["id"] for ref in refs))}
        operations.append(
            {"id": rule["id"], "action": cap.action, "target": target, "params": params}
        )
        matched.append(
            {
                "rule_id": rule["id"],
                "target_ids": [r["id"] for r in refs],
                "evidence": rule.get("evidence", []),
            }
        )
    if profile["source"]["kind"] == "template":
        covered = {oid for m in matched for oid in m["target_ids"]}
        uncovered = [
            r["id"]
            for r in index.records.values()
            if r["kind"] == "paragraph"
            and r["part"] == "word/document.xml"
            and r.get("text", "").strip()
            and r["id"] not in covered
            and r["id"] not in preserve
        ]
        if uncovered:
            pending.append(
                {
                    "id": "target-coverage",
                    "reason": "Target paragraphs have no sample role; map rules explicitly or document preservation in mapping.preserve",
                    "target_ids": uncovered,
                }
            )
    context = {
        "source": profile["source"],
        "profile_sha256": json_hash(profile),
        "coverage": profile.get("coverage", {}),
        "mapping": matched,
        "decisions": decisions,
        "preserved_rules": preserved_rules,
        "preserved_targets": preserve,
    }
    # Object coverage alone is not proof that every font/paragraph property was
    # specified. Expose exactly which actions the plan will check per object.
    property_coverage = defaultdict(set)
    for operation, match in zip(operations, matched):
        for oid in match["target_ids"]:
            segment = operation["target"].get("segment", "paragraph")
            property_coverage[oid].add(segment + ":" + operation["action"])
    context["coverage"] = {
        **context["coverage"],
        "target_properties": {oid: sorted(actions) for oid, actions in property_coverage.items()},
        "target_property_policy": "Only listed properties are verified; unresolved evidence requires decisions",
    }
    if structure_contract is not None:
        context["structure_contract"] = structure_contract
    if pending:
        return {
            "schema_version": "1.0",
            "kind": "word-format-profile-review",
            "status": "needs_clarification",
            "issues": pending,
            "profile_context": context,
            "note": "No executable plan was generated; resolve issues or supply explicit target mappings",
        }
    if not operations:
        raise FormatError("Profile has no executable formatting rules", "needs_clarification")
    if sha256(target_path) != target_hash:
        raise FormatError("Target changed during profile matching; inspect and plan again")
    request = {
        "origin": "direct",
        "operations": operations,
        "request_text": request_text,
        "profile_context": context,
    }
    return build_plan(input_path, destination, request)


def template_structure_contract(profile, *, flexible_chapters=False):
    """Read authority again; stale or edited snapshots cannot redefine its parts."""
    validate_profile_source(profile["source"])
    if profile["source"]["kind"] != "template":
        raise FormatError("Exact thesis structure requires a template profile")
    contract = extract_template_structure(_template_document(Path(profile["source"]["path"])))
    recorded = profile.get("snapshot", {}).get("structure_contract")
    if recorded is not None and recorded != contract:
        raise FormatError("Template structure snapshot changed; extract a fresh profile")
    if flexible_chapters:
        contract = {**contract, "flexible_chapters": True}
    return contract


def check_template_structure(input_path, profile, *, flexible_chapters=False):
    """Read-only preflight/final check for drafts authored from a sample."""
    validate_profile(profile)
    target = source_path(input_path)
    target_hash = sha256(target)
    contract = template_structure_contract(profile, flexible_chapters=flexible_chapters)
    result = compare_template_structure(Document(target), contract)
    validate_profile_source(profile["source"])
    if sha256(target) != target_hash:
        raise FormatError("Draft changed during structure checking; inspect and check again")
    return {
        "kind": "word-template-structure-check",
        "source": copy.deepcopy(profile["source"]),
        "target": {"path": str(target), "sha256": target_hash},
        "contract": contract,
        **result,
    }
