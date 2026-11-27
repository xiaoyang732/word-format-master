#!/usr/bin/env python3
"""Shared document-module detection and ordering rules.

This module deliberately contains no DOCX writes.  XML analysis, DOCX style
application, and verification all use the same marker vocabulary so a module
cannot be extracted under one name and validated under another.
"""

from __future__ import annotations

import re
from typing import Any, Iterable

_ABSTRACT_LABEL_RE = r"(?:摘\s*要|中文摘要|英文摘要|内容摘要|提\s*要|abstracts?)"
_KEYWORDS_LABEL_RE = r"(?:关\s*键\s*词|主\s*题\s*词|key\s*words?|index\s+terms?)"

MODULE_MARKERS = {
    "declaration": re.compile(
        r"^\s*(?:(?:本科|学士|硕士|博士)?(?:学位|毕业)?(?:论文|设计)(?:[（(](?:设计|论文)[）)])?)?\s*"
        r"(?:(?:诚信|原创性|独创性|学术诚信|郑重)\s*(?:声明|承诺书)|"
        r"(?:版权使用|使用)?授权书|声明与授权|授权声明|诚信承诺|承诺书|声明)\s*$",
        re.I,
    ),
    "abstract": re.compile(
        rf"^\s*(?:[【\[]\s*{_ABSTRACT_LABEL_RE}\s*[】\]]\s*(?:[:：]\s*)?.*|{_ABSTRACT_LABEL_RE}(?:\s*[:：].*)?)$",
        re.I,
    ),
    "keywords": re.compile(
        rf"^\s*(?:[【\[]\s*{_KEYWORDS_LABEL_RE}\s*[】\]]\s*(?:[:：]\s*)?.*|{_KEYWORDS_LABEL_RE}(?:\s*[:：].*)?)$",
        re.I,
    ),
    "toc": re.compile(r"^\s*(?:目\s*录|目\s*次|table\s+of\s+contents|contents)\s*$", re.I),
    "references": re.compile(
        r"^\s*(?:参考文献|参考资料|引用文献|references|bibliography|works\s+cited)\s*$",
        re.I,
    ),
    "acknowledgements": re.compile(
        r"^\s*(?:致\s*谢|谢\s*辞|后\s*记|acknowledg(?:e)?ments?)\s*$",
        re.I,
    ),
    "appendix": re.compile(
        r"^\s*(?:附\s*录|appendix)(?:\s*[A-Z0-9一二三四五六七八九十]+(?:[\s:：、].*)?)?\s*$",
        re.I,
    ),
    "symbols": re.compile(
        r"^\s*(?:主要符号(?:对照)?表|符号(?:与|及)?缩略语说明|符号说明|缩略语(?:对照)?表|"
        r"符号表|术语表|symbols?|abbreviations?|nomenclature|glossary)\s*$",
        re.I,
    ),
}


def _prefixed_ranges(text: str, core_pattern: str) -> dict[str, tuple[int, int]] | None:
    bracket_match = re.match(
        rf"^\s*(?P<label>[【\[]\s*{core_pattern}\s*[】\]])\s*(?P<colon>[:：])?",
        text,
        re.I,
    )
    plain_match = (
        None
        if bracket_match
        else re.match(
            rf"^\s*(?P<label>{core_pattern})\s*(?P<colon>[:：])?",
            text,
            re.I,
        )
    )
    match = bracket_match or plain_match
    if not match:
        return None
    # Unbracketed labels with trailing text must use a colon so prose like
    # "Abstract classes in Java" or "Keywords in C" is never split as a label.
    remainder = text[match.end() :]
    if plain_match and not match.group("colon") and remainder.strip():
        return None
    label_start = match.start("label")
    label_end = match.end("colon") if match.group("colon") else match.end("label")
    value_start = match.end()
    while value_start < len(text) and text[value_start].isspace():
        value_start += 1
    return {
        "label": (label_start, label_end),
        "value": (value_start, len(text)),
    }


def keyword_label_ranges(text: str) -> dict[str, tuple[int, int]] | None:
    return _prefixed_ranges(text, _KEYWORDS_LABEL_RE)


def abstract_label_ranges(text: str) -> dict[str, tuple[int, int]] | None:
    return _prefixed_ranges(text, _ABSTRACT_LABEL_RE)


def is_inline_abstract(text: str) -> bool:
    ranges = abstract_label_ranges(text)
    return bool(ranges and ranges["value"][0] < ranges["value"][1])

_CHAPTER_RE = re.compile(
    r"^\s*(?:第\s*[一二三四五六七八九十百零〇0-9]+\s*章\s*|\d+(?:[、.．]\s*|\s+))(.+)$"
)
_DECIMAL_SUBHEADING_RE = re.compile(
    r"^\s*(\d+(?:\.\d+){1,5})(?P<sep>[、.．]\s*|\s+|(?=[\u4e00-\u9fffA-Za-z（(【\[]))(?P<title>.+)$"
)
_CN_LEVEL1_RE = re.compile(r"^\s*[一二三四五六七八九十]+、\s*(.+)$")
_CN_LEVEL2_RE = re.compile(r"^\s*[（(][一二三四五六七八九十]+[）)]\s*(.+)$")
_CN_DIGIT_MAP = {
    "一": 1,
    "二": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
}

# Numeric prefixes are common in both headings and ordinary numbered lists.
# Keep the text heuristic conservative so an algorithm step such as
# ``1. scores[c] = ...`` cannot become a chapter heading. Explicit heading
# styles and outline levels are handled before this heuristic and remain
# authoritative.
_CODE_OR_ALGORITHM_RE = re.compile(
    r"(?:[{}\[\];]|\b(?:for|while|if|else|return|import|from|def|class|const|let|var)\b|"
    r"\b[A-Za-z_]\w*\s*(?:\+=|-=|\*=|/=|:=|==|=>|->|=))",
    re.I,
)
_NUMBERED_ACTION_RE = re.compile(
    r"^(?:初始化|遍历|构造(?:\s+|(?=[A-Za-z\u4e00-\u9fff]))|"
    r"调用(?:\s+|(?=[A-Za-z\u4e00-\u9fff]))|返回(?:\s+|(?=[A-Za-z\u4e00-\u9fff]))|"
    r"(?:按|对).{0,40}(?:排序|排列|截取|筛选|返回)|"
    r"依据.{0,40}(?:排序|排列|截取|筛选|返回)|"
    r"根据.{0,40}(?:排序|排列|截取|筛选|返回))"
)
_MEASUREMENT_PREFIX_RE = re.compile(
    r"^\s*\d+(?:\.\d+)?\s*(?:倍(?:行距)?|%|％|毫秒|秒|分钟|小时|"
    r"年|月|日|届|级|"
    r"(?:cm|mm|ms|px)(?![A-Za-z]))",
    re.I,
)
_COMPACT_UNIT_PREFIX_RE = re.compile(
    r"^(?:倍|%|％|万|亿|元|米|厘米|毫米|千米|公里|克|千克|吨|升|毫升|度|摄氏度|"
    r"秒|毫秒|分钟|小时|天|日|月|年|届|级|版|节|章|条|款|项|页|行|字|个|次|种|"
    r"(?:cm|mm|km|kg|mg|ml|ms|px|pt|gb|mb|kb|tb|ghz|mhz|hz|fps|db)(?![A-Za-z]))",
    re.I,
)
_CALENDAR_DATE_PREFIX_RE = re.compile(r"^\s*(?:19|20)\d{2}\s*[年./-]")


def is_measurement_or_date_prefix(text: str) -> bool:
    """Return True when leading digits introduce a date, year, or measurement."""
    return bool(_MEASUREMENT_PREFIX_RE.match(text) or _CALENDAR_DATE_PREFIX_RE.match(text))


def normalized_style_name(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or "")).lower()


def _parse_digit_level(raw: str) -> int | None:
    if raw.isdigit():
        value = int(raw)
        return value if 1 <= value <= 9 else None
    return _CN_DIGIT_MAP.get(raw)


def _valid_heading_title(
    title: str, *, max_len: int = 80, forbid_commas: bool = False
) -> bool:
    if not title or len(title) > max_len:
        return False
    if title[0].isdigit() or title.startswith((".", "．")):
        return False
    if re.search(r"[:：。；;！？!?\t]|\.{2,}|…", title) or title.endswith("."):
        return False
    if forbid_commas and re.search(r"[，,、]", title):
        return False
    if _CODE_OR_ALGORITHM_RE.search(title) or _NUMBERED_ACTION_RE.match(title):
        return False
    return True


def _text_heading_level(text: str) -> int | None:
    if _MEASUREMENT_PREFIX_RE.match(text) or _CALENDAR_DATE_PREFIX_RE.match(text):
        return None
    # Text alone is weaker evidence than an explicit heading style. Chapter
    # summaries, sentences, decimal measurements and TOC lines are not headings.
    decimal_match = _DECIMAL_SUBHEADING_RE.match(text)
    if decimal_match:
        segments = decimal_match.group(1).split(".")
        sep = decimal_match.group("sep")
        title = decimal_match.group("title").strip()
        if any(
            not seg.isdigit()
            or not (1 <= int(seg) <= 99)
            or (len(seg) > 1 and seg.startswith("0"))
            for seg in segments
        ):
            return None
        if not sep and _COMPACT_UNIT_PREFIX_RE.match(title):
            return None
        if _valid_heading_title(
            title, max_len=40 if not sep else 80, forbid_commas=not sep
        ):
            return len(segments)
        return None
    chapter_match = _CHAPTER_RE.match(text)
    if chapter_match:
        title = chapter_match.group(1).strip()
        if _valid_heading_title(title):
            return 1
        return None
    for level, pattern in ((1, _CN_LEVEL1_RE), (2, _CN_LEVEL2_RE)):
        cn_match = pattern.match(text)
        if cn_match:
            title = cn_match.group(1).strip()
            if _valid_heading_title(title, max_len=36, forbid_commas=True):
                return level
            return None
    return None


def heading_level(text: str, style_name: str = "", outline_level: int | None = None) -> int | None:
    if outline_level is not None:
        try:
            level = int(outline_level)
            if 0 <= level <= 8:
                return level + 1
        except (TypeError, ValueError):
            pass
    normalized = normalized_style_name(style_name)
    if (
        normalized in {"title", "subtitle"}
        or normalized.startswith(("toc", "wfmtoc", "目录"))
        or "list" in normalized
        or "caption" in normalized
        or "题注" in normalized
    ):
        return None
    match = re.search(r"(?:heading|标题)([1-9])$", normalized)
    if match:
        return int(match.group(1))
    match = re.search(r"([一二三四五六七八九1-9])级标题$", normalized)
    if match:
        parsed = _parse_digit_level(match.group(1))
        if parsed is not None:
            return parsed
    match = re.search(r"标题([一二三四五六七八九])$", normalized)
    if match:
        return _CN_DIGIT_MAP.get(match.group(1))
    if re.search(r"(?:^|[-_])章标题$", normalized):
        return 1
    if re.search(r"一级节标题$|(?<!二级)(?<!小)节标题$", normalized):
        return 2
    if re.search(r"(?:二级节标题|小节标题|条标题)$", normalized):
        return 3
    if re.search(r"(?:小标题|子标题|次级标题)$", normalized):
        inferred = _text_heading_level(text)
        return inferred if inferred is not None and inferred >= 2 else 2
    return _text_heading_level(text)


def classify_module(text: str, style_name: str = "", outline_level: int | None = None) -> str | None:
    normalized = normalized_style_name(style_name)
    if normalized in {"wfmtocfield", "wfmtocbreak"}:
        return None
    if normalized in {"wfmtocheading"}:
        return "toc"
    if normalized.startswith(("toc", "wfmtoc")):
        return None
    for kind, pattern in MODULE_MARKERS.items():
        if pattern.match(text) or pattern.match(re.sub(r"\s+", "", text)):
            return kind
    if heading_level(text, style_name, outline_level) == 1:
        return "chapters"
    return None


def is_heading_candidate(text: str, style_name: str = "") -> bool:
    normalized = normalized_style_name(style_name)
    if normalized.startswith("heading") or normalized.startswith("标题") or normalized in {"title", "subtitle"}:
        return True
    if heading_level(text, style_name) is not None:
        return True
    return False


def classify_role(text: str, style_name: str = "", *, first: bool = False) -> str:
    normalized = normalized_style_name(style_name)
    if normalized in {"title", "subtitle"}:
        return "title"
    if (
        "keyword" in normalized
        or "关键词" in normalized
        or "主题词" in normalized
        or keyword_label_ranges(text) is not None
    ):
        return "keywords"
    if is_inline_abstract(text):
        return "body"
    if first:
        return "heading"
    if normalized.startswith("heading") or normalized.startswith("标题") or is_heading_candidate(text, style_name):
        return "heading"
    return "body"


def detect_module_spans(paragraphs: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Return ordered module spans for text paragraphs.

    Input items must provide ``index`` and ``text`` and may provide
    ``style_name``/``outline_level``.  Empty paragraphs should be omitted by
    callers because they do not provide reliable semantic anchors.
    """
    items = [item for item in paragraphs if str(item.get("text") or "").strip()]
    if not items:
        return []
    starts: list[tuple[int, str]] = []
    for offset, item in enumerate(items):
        kind = classify_module(
            str(item.get("text") or "").strip(),
            str(item.get("style_name") or ""),
            item.get("outline_level"),
        )
        if kind is None:
            continue
        if kind == "chapters":
            if starts and starts[-1][1] == "chapters":
                continue
        starts.append((offset, kind))
    if not starts:
        starts = [(0, "cover")]
    elif starts[0][0] > 0:
        starts.insert(0, (0, "cover"))
    spans: list[dict[str, Any]] = []
    for pos, (start, kind) in enumerate(starts):
        end = starts[pos + 1][0] - 1 if pos + 1 < len(starts) else len(items) - 1
        first = items[start]
        spans.append({
            "id": kind,
            "kind": kind,
            "repeatable": kind == "chapters",
            "paragraph_start": first.get("index", start),
            "paragraph_end": items[end].get("index", end),
            "heading_text": str(first.get("text") or "").strip(),
            "paragraph_count": end - start + 1,
            "role_counts": {
                role: sum(
                    1
                    for item in items[start : end + 1]
                    if classify_role(
                        str(item.get("text") or "").strip(),
                        str(item.get("style_name") or ""),
                        first=item is first,
                    ) == role
                )
                for role in ("title", "heading", "body", "keywords")
            },
        })
    return spans


MODULE_STAGE_RANK = {
    "cover": 0,
    "declaration": 1,
    "abstract": 2,
    "keywords": 2,
    "toc": 3,
    "symbols": 4,
    "chapters": 5,
    "references": 6,
    "acknowledgements": 7,
    "appendix": 8,
}


def validate_module_order(spans: Iterable[dict[str, Any]], *, strict: bool = True) -> list[str]:
    if not strict:
        return []
    errors: list[str] = []
    previous_stage = -1
    for item in spans:
        kind = str(item.get("kind") or item.get("id") or "")
        current_stage = MODULE_STAGE_RANK.get(kind)
        if current_stage is None:
            errors.append(f"unknown document module: {kind}")
            continue
        if current_stage < previous_stage:
            errors.append(f"document modules are out of order at {kind}")
        previous_stage = max(previous_stage, current_stage)
    return errors
