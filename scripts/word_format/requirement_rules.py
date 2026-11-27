"""Conservative clause parser. Every unconsumed phrase remains reviewable."""

import re

from parse_requirements import CN_SIZE_PT, FONT_NAMES, measure_to_mm

from .constants import PAPER_SIZES_MM, parse_heading_level_token
from .keywords import match_keyword_separator_clauses

MEASURE = r"(\d+(?:\.\d+)?)\s*(厘米|毫米|英寸|磅|cm|mm|inches|inch|in|pt)"
LANGUAGE_PREFIX = r"(?:(?:中文|英文)\s*|(?:Chinese|English)\s+)?"
ROLES = [
    (LANGUAGE_PREFIX + r"(?:(?:内容)?摘要(?:正文|内容)|abstract\s+body)", "abstract"),
    (r"(?:设计[（(]论文[）)]|论文|中文|英文)(?:题目|标题)", "abstract_title"),
    (
        LANGUAGE_PREFIX
        + r"(?:[“\"]?(?:内容)?摘要[”\"]?(?:标题|字样)|[“\"](?:内容)?摘要[”\"]|^\s*(?:内容)?摘要(?=\s*[（(：:])|\bAbstract\b(?!\s+body))",
        "abstract_heading",
    ),
    (r"(?:诚信声明|原创性声明|独创性声明)(?:标题|字样)?", "declaration_heading"),
    (
        r"(?:目录标题|[“\"]目录[”\"](?:字样)?|目录(?=\s*(?:另起一页|单独开一页|单独成页|新起一页)))",
        "toc_heading",
    ),
    (
        r"(?:([一二三四五六七八九1-9])级)?(?:目录(?:内容|条目|正文|项)|目录(?!\s*(?:标题|字样|另起一页|单独开一页|单独成页|新起一页))|\btoc(?:\s*([1-9]))?\b)",
        "toc",
    ),
    (
        r"(?:符号说明(?:标题|字样)?|主要符号表(?:标题|字样)?|[“\"]符号说明[”\"](?:字样)?)",
        "symbols_heading",
    ),
    (
        r"(?:参考文献标题|[“\"]参考文献[”\"](?:字样)?|参考文献(?=\s*(?:和\s*(?:致谢|附录)\s*)?(?:都\s*|均\s*|要\s*|应\s*)*(?:另起一页|单独开一页|单独成页|新起一页)))",
        "reference_heading",
    ),
    (r"(?:(?:致谢|谢辞)(?:标题|字样)?|[“\"](?:致谢|谢辞)[”\"](?:字样)?)", "acknowledgements_heading"),
    (
        r"(?:附录(?:标题|字样)?|[“\"]附录[”\"](?:字样)?|附录(?=\s*(?:另起一页|单独开一页|单独成页|新起一页)))",
        "appendix_heading",
    ),
    (r"页眉(?!距)|header(?!\s+distance)", "header"),
    (r"页脚(?!距)|footer(?!\s+distance)", "footer"),
    (
        r"([一二三四五六七八九1-9])级标题|标题([一二三四五六七八九1-9])|heading\s*([1-9])",
        "heading",
    ),
    (r"(?:二级节标题|小节标题|条标题)", "heading_l3"),
    (r"(?:一级节标题|(?<!二级)(?<!小)节标题)", "heading_l2"),
    (r"(?:章标题|章名)", "heading_l1"),
    (r"(?:各级|所有|全部)?(?:小标题|子标题|次级标题)", "subheading"),
    (r"正文(?:内容)?|body(?:\s+text)?|(?<=[，,])\s*内容(?=采用|用)|^\s*内容(?=采用|用)", "body"),
    (
        r"(?:各级标题|全部标题|所有标题|章节题目|章节标题|"
        r"标题(?=\s*(?:加黑|加粗|居中|左对齐|居左|靠左|顶格|"
        r"宋体|黑体|楷体|仿宋|微软雅黑|：|:)))",
        "chapter_heading",
    ),
    (r"参考文献|references|bibliography", "reference"),
    (LANGUAGE_PREFIX + r"(?:关键词|keywords)", "keywords"),
    (r"图题|图注|figure\s+caption", "figure"),
    (r"表题|表注|table\s+caption", "table"),
]


def _scopes(clause):
    """Prefer complete labels (摘要正文) over substrings (正文)."""
    found, occupied = [], []
    for pattern, role in ROLES:
        for match in re.finditer(pattern, clause, re.I):
            if any(match.start() < end and match.end() > start for start, end in occupied):
                continue
            occupied.append(match.span())
            found.append((match, role))
    return sorted(found, key=lambda pair: pair[0].start())


def _clauses(text):
    for clause in re.split(r"(?:\n|。|(?<![“\"'（(])[；;](?!\s*[”\"'）)]))+", text):
        # A comma introducing a new explicit scope starts a new instruction.
        # Other commas (宋体，小四，居中) keep the same instruction together.
        starts = [0]
        for match, _ in _scopes(clause):
            prefix = clause[: match.start()]
            comma = max(prefix.rfind("，"), prefix.rfind(","))
            if comma >= starts[-1] and not prefix[comma + 1 :].strip():
                starts.append(comma + 1)
        for start, end in zip(starts, starts[1:] + [len(clause)]):
            yield clause[start:end]


def parse_blocks(blocks):
    candidates, unresolved = [], []
    context = None
    scope = None
    applicability = None
    for block in blocks:
        if block.get("scope") != scope:
            context = None
            applicability = None
            scope = block.get("scope")
        # A paragraph in a prose specification is not a continuation of the
        # last formatting target. Tables already carry their label in the row.
        context = None
        if re.search(r"优秀.*(?:论文|设计).*简介.*(?:规格|要求)", block["text"]):
            applicability = block["text"]
        if applicability:
            unresolved.append(
                {
                    "anchor": block["anchor"],
                    "quote": block["text"],
                    "applicability": applicability,
                    "reason": "Separate document specification requires applicability resolution",
                }
            )
            continue
        for clause in _clauses(block["text"]):
            if not clause.strip():
                continue
            remaining = list(clause)
            scope_state = {"target": context}
            target = context

            clause_actions = set()
            clause_anchor = block["anchor"]
            clause_quote = clause.strip()

            def consume(match, _rem=remaining):
                _rem[match.start() : match.end()] = " " * (match.end() - match.start())

            def emit(
                action,
                params,
                match,
                selection=None,
                *,
                _anchor=clause_anchor,
                _quote=clause_quote,
                _actions=clause_actions,
                _scope=scope_state,
                _rem=remaining,
            ):
                if selection is None:
                    _actions.add(action)
                candidates.append(
                    {
                        "action": action,
                        "params": params,
                        "target": selection or _scope["target"],
                        "evidence": [
                            {"anchor": _anchor, "quote": _quote, "confidence": 1.0}
                        ],
                    }
                )
                _rem[match.start() : match.end()] = " " * (match.end() - match.start())

            found_roles = []
            for match, role in _scopes(clause):
                selected = {"type": "paragraph", "role": role, "all": True}
                scope_text = match.group()
                language = (
                    "en"
                    if re.search(r"英文|\bEnglish\b", scope_text, re.I)
                    else "zh"
                    if re.search(r"中文|\bChinese\b", scope_text, re.I)
                    else None
                )
                if role == "heading":
                    raw = match.group(1) or match.group(2) or match.group(3)
                    selected["level"] = parse_heading_level_token(raw)
                elif role == "heading_l1":
                    selected = {"type": "paragraph", "role": "heading", "level": 1, "all": True}
                elif role == "heading_l2":
                    selected = {"type": "paragraph", "role": "heading", "level": 2, "all": True}
                elif role == "heading_l3":
                    selected = {"type": "paragraph", "role": "heading", "level": 3, "all": True}
                elif role == "subheading":
                    selected = {
                        "type": "paragraph",
                        "role": "heading",
                        "module": "chapters",
                        "min_level": 2,
                        "all": True,
                    }
                elif role == "toc":
                    raw = match.group(1) or match.group(2)
                    if raw:
                        selected["level"] = parse_heading_level_token(raw)
                elif role == "abstract":
                    selected = {"type": "paragraph", "semantic_role": "abstract_body", "all": True}
                elif role in {"abstract_title", "abstract_heading"}:
                    selected = {
                        "type": "paragraph",
                        "semantic_role": role,
                        "all": True,
                        "language": language
                        or ("en" if re.search(r"英文|\bAbstract\b", clause, re.I) else "zh"),
                    }
                elif role in {
                    "declaration_heading",
                    "toc_heading",
                    "symbols_heading",
                    "reference_heading",
                    "reference_item",
                    "acknowledgements_heading",
                    "appendix_heading",
                    "keywords",
                }:
                    selected = {"type": "paragraph", "semantic_role": role, "all": True}
                elif role == "reference":
                    selected = {"type": "paragraph", "semantic_role": "reference_item", "all": True}
                elif role == "chapter_heading":
                    selected.update(role="heading", module="chapters")
                elif role in {"figure", "table"}:
                    selected.update(role="caption", contains="图" if role == "figure" else "表")
                if language:
                    selected["language"] = language
                found_roles.append(selected)
                consume(match)
            found_roles = [dict(items) for items in {tuple(s.items()) for s in found_roles}]
            if len(found_roles) > 1:
                unresolved.append(
                    {
                        "anchor": block["anchor"],
                        "quote": clause,
                        "reason": "Multiple formatting scopes in one clause",
                    }
                )
                continue
            if found_roles:
                target = context = scope_state["target"] = found_roles[0]

            # A bibliography example or other narrative is evidence to review,
            # never an implicit instruction to set a font named after a city.
            if re.match(r"\s*[［\[]\d+[］\]]", clause):
                target = context = scope_state["target"] = None

            page = {"type": "section", "all": True}
            for match in re.finditer(r"\bA4\b|\bLetter\b", clause, re.I):
                key = "A4" if match.group().upper() == "A4" else "Letter"
                width, height = PAPER_SIZES_MM[key]
                emit("page.width.set", {"value": width}, match, page)
                emit("page.height.set", {"value": height}, match, page)
            for match in re.finditer(r"横向|纵向|landscape|portrait", clause, re.I):
                emit(
                    "page.orientation.set",
                    {
                        "value": "landscape"
                        if match.group().lower() in {"横向", "landscape"}
                        else "portrait"
                    },
                    match,
                    page,
                )
            for match in re.finditer(
                rf"(?:四周|全部|所有)?(?:页边距|margins?)\s*(?:均为|为|均|:|：)?\s*{MEASURE}",
                clause,
                re.I,
            ):
                for side in ("top", "bottom", "left", "right"):
                    emit(
                        f"page.margin_{side}.set",
                        {"value": measure_to_mm(float(match[1]), match[2])},
                        match,
                        page,
                    )
            for label, action in [
                ("上|top", "margin_top"),
                ("下|bottom", "margin_bottom"),
                ("左|left", "margin_left"),
                ("右|right", "margin_right"),
                ("装订线|gutter", "gutter"),
                ("页眉距?|header distance", "header_distance"),
                ("页脚距?|footer distance", "footer_distance"),
            ]:
                for match in re.finditer(
                    rf"(?:{label})(?:页?边距|\s+margin)?\s*(?:为|:|：)?\s*{MEASURE}", clause, re.I
                ):
                    emit(
                        f"page.{action}.set",
                        {"value": measure_to_mm(float(match[1]), match[2])},
                        match,
                        page,
                    )

            # Scoped character and paragraph rules. No default body scope.
            if target:
                for font in sorted(FONT_NAMES, key=len, reverse=True):
                    for match in re.finditer(re.escape(font), "".join(remaining), re.I):
                        emit(
                            "font.east_asia.set"
                            if re.search(r"[\u4e00-\u9fff]", font)
                            else "font.latin.set",
                            {"value": font},
                            match,
                        )
                        if (
                            target.get("role") == "body"
                            and "一律" in clause
                            and re.search(r"[\u4e00-\u9fff]", font)
                        ):
                            emit(
                                "font.east_asia.set",
                                {"value": font},
                                match,
                                {
                                    "type": "paragraph",
                                    "role": "heading",
                                    "module": "chapters",
                                    "all": True,
                                },
                            )
                for label, size in sorted(
                    CN_SIZE_PT.items(), key=lambda pair: len(pair[0]), reverse=True
                ):
                    for match in re.finditer(re.escape(label), "".join(remaining)):
                        emit("font.size.set", {"value": size}, match)
                patterns = [
                    (
                        r"(?:字号|font\s*size)\s*(?:为|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)",
                        "font.size.set",
                        lambda m: {"value": float(m[1])},
                    ),
                    (
                        r"(?:行距\s*)?(\d+(?:\.\d+)?)\s*倍(?:行距)?",
                        "paragraph.line_spacing.set",
                        lambda m: {"kind": "multiple", "value": float(m[1])},
                    ),
                    (
                        r"(?:行距\s*)?(?:固定值?|exact(?:ly)?)\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)",
                        "paragraph.line_spacing.set",
                        lambda m: {"kind": "exact", "value": float(m[1])},
                    ),
                    (
                        r"单倍行距|single\s+spacing",
                        "paragraph.line_spacing.set",
                        lambda m: {"kind": "multiple", "value": 1},
                    ),
                    (
                        r"双倍行距|double\s+spacing",
                        "paragraph.line_spacing.set",
                        lambda m: {"kind": "multiple", "value": 2},
                    ),
                ]
                for label, name in [
                    ("首行缩进|first[- ]line indent", "first_line_indent"),
                    ("悬挂缩进|hanging indent", "hanging_indent"),
                    ("左缩进|left indent", "left_indent"),
                    ("右缩进|right indent", "right_indent"),
                ]:
                    patterns.extend(
                        [
                            (
                                rf"(?:{label})\s*(?:为|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:个)?(?:字符|chars?)",
                                f"paragraph.{name}.set",
                                lambda m: {"value": float(m[1]), "unit": "chars"},
                            ),
                            (
                                rf"(?:{label})\s*(?:为|:|：)?\s*{MEASURE}",
                                f"paragraph.{name}.set",
                                lambda m: {"value": measure_to_mm(float(m[1]), m[2]), "unit": "mm"},
                            ),
                        ]
                    )
                patterns.append(
                    (
                        r"首行空\s*(?:两|二|2)\s*(?:格|字符)",
                        "paragraph.first_line_indent.set",
                        lambda m: {"value": 2.0, "unit": "chars"},
                    )
                )
                for label, name in [("段前|space before", "before"), ("段后|space after", "after")]:
                    patterns.append(
                        (
                            rf"(?:{label})\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)",
                            f"paragraph.spacing_{name}.set",
                            lambda m: {"value": float(m[1])},
                        )
                    )
                for pattern, action, params in patterns:
                    for match in re.finditer(pattern, "".join(remaining), re.I):
                        emit(action, params(match), match)
                for match in re.finditer(
                    r"(?:^|(?<=[，,]))\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)(?=\s*(?:[，,]|$))",
                    "".join(remaining),
                    re.I,
                ):
                    emit("font.size.set", {"value": float(match[1])}, match)
                for value, pattern in [
                    ("justify", r"两端对齐|justified|justify"),
                    ("center", r"居中|cent(?:er|re)(?:d)?"),
                    ("left", r"左对齐|居左|靠左(?:对齐)?|left[- ]aligned?"),
                    ("right", r"右对齐|居右|靠右(?:对齐)?|right[- ]aligned?"),
                ]:
                    for match in re.finditer(pattern, "".join(remaining), re.I):
                        emit("paragraph.alignment.set", {"value": value}, match)
                for match in re.finditer(
                    r"(?:首行)?(?:无缩进|不缩进|零缩进)|(?:取消|去除)首行缩进|"
                    r"no\s+first[- ]line\s+indent",
                    "".join(remaining),
                    re.I,
                ):
                    if "paragraph.first_line_indent.set" not in clause_actions:
                        emit(
                            "paragraph.first_line_indent.set",
                            {"value": 0.0, "unit": "chars"},
                            match,
                        )
                    else:
                        consume(match)
                for match in re.finditer(r"顶格(?:书写|排(?:版|列)?|置左)?", "".join(remaining)):
                    emitted_any = False
                    if "paragraph.alignment.set" not in clause_actions:
                        emit("paragraph.alignment.set", {"value": "left"}, match)
                        emitted_any = True
                    if (
                        "paragraph.first_line_indent.set" not in clause_actions
                        and "paragraph.hanging_indent.set" not in clause_actions
                    ):
                        emit(
                            "paragraph.first_line_indent.set",
                            {"value": 0.0, "unit": "chars"},
                            match,
                        )
                        emitted_any = True
                    if "paragraph.left_indent.set" not in clause_actions:
                        emit("paragraph.left_indent.set", {"value": 0.0, "unit": "chars"}, match)
                        emitted_any = True
                    if not emitted_any:
                        consume(match)
                for action, pattern in [
                    ("font.bold.set", r"(?:不加粗|不加黑|非粗体|not bold|加粗|加黑|粗体|bold)"),
                    ("font.italic.set", r"(?:不倾斜|非斜体|not italic|斜体|italic)"),
                    (
                        "paragraph.page_break_before.set",
                        r"(?:不另起一页|不单独开一页|not start on a new page|另起一页|单独开一页|单独成页|新起一页|start on a new page)",
                    ),
                ]:
                    for match in re.finditer(pattern, "".join(remaining), re.I):
                        emit(
                            action,
                            {"value": not bool(re.match(r"不|非|not", match.group(), re.I))},
                            match,
                        )
                if target.get("semantic_role", target.get("role")) == "keywords":
                    emitted_kw_sep = False
                    for match, sep_value in list(
                        match_keyword_separator_clauses(
                            "".join(remaining),
                            scoped=True,
                            language=target.get("language"),
                        )
                    ):
                        emit("keywords.separator.set", {"value": sep_value}, match)
                        emitted_kw_sep = True
                    if emitted_kw_sep:
                        for count_match in re.finditer(
                            r"(?:需有|一般为|一般|通常为|通常|约|共|选|取|提供|列出|给出)?\s*(?:\d+|[一二三四五六七八九十]+)\s*(?:[-~～至到]\s*(?:\d+|[一二三四五六七八九十]+))?\s*个",
                            "".join(remaining),
                        ):
                            consume(count_match)
            if not target or target.get("semantic_role", target.get("role")) != "keywords":
                kw_lang = target.get("language") if target else None
                kw_selection = {"type": "paragraph", "semantic_role": "keywords", "all": True}
                if kw_lang:
                    kw_selection["language"] = kw_lang
                for match, sep_value in list(
                    match_keyword_separator_clauses(
                        "".join(remaining),
                        scoped=False,
                        language=kw_lang,
                    )
                ):
                    emit("keywords.separator.set", {"value": sep_value}, match, kw_selection)
            residual = "".join(remaining)
            residual = re.sub(
                r"(?:使用|采用|设置为|设置|字体|字号|纸张|中文|西文|英文|为|要求|格式|放置|书写|font|size|paper)|[\s，,：:、()（）.]+",
                "",
                residual,
                flags=re.I,
            )
            if residual:
                unresolved.append(
                    {
                        "anchor": block["anchor"],
                        "quote": clause.strip(),
                        "remaining": residual,
                        "reason": "Unparsed wording; AI must interpret the complete clause",
                    }
                )
            # Negation/conditions not belonging to supported boolean syntax
            # invalidate all candidates in this clause, even if a positive token matched.
            if re.search(
                r"不得|禁止|不要|不使用|不采用|除外|除.*外|至少|不超过|仅限|except|unless|at least|at most|\bnot\b(?!\s+(?:bold|italic))",
                clause,
                re.I,
            ):
                candidates = [
                    c
                    for c in candidates
                    if c["evidence"][0]
                    != {"anchor": block["anchor"], "quote": clause.strip(), "confidence": 1.0}
                ]
                unresolved.append(
                    {
                        "anchor": block["anchor"],
                        "quote": clause.strip(),
                        "reason": "Conditional or negative instruction requires semantic resolution",
                    }
                )
    return candidates, unresolved
