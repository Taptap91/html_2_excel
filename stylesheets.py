"""Parse CSS and apply it to a BeautifulSoup tree by merging the matching rules into
each element's inline style attribute. The rest of the converter then reads
styling the same way whether it came from a stylesheet or from the HTML itself.

Rules are matched with soupsieve (through BeautifulSoup.select). Rules that only
apply while the pointer or keyboard is active (:hover, :focus, ...) and rules for
pseudo-elements (::before, ::after, ...) are skipped, since a static image of the
page cannot show them. Print-only media rules are skipped.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from bs4 import BeautifulSoup

_COMMENT = re.compile(r"/\*.*?\*/", re.S)
_DYNAMIC = re.compile(
    r":(hover|focus|focus-within|focus-visible|active|visited|target)\b|::"
    r"|:(before|after|first-line|first-letter|selection|placeholder)\b",
    re.I,
)
# Properties that children inherit when they do not set them.
INHERITED = ("color", "font-family", "text-align")


@dataclass
class Rule:
    selector: str
    specificity: tuple[int, int, int]
    decls: list[tuple[str, str, bool]]  # (property, value, important)


def split_outside(text: str, sep: str) -> list[str]:
    """Split on sep, ignoring separators inside parentheses or quotes."""
    parts, buf, depth, quote = [], [], 0, None
    for ch in text:
        if quote:
            buf.append(ch)
            if ch == quote:
                quote = None
            continue
        if ch in "\"'":
            quote = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth = max(0, depth - 1)
        elif ch == sep and depth == 0:
            parts.append("".join(buf))
            buf = []
            continue
        buf.append(ch)
    parts.append("".join(buf))
    return parts


def parse_declarations(body: str) -> list[tuple[str, str, bool]]:
    out = []
    for decl in split_outside(body, ";"):
        if ":" not in decl:
            continue
        prop, value = decl.split(":", 1)
        prop, value = prop.strip().lower(), value.strip()
        important = False
        if value.lower().endswith("!important"):
            value = value[: -len("!important")].rstrip()
            important = True
        if prop and value:
            out.append((prop, value, important))
    return out


def _specificity(selector: str) -> tuple[int, int, int]:
    s = re.sub(r"\[[^\]]*\]", " [attr] ", selector)
    ids = len(re.findall(r"#[\w-]+", s))
    classes = (len(re.findall(r"\.[\w-]+", s)) + s.count("[attr]")
               + len(re.findall(r":(?!:)[\w-]+", s)))
    tags = len(re.findall(r"(?:^|[\s>+~])[a-zA-Z][\w-]*", s))
    return ids, classes, tags


def _media_applies(prelude: str) -> bool:
    lowered = prelude.lower()
    return "print" not in lowered and "speech" not in lowered


def _parse_block(text: str, rules: list[Rule]) -> None:
    i, n = 0, len(text)
    while i < n:
        j = i
        while j < n and text[j] not in "{;":
            j += 1
        if j >= n:
            break
        prelude = text[i:j].strip()
        if text[j] == ";":  # statement at-rule such as @import or @charset
            i = j + 1
            continue
        depth, k = 0, j
        while k < n:
            if text[k] == "{":
                depth += 1
            elif text[k] == "}":
                depth -= 1
                if depth == 0:
                    break
            k += 1
        body = text[j + 1:k]
        i = k + 1

        if prelude.startswith("@"):
            name = re.match(r"@([\w-]+)", prelude)
            if name and name.group(1).lower() in ("media", "supports") and _media_applies(prelude):
                _parse_block(body, rules)
            # other at-rules (@font-face, @keyframes, @page) do not apply to a static page
            continue

        decls = parse_declarations(body)
        for selector in split_outside(prelude, ","):
            selector = selector.strip()
            if selector:
                rules.append(Rule(selector, _specificity(selector), decls))


def parse_stylesheet(text: str) -> list[Rule]:
    rules: list[Rule] = []
    _parse_block(_COMMENT.sub("", text), rules)
    return rules


def _document_index(soup: BeautifulSoup) -> tuple[set, set, set]:
    tags, classes, ids = set(), set(), set()
    for el in soup.find_all(True):
        tags.add(el.name.lower())
        cls = el.get("class")
        if isinstance(cls, list):
            classes.update(cls)
        elif cls:
            classes.update(cls.split())
        if el.get("id"):
            ids.add(el.get("id"))
    return tags, classes, ids


def _may_match(selector: str, tags: set, classes: set, ids: set) -> bool:
    """Cheap pre-check so rules naming classes or tags the page never uses are skipped."""
    if any(f":{name}(" in selector for name in ("not", "is", "where", "has")):
        return True
    s = re.sub(r"\[[^\]]*\]", "", selector)
    if any(c not in classes for c in re.findall(r"\.([\w-]+)", s)):
        return False
    if any(i not in ids for i in re.findall(r"#([\w-]+)", s)):
        return False
    if any(t.lower() not in tags for t in re.findall(r"(?:^|[\s>+~])([a-zA-Z][\w-]*)", s)):
        return False
    return True


def apply_stylesheets(soup: BeautifulSoup, css_texts: list[str],
                      only: frozenset[str] | None = None) -> None:
    """Merge the matching stylesheet declarations into each element's style attribute.

    Order of precedence (lowest to highest): stylesheet rules by source order and
    specificity, then !important stylesheet rules, then the element's own inline style.
    Colour, font family and text alignment are then inherited by child elements.
    """
    rules: list[Rule] = []
    for text in css_texts:
        rules.extend(parse_stylesheet(text))

    tags, classes, ids = _document_index(soup)
    collected: dict[int, tuple[object, list]] = {}
    for order, rule in enumerate(rules):
        if _DYNAMIC.search(rule.selector) or not _may_match(rule.selector, tags, classes, ids):
            continue
        try:
            found = soup.select(rule.selector)
        except Exception:  # selector soupsieve cannot handle: skip it
            continue
        for el in found:
            entry = collected.setdefault(id(el), (el, []))
            for prop, value, important in rule.decls:
                if only is None or prop in only:
                    entry[1].append((important, rule.specificity, order, prop, value))

    for el, entries in collected.values():
        entries.sort(key=lambda e: (e[0], e[1], e[2]))  # stable: source order breaks ties
        css = "; ".join(f"{prop}: {value}" for _, _, _, prop, value in entries)
        inline = el.get("style") or ""
        el["style"] = f"{css}; {inline}" if css else inline

    if only is None:  # a filtered pass only sets the listed properties, nothing inherited
        _resolve_font_sizes(soup)
        _inherit(soup)


def _declared(style: str | None) -> dict[str, str]:
    return {prop: value for prop, value, _ in parse_declarations(style or "")}


# A browser's default root font-size, used where the page's own CSS doesn't set one.
_DEFAULT_FONT_PX = 16.0
_FONT_SIZE_RE = re.compile(r"^([\d.]+)\s*(px|pt|em|rem|%)?$", re.I)
_RELATIVE_UNITS = ("em", "rem", "%")


def _own_font_px(declared: str | None, parent_px: float) -> float:
    """This element's own font-size as an absolute px value: px and pt stand on their own; em,
    rem and % scale the (already-resolved) parent size, the way a browser cascades font-size."""
    if not declared:
        return parent_px
    m = _FONT_SIZE_RE.match(declared.strip().lower())
    if not m:
        return parent_px
    num, unit = float(m.group(1)), (m.group(2) or "px").lower()
    if unit == "px":
        return num
    if unit == "pt":
        return num * 96 / 72
    if unit == "%":
        return parent_px * num / 100
    return parent_px * num  # em, rem


def _resolve_font_sizes(soup: BeautifulSoup, default_px: float = _DEFAULT_FONT_PX) -> None:
    """A stylesheet's font-size is only ever read off the one element it's declared on
    (style_for has no notion of the page around it), so a relative unit - em, rem, % - would be
    read as if it were an absolute number instead of a multiple of the parent's size: wahapedia's
    whole site is built this way (every heading, label and body line sized in em against its
    container), so without this, almost every size on a converted page is wrong.

    This walks the tree top-down, the way a browser cascades font-size, and rewrites every
    relative declaration in place with the absolute px value it resolves to, so the rest of the
    pipeline only ever has to read plain absolute sizes. An element with no font-size of its own
    is left untouched - it already inherits the nearest ancestor's absolute size further down the
    pipeline, in style_for/_child_style.
    """
    resolved: dict[int, float] = {}
    for el in soup.find_all(True):
        parent_px = resolved.get(id(el.parent), default_px)
        style = el.get("style")
        declared = _declared(style).get("font-size")
        px = _own_font_px(declared, parent_px)
        resolved[id(el)] = px
        if declared:
            m = _FONT_SIZE_RE.match(declared.strip().lower())
            unit = (m.group(2) or "px").lower() if m else None
            if unit in _RELATIVE_UNITS:
                decls = [(p, v) for p, v, _ in parse_declarations(style or "") if p != "font-size"]
                decls.append(("font-size", f"{px:.4g}px"))
                el["style"] = "; ".join(f"{p}: {v}" for p, v in decls)


def _inherit(soup: BeautifulSoup) -> None:
    """Copy inherited properties from parent to child where the child does not set them."""
    effective: dict[int, dict[str, str]] = {}
    for el in soup.find_all(True):
        parent_values = effective.get(id(el.parent), {})
        own = _declared(el.get("style"))
        values = {}
        extra = []
        for prop in INHERITED:
            if prop in own:
                values[prop] = own[prop]
            elif prop in parent_values:
                values[prop] = parent_values[prop]
                extra.append(f"{prop}: {parent_values[prop]}")
        effective[id(el)] = values
        if extra:
            el["style"] = f"{el.get('style') or ''}; " + "; ".join(extra)
