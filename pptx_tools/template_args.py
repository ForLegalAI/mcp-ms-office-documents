"""Template arguments: ``{{name}}`` in a PowerPoint template, filled per call.

A template author types ``{{presenter}}`` into the static text of a slide
master, a layout, or a template slide kept with ``strip_slides: false``, and
declares the argument in the template's YAML exactly as a Word dynamic
template does::

    args:
      - name: presenter
        type: string
        description: Name of the presenter, with academic titles
        required: true

The caller passes ``template_args`` to ``create_powerpoint_presentation`` and
:func:`apply_template_args` writes the values into the deck before any slide
is built. What it shares with Word, on purpose:

* the ``args`` keys and their meaning — ``required`` defaults to true, an
  optional argument without a ``default`` is substituted as ``""``, a token
  with no declared argument is left as written;
* the token grammar (:mod:`template_tokens`);
* a value is text with inline markdown, written in the format of the token it
  replaces.

What it does not do: placeholders (``p:ph``) in masters and layouts are left
alone — python-pptx does not copy the footer, date and slide-number ones onto
slides and the builder writes the footer itself, and any other placeholder
text is a prompt nobody sees on a slide. Charts, SmartArt and the notes master
are not reached. :func:`scan_template` reports all of those to the author.

Entry points: :func:`normalize_args` (``templates._spec_from_yaml``),
:func:`resolve_values` and :func:`apply_template_args` (the builder),
:func:`substitute_plain` (the builder, for ``defaults.footer_text``),
:func:`scan_template` (``templates.load_specs`` and the admin analysis), and
:data:`TemplateArgsInput` (``main.py``'s parameter type).
"""

from __future__ import annotations

import copy
import datetime
import json
import logging
import math
import re
from dataclasses import dataclass, field
from typing import Annotated, Any, Callable, Dict, List, Optional, Sequence, Tuple
from urllib.parse import quote

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.shapes.group import GroupShape
from pptx.text.text import _Run
from pydantic import BeforeValidator, WithJsonSchema

from inline_markdown import is_safe_link_target, normalize_newlines
from template_tokens import (
    NAME, TOKEN_RE, find_conditional_markers, find_near_misses, find_tokens,
    plan_runs,
)

from .helpers import clean_control_chars
from .inline_formatting import CODE_FONT, iter_inline_segments

logger = logging.getLogger(__name__)

#: The longest value accepted for one argument. A value is a name, a date, a
#: line of a footer — not a paragraph; anything longer is refused rather than
#: cut, since a cut could land in the middle of a markdown marker.
MAX_VALUE_LENGTH = 500

#: The declared types a token can show, and the canonical spelling of each.
#: Word accepts the same spellings. ``bool`` and ``list`` drive Word's
#: conditionals and multi-choice content controls; a PowerPoint template has
#: neither, so an argument of those types is not published.
_TYPES = {
    "string": "string", "str": "string",
    "int": "int", "integer": "int",
    "float": "float",
    "date": "date",
}
_UNSUPPORTED_TYPES = {"bool", "boolean", "list", "list[str]", "list[string]"}


def canonical_type(raw: Any) -> Optional[str]:
    """The canonical spelling of a declared type, or None for one a deck
    cannot show (``bool``, ``list``). An unknown spelling reads as
    ``string``, as :func:`normalize_args` treats it."""
    spelled = str(raw or "string").strip().lower()
    if spelled in _UNSUPPORTED_TYPES:
        return None
    return _TYPES.get(spelled, "string")

_NAME_RE = re.compile(r"^" + NAME + r"$")
_URL_TOKEN_RE = re.compile(r"%7B%7B(" + NAME + r")%7D%7D", re.IGNORECASE)
#: Both spellings at once (group 2: a plain token, group 3: an encoded one).
_ANY_URL_TOKEN_RE = re.compile(TOKEN_RE.pattern + "|" + _URL_TOKEN_RE.pattern, re.IGNORECASE)
_HLINK_XPATH = ".//a:hlinkClick | .//a:hlinkMouseOver | .//a:hlinkHover"
#: What percent-encoding leaves alone when a value is part of a link target:
#: enough for an e-mail address or a phone number, never "?", "&" or "=", so
#: a value cannot add a query (a "?bcc=" on a mailto:) to the link.
_URL_SAFE = "@.-_~+"


# ---------------------------------------------------------------------------
# Declaration
# ---------------------------------------------------------------------------

def normalize_args(raw: Any, template: str) -> List[Dict[str, Any]]:
    """The template's ``args`` list, checked, in the shape it is published in.

    Each entry keeps Word's keys: ``name``, ``type``, ``description``,
    ``required`` (true when absent, as in Word), and ``default`` and ``enum``
    when given. An entry that cannot be used is logged and left out, and its
    token then stays literal like any undeclared one.
    """
    if raw in (None, []):
        return []
    if not isinstance(raw, list):
        logger.error("[pptx-templates] %s: 'args' must be a list; ignoring it.", template)
        return []

    args: List[Dict[str, Any]] = []
    seen = set()
    for entry in raw:
        if not isinstance(entry, dict):
            logger.error("[pptx-templates] %s: ignoring an arg that is not a mapping: %r",
                         template, entry)
            continue
        name = str(entry.get("name") or "").strip()
        if not _NAME_RE.match(name):
            logger.error("[pptx-templates] %s: ignoring arg with invalid name %r "
                         "(letters, digits and underscores, not starting with a digit).",
                         template, name)
            continue
        if name in seen:
            logger.error("[pptx-templates] %s: arg %r is declared twice; keeping the first.",
                         template, name)
            continue

        raw_type = str(entry.get("type") or "string").strip().lower()
        if raw_type in _UNSUPPORTED_TYPES:
            logger.warning(
                "[pptx-templates] %s: arg %r has type %r, which a PowerPoint template "
                "cannot show; it is not published and its token stays as written.",
                template, name, raw_type,
            )
            continue
        arg_type = _TYPES.get(raw_type)
        if arg_type is None:
            logger.warning("[pptx-templates] %s: arg %r has unknown type %r; treating it "
                           "as a string.", template, name, raw_type)
            arg_type = "string"

        arg: Dict[str, Any] = {
            "name": name,
            "type": arg_type,
            "description": str(entry.get("description") or ""),
            "required": bool(entry.get("required", True)),
        }
        enum = entry.get("enum")
        if isinstance(enum, list) and enum:
            arg["enum"] = list(enum)
        if "default" in entry and entry["default"] is not None:
            arg["default"] = entry["default"]
        seen.add(name)
        args.append(arg)
    return args


# ---------------------------------------------------------------------------
# The tool parameter
# ---------------------------------------------------------------------------

_ARGS_ITEM_SCHEMA = {
    "type": "object",
    "properties": {
        "name": {"type": "string", "description": "The argument's name, as list_presentation_templates gives it."},
        "value": {"type": "string", "description": "The value. Inline markdown works (**bold**, *italic*, [label](https://url)); a line break starts a new line."},
    },
    "required": ["name", "value"],
    "additionalProperties": False,
}


def to_pairs(value: Any) -> Optional[List[Dict[str, Any]]]:
    """Accept ``template_args`` as a list of ``{name, value}`` or a plain map.

    The list is what the schema publishes, because a map needs
    ``additionalProperties`` with a schema, which some clients drop. A model
    that sends a map anyway is understood rather than refused.
    """
    if value is None:
        return None
    if isinstance(value, str):
        # Some clients send a nested array as its JSON text, as they do the
        # slides parameter; read it the way the slides parameter does.
        text = value.strip()
        if not text:
            return None
        if not text.startswith(("[", "{")):
            raise ValueError(
                "template_args must be a list of {\"name\": ..., \"value\": ...} objects.")
        try:
            value = json.loads(text)
        except ValueError as exc:
            raise ValueError(
                "template_args was sent as a string that starts like JSON but does not "
                f"parse ({exc}). Send a list of {{\"name\": ..., \"value\": ...}} objects."
            ) from exc
    if isinstance(value, dict):
        return [{"name": str(k), "value": v} for k, v in value.items()]
    if isinstance(value, (list, tuple)):
        pairs = []
        for item in value:
            if not isinstance(item, dict) or "name" not in item or "value" not in item:
                raise ValueError(
                    "template_args must be a list of {\"name\": ..., \"value\": ...} objects; "
                    f"got {item!r}."
                )
            pairs.append({"name": str(item["name"]), "value": item["value"]})
        return pairs
    raise ValueError("template_args must be a list of {\"name\": ..., \"value\": ...} objects.")


#: One ``{name, value}`` object, published inline (no ``$ref``).
TemplateArgItem = Annotated[Any, WithJsonSchema(_ARGS_ITEM_SCHEMA)]

#: ``main.py``'s parameter type: a list of :data:`TemplateArgItem`, whose
#: validator also accepts a map. The parameter's own description stays on the
#: list, as the slides parameter's does.
TemplateArgsInput = Annotated[List[TemplateArgItem], BeforeValidator(lambda v: to_pairs(v) or [])]


# ---------------------------------------------------------------------------
# Values
# ---------------------------------------------------------------------------

@dataclass
class ResolvedArgs:
    """What :func:`resolve_values` worked out for one build."""

    values: Dict[str, str] = field(default_factory=dict)  # every declared arg
    unknown: List[str] = field(default_factory=list)      # names nobody declared
    control_chars: int = 0                                # characters removed
    missing: List[str] = field(default_factory=list)      # required, left blank


def _coerce(arg: Dict[str, Any], text: str) -> Tuple[Optional[str], Optional[str]]:
    """``(shown text, None)``, or ``(None, problem)`` when *text* will not do.

    Shown text is ``str()`` of the coerced value, which is what a Word
    template shows for the same argument: ``"042"`` for an int becomes ``42``.
    """
    enum = arg.get("enum")
    if enum:
        for option in enum:
            if str(option) == text.strip():
                return str(option), None
        return None, "must be one of " + ", ".join(repr(str(o)) for o in enum)
    kind = arg["type"]
    if kind == "int":
        try:
            return str(int(text.strip())), None
        except ValueError:
            return None, "must be a whole number"
    if kind == "float":
        try:
            number = float(text.strip())
        except ValueError:
            return None, "must be a number"
        if not math.isfinite(number):
            return None, "must be a finite number"
        return str(number), None
    if kind == "date":
        try:
            return datetime.date.fromisoformat(text.strip()).isoformat(), None
        except ValueError:
            return None, "must be a date written YYYY-MM-DD"
    return text, None


def _default_text(arg: Dict[str, Any]) -> str:
    """A YAML default as written, the way Word substitutes one: not checked."""
    default = arg.get("default")
    return "" if default is None else str(default)


def resolve_values(args: Sequence[Dict[str, Any]], supplied: Optional[Sequence[Dict[str, Any]]],
                   template: str, enforce_required: bool = True) -> ResolvedArgs:
    """Every declared argument's text, from the caller's pairs or its default.

    Each supplied value goes through the same steps in the same order:
    newlines normalised (a literal ``\\n`` becomes a line break, as in Word),
    control characters removed, the length cap, then the declared type. Every
    problem in the call — a missing required argument, a bad value, an
    over-long one, a name given twice — is collected and raised as one
    ``ValueError``, so the caller can fix the call in a single retry.

    *enforce_required* is False when the caller did not choose this template
    (no ``template`` given, or the one named is not registered): a required
    argument it could not have known about is then left blank and listed in
    ``missing`` for a warning, rather than failing a call that worked before
    the template declared it. A value the caller did give is checked either way.
    """
    result = ResolvedArgs()
    declared = {arg["name"]: arg for arg in args}
    problems: List[str] = []

    given: Dict[str, Any] = {}
    for pair in supplied or []:
        name = pair["name"]
        if name in given:
            problems.append(f"{name!r} is given more than once")
            continue
        given[name] = pair["value"]

    blank = set()
    for name, raw in given.items():
        arg = declared.get(name)
        if arg is None:
            result.unknown.append(name)
            continue
        if raw is None:
            continue
        text = normalize_newlines(str(raw))
        text, removed = clean_control_chars(text)
        result.control_chars += removed
        if not text.strip() and (arg["type"] != "string" or arg.get("enum")) \
                and (not arg.get("required", True) or "default" in arg):
            # A blank int/float/date, or a blank choice, for an argument that
            # can be left out (optional, or with a default) means "not set" —
            # the schema publishes every value as a string — and takes the
            # default below, rather than failing as "not a number" or "must be
            # one of".
            blank.add(name)
            continue
        if len(text) > MAX_VALUE_LENGTH:
            problems.append(f"{name!r} is {len(text)} characters long; the limit is "
                            f"{MAX_VALUE_LENGTH}")
            continue
        shown, problem = _coerce(arg, text)
        if problem:
            problems.append(f"{name!r} {problem} (got {text!r})")
            continue
        result.values[name] = shown

    missing = []
    for name, arg in declared.items():
        if name in result.values:
            continue
        if name in given and given[name] is not None and name not in blank:
            continue  # refused above
        if "default" in arg:
            result.values[name] = _default_text(arg)
        elif arg.get("required", True) and enforce_required:
            description = arg.get("description")
            missing.append(f"{name} ({description})" if description else name)
        elif arg.get("required", True):
            result.values[name] = ""
            description = arg.get("description")
            result.missing.append(f"{name} ({description})" if description else name)
        else:
            result.values[name] = ""

    if missing:
        problems.insert(0, "missing required argument(s): " + "; ".join(missing))
    if problems:
        if result.unknown:
            # On success an unknown name is only an info warning; on failure it
            # is often the cause ("Client" for "client"), so the one retry the
            # error is meant to allow needs to see it.
            problems.append("not declared, and ignored: "
                            + ", ".join(repr(name) for name in result.unknown)
                            + " (names are case-sensitive; it declares: "
                            + ", ".join(declared) + ")")
        optional = [name for name, arg in declared.items() if name not in given
                    and (not arg.get("required", True) or "default" in arg)]
        if optional:
            # A caller that skipped the listing learns from the error alone;
            # without this it retries with the required ones and drops values
            # the user gave for the rest (a date, an e-mail).
            problems.append("optional, not given: " + ", ".join(optional))
        raise ValueError(f"Template {template!r} arguments: " + "; ".join(problems) + ".")
    return result


# ---------------------------------------------------------------------------
# Where tokens live
# ---------------------------------------------------------------------------

def _iter_text_frames(shapes, skip_placeholders: bool):
    """Every text frame under *shapes*: shapes, groups, table cells."""
    for shape in shapes:
        if skip_placeholders and shape.is_placeholder:
            continue
        # isinstance, not shape_type: python-pptx raises NotImplementedError
        # from shape_type for a p:sp with no geometry or an ink contentPart,
        # which would fail every build on such a template.
        if isinstance(shape, GroupShape):
            yield from _iter_text_frames(shape.shapes, skip_placeholders)
            continue
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            yield shape.text_frame
        if getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def _placeholder_text_frames(shapes):
    """The text frames of placeholders, where a token never reaches a slide."""
    for shape in shapes:
        if shape.is_placeholder and getattr(shape, "has_text_frame", False) \
                and shape.has_text_frame:
            yield shape.text_frame


def _sources(presentation, keep_slides: bool):
    """``(owner, shapes, skip_placeholders)`` for every place tokens are filled."""
    for master in presentation.slide_masters:
        yield master, master.shapes, True
        for layout in master.slide_layouts:
            yield layout, layout.shapes, True
    if keep_slides:
        for slide in presentation.slides:
            yield slide, slide.shapes, False


def _run_groups(p_element) -> List[list]:
    """The paragraph's ``a:r`` children, in runs of adjacent siblings.

    A line break or a field ends a group: a token that crosses one is not a
    token (:func:`scan_template` reports it as a near miss).
    """
    groups: List[list] = []
    current: list = []
    for child in p_element:
        if child.tag == qn("a:r"):
            current.append(child)
        elif current:
            groups.append(current)
            current = []
    if current:
        groups.append(current)
    return groups


def _run_text(r) -> str:
    t = r.find(qn("a:t"))
    return (t.text or "") if t is not None else ""


# ---------------------------------------------------------------------------
# Scanning (validation and discovery)
# ---------------------------------------------------------------------------

@dataclass
class TemplateScan:
    """The tokens a template uses, and the mistakes worth telling its author."""

    tokens: List[str] = field(default_factory=list)          # substitutable, in order
    in_placeholders: List[str] = field(default_factory=list)  # never reach a slide
    near_misses: List[str] = field(default_factory=list)
    conditionals: List[str] = field(default_factory=list)
    unreached_parts: List[str] = field(default_factory=list)  # chart/SmartArt parts with "{{"

    def issues(self, args: Optional[Sequence[Dict[str, Any]]]) -> List[str]:
        """Plain sentences for the log and the admin, in Word's terms.

        With *args* None, the comparison against declared arguments is left
        out — the admin makes it itself, against the args on screen.
        """
        lines = []
        if args is not None:
            declared = [arg["name"] for arg in args]
            missing = [t for t in self.tokens if t not in declared]
            if missing:
                lines.append("tokens with no declared arg (left as written): "
                             + ", ".join(missing))
            orphans = [n for n in declared if n not in self.tokens]
            if orphans:
                lines.append("args no token uses: " + ", ".join(orphans))
        if self.in_placeholders:
            lines.append("tokens inside placeholders, which never reach a slide (use a "
                         "plain text box, or defaults.footer_text for the footer): "
                         + ", ".join(self.in_placeholders))
        if self.near_misses:
            lines.append("not recognised as tokens: " + ", ".join(self.near_misses))
        if self.conditionals:
            lines.append("conditional markers are not supported in PowerPoint templates: "
                         + ", ".join(self.conditionals))
        if self.unreached_parts:
            lines.append("'{{' inside a chart or SmartArt, which is not substituted: "
                         + ", ".join(self.unreached_parts))
        return lines


def _add(target: List[str], items) -> None:
    for item in items:
        if item not in target:
            target.append(item)


def scan_template(presentation, keep_slides: bool = False,
                  footer_text: Optional[str] = None) -> TemplateScan:
    """Find the tokens of an opened template, as the builder would fill them.

    *footer_text* is the spec's ``defaults.footer_text``, which the builder
    fills too: without it an argument used only in the footer would read as
    one no token uses.
    """
    scan = TemplateScan()
    if footer_text:
        footer = str(footer_text)
        _add(scan.tokens, find_tokens(footer))
        _add(scan.near_misses, find_near_misses(footer))
        _add(scan.conditionals, find_conditional_markers(footer))
    for owner, shapes, skip in _sources(presentation, keep_slides):
        for frame in _iter_text_frames(shapes, skip):
            for paragraph in frame.paragraphs:
                grouped = []
                for group in _run_groups(paragraph._p):
                    found = find_tokens("".join(_run_text(r) for r in group))
                    _add(grouped, found)
                _add(scan.tokens, grouped)
                text = paragraph.text
                # A token in the paragraph's whole text that no run group
                # holds crosses a line break or a field.
                _add(scan.near_misses,
                     ["{{" + t + "}}" for t in find_tokens(text) if t not in grouped])
                _add(scan.near_misses, find_near_misses(text))
                _add(scan.conditionals, find_conditional_markers(text))
        if skip:
            for frame in _placeholder_text_frames(shapes):
                _add(scan.in_placeholders, find_tokens(frame.text))
        part = owner.part
        for element in part._element.xpath(_HLINK_XPATH):
            rel = part.rels.get(element.get(qn("r:id")) or "")
            if rel is not None and rel.is_external:
                _add(scan.tokens, find_tokens(rel.target_ref))
                _add(scan.tokens, [m.group(1) for m in _URL_TOKEN_RE.finditer(rel.target_ref)])
        for rel in part.rels.values():
            if rel.is_external:
                continue
            partname = str(rel.target_part.partname)
            if ("/charts/" in partname or "/diagrams/" in partname) \
                    and b"{{" in rel.target_part.blob and partname not in scan.unreached_parts:
                scan.unreached_parts.append(partname)
    return scan


# ---------------------------------------------------------------------------
# Substitution
# ---------------------------------------------------------------------------

def _ref_count(part, rId: str) -> int:
    return sum(1 for value in part._element.xpath("//@r:id") if value == rId)


def _release(part, rId: Optional[str]) -> None:
    """Drop a relationship nothing in the part refers to any more."""
    if rId and rId in part.rels and _ref_count(part, rId) == 0:
        part.drop_rel(rId)


def _hlink_ids(element) -> List[str]:
    return [h.get(qn("r:id")) for h in element.xpath(_HLINK_XPATH) if h.get(qn("r:id"))]


def _line_break(base_r):
    """An ``a:br`` carrying the base run's format, so the line height holds."""
    br = OxmlElement("a:br")
    rPr = base_r.find(qn("a:rPr"))
    if rPr is not None:
        rPr = copy.deepcopy(rPr)
        for link in rPr.xpath("./a:hlinkClick | ./a:hlinkMouseOver | ./a:hlinkHover"):
            rPr.remove(link)
        br.append(rPr)
    return br


def _write_value(paragraph, base_r, value: str, anchor) -> None:
    """Write *value* before *anchor* as runs cloned from *base_r*.

    The runs keep the token's format and add what the value's markdown asks
    for. A markdown link becomes a hyperlink only when its scheme is allowed
    and the token was not already inside a link of the template's own; there
    it is written as its label.
    """
    base_linked = bool(base_r.xpath("./a:rPr/a:hlinkClick"))
    for index, line in enumerate(value.split("\n")):
        if index:
            anchor.addprevious(_line_break(base_r))
        for segment in iter_inline_segments(line):
            if not segment.text:
                continue
            r = copy.deepcopy(base_r)
            anchor.addprevious(r)
            run = _Run(r, paragraph)
            run.text = segment.text
            font = run.font
            if segment.bold:
                font.bold = True
            if segment.italic:
                font.italic = True
            if segment.underline:
                font.underline = True
            if segment.strike:
                r.get_or_add_rPr().set("strike", "sngStrike")
            if segment.baseline:
                r.get_or_add_rPr().set("baseline", segment.baseline)
            if segment.code:
                font.name = CODE_FONT
            if segment.link and not base_linked and is_safe_link_target(segment.link):
                run.hyperlink.address = segment.link


def _substitute_paragraph(paragraph, values: Dict[str, str], part) -> bool:
    changed = False
    for group in _run_groups(paragraph._p):
        pieces = plan_runs([_run_text(r) for r in group], lambda name: name in values)
        if pieces is None:
            continue
        anchor = group[0]
        for piece in pieces:
            base = group[piece.run]
            if piece.kind == "token":
                _write_value(paragraph, base, values[piece.text], anchor)
            else:
                r = copy.deepcopy(base)
                anchor.addprevious(r)
                _Run(r, paragraph).text = piece.text
        dropped = [rId for r in group for rId in _hlink_ids(r)]
        for r in group:
            r.getparent().remove(r)
        for rId in dropped:
            _release(part, rId)
        changed = True
    return changed


def _substitute_url(url: str, values: Dict[str, str]) -> Tuple[str, bool, bool]:
    """``(new target, changed, emptied)`` for one link target.

    A target that is nothing but a token takes the value as written; a token
    inside a longer target (``mailto:{{email}}``) is percent-encoded, so a
    value cannot add a query to the link. *emptied* is true when a token's
    value was empty: such a link is removed rather than left pointing nowhere.
    """
    emptied = False

    def whole(match) -> Optional[str]:
        if match.re is TOKEN_RE:
            return values.get(match.group(2))
        if match.re is _URL_TOKEN_RE:
            return values.get(match.group(1))
        return values.get(match.group(2) or match.group(3))  # _ANY_URL_TOKEN_RE

    stripped = url.strip()
    for pattern in (TOKEN_RE, _URL_TOKEN_RE):
        match = pattern.fullmatch(stripped)
        if match and whole(match) is not None:
            value = whole(match).strip()
            return value, True, not value

    changed = False

    def replace(match):
        nonlocal changed, emptied
        value = whole(match)
        if value is None:
            return match.group(0)
        changed = True
        if not value.strip():
            emptied = True
        return quote(value.strip(), safe=_URL_SAFE)

    # One pass over both spellings, so a value is never scanned again: a
    # value of "{{other}}" is percent-encoded into "%7B%7Bother%7D%7D", which
    # a second pass would fill with another argument's value.
    url = _ANY_URL_TOKEN_RE.sub(replace, url)
    return url, changed, emptied


def _substitute_links(part, values: Dict[str, str]) -> List[str]:
    """Rewrite external link targets that carry tokens; returns refused ones."""
    refused: List[str] = []
    for element in part._element.xpath(_HLINK_XPATH):
        old = element.get(qn("r:id"))
        rel = part.rels.get(old or "")
        if rel is None or not rel.is_external:
            continue
        target, changed, emptied = _substitute_url(rel.target_ref, values)
        if not changed:
            continue
        if emptied or not is_safe_link_target(target):
            if not emptied:
                refused.append(target)
            element.getparent().remove(element)
            _release(part, old)
            continue
        new = part.relate_to(target, RT.HYPERLINK, is_external=True)
        if new != old:
            element.set(qn("r:id"), new)
            _release(part, old)
    return refused


def apply_template_args(presentation, values: Dict[str, str], keep_slides: bool) -> List[str]:
    """Write *values* into every token of an opened template.

    Masters and layouts (not their placeholders), and the template's own
    slides when *keep_slides*. Only declared arguments are in *values*; any
    other token stays as written. Returns the link targets refused after
    substitution, for the caller's warning.
    """
    if not values:
        return []
    refused: List[str] = []
    for owner, shapes, skip in _sources(presentation, keep_slides):
        part = owner.part
        # Links first: a value's own markdown link, written by the paragraph
        # pass, is caller text and must not have tokens filled in it.
        refused.extend(_substitute_links(part, values))
        for frame in _iter_text_frames(shapes, skip):
            for paragraph in frame.paragraphs:
                _substitute_paragraph(paragraph, values, part)
    return refused


def plain_text(value: str) -> str:
    """*value* without its markdown: where only plain text can go."""
    return "".join(segment.text for segment in iter_inline_segments(value)).replace("\n", " ")


def substitute_plain(text: str, values: Dict[str, str],
                     render: Callable[[str], str] = plain_text) -> str:
    """Fill the declared tokens of a plain string (``defaults.footer_text``)."""
    def replace(match):
        name = match.group(2)
        return render(values[name]) if name in values else match.group(0)
    return TOKEN_RE.sub(replace, text)
