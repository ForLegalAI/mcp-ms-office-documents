"""The ``{{name}}`` token grammar for template arguments, as pure functions.

A template author types ``{{name}}`` into a template and the caller supplies
the value. Word's dynamic templates have done this since they were added; the
PowerPoint templates gained it later (``pptx_tools.template_args``), and this
module is the part the two can share without touching either format's XML:

* the token pattern — ``{{name}}``, or ``{{{name}}}`` with the same meaning,
  the two spellings Word accepts. Unlike Word's ``PLACEHOLDER_PATTERN`` it
  does not match the lopsided ``{{{name}}``;
* finding tokens, near misses and conditional markers in a string, for
  validation and for the admin's template analysis;
* :func:`plan_runs`, which works out how a paragraph's runs must be rebuilt
  when a token was split across several of them — Office splits runs freely
  (spell-check, a language tag, an edit in the middle of a word), so a token
  is often spread over two or three.

Word still uses its own pattern and run handling; moving it onto this module is
a follow-up, not something this module requires.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence

#: An argument name: what both template kinds accept.
NAME = r"[a-zA-Z_][a-zA-Z0-9_]*"

#: ``{{name}}`` or ``{{{name}}}``; group 2 is the name. The conditional group
#: keeps the braces balanced and the lookarounds refuse a stray brace beside
#: them, so ``{{{name}}`` and ``{{name}}}`` are not tokens.
TOKEN_RE = re.compile(r"(?<!\{)\{\{(\{)?(" + NAME + r")(?(1)\})\}\}(?!\})")

#: Anything shaped like a token that is not one: spaces inside the braces, a
#: hyphen or an accented letter in the name. Reported, never substituted.
_TOKEN_LIKE_RE = re.compile(r"\{\{[^{}\n]{1,80}\}\}")

#: A token with one brace too many on one side.
_LOPSIDED_RE = re.compile(r"\{\{\{" + NAME + r"\}\}(?!\})|(?<!\{)\{\{" + NAME + r"\}\}\}")

#: Word's conditional markers, ``{{#if x}}``, ``{{^if x}}`` and ``{{/if}}``.
_CONDITIONAL_RE = re.compile(r"\{\{\s*(?:[#^]if\s+" + NAME + r"|/if)\s*\}\}")


def find_tokens(text: str) -> List[str]:
    """The argument names *text* refers to, in order, each once."""
    seen: List[str] = []
    for match in TOKEN_RE.finditer(text or ""):
        name = match.group(2)
        if name not in seen:
            seen.append(name)
    return seen


def find_conditional_markers(text: str) -> List[str]:
    """Conditional markers in *text*, as written."""
    return [m.group(0) for m in _CONDITIONAL_RE.finditer(text or "")]


def find_near_misses(text: str) -> List[str]:
    """Strings that look like a token but will not be substituted.

    ``{{ name }}``, ``{{first-name}}``, ``{{Jméno}}``, ``{{{name}}`` — the
    usual typing mistakes. Conditional markers are not near misses; they are reported on
    their own.
    """
    found: List[str] = [m.group(0) for m in _LOPSIDED_RE.finditer(text or "")]
    for match in _TOKEN_LIKE_RE.finditer(text or ""):
        candidate = match.group(0)
        if TOKEN_RE.fullmatch(candidate) or _CONDITIONAL_RE.fullmatch(candidate):
            continue
        if TOKEN_RE.search(candidate):
            continue
        if candidate not in found:
            found.append(candidate)
    return found


@dataclass(frozen=True)
class Piece:
    """One run of a rebuilt paragraph.

    ``kind`` is ``"text"`` — literal text that keeps the format of run
    ``run`` — or ``"token"`` — the argument ``text`` names, to be written in
    the format of run ``run``, the run the token starts in.
    """

    kind: str
    run: int
    text: str


def plan_runs(run_texts: Sequence[str],
              wanted: Callable[[str], bool]) -> Optional[List[Piece]]:
    """How to rebuild a group of adjacent runs so each wanted token is whole.

    *run_texts* are the texts of runs that sit next to each other in one
    paragraph; a token may start in one and end in another. *wanted* says
    which names to substitute — a token whose name it refuses is left as
    literal text.

    Returns the new run sequence as :class:`Piece` records, or None when
    there is nothing to substitute, so the caller can leave the runs alone.
    Literal text keeps the run it came from; a token takes the format of the
    run it starts in, which is the format the author gave the ``{{`` — the
    same rule Word's placeholder replacement follows.
    """
    joined = "".join(run_texts)
    matches = [m for m in TOKEN_RE.finditer(joined) if wanted(m.group(2))]
    if not matches:
        return None

    bounds = []
    start = 0
    for text in run_texts:
        bounds.append((start, start + len(text)))
        start += len(text)

    def run_at(offset: int) -> int:
        for index, (lo, hi) in enumerate(bounds):
            if lo <= offset < hi:
                return index
        return len(bounds) - 1

    def literal(lo: int, hi: int) -> List[Piece]:
        pieces = []
        for index, (run_lo, run_hi) in enumerate(bounds):
            a, b = max(lo, run_lo), min(hi, run_hi)
            if a < b:
                pieces.append(Piece("text", index, joined[a:b]))
        return pieces

    pieces: List[Piece] = []
    position = 0
    for match in matches:
        pieces.extend(literal(position, match.start()))
        pieces.append(Piece("token", run_at(match.start()), match.group(2)))
        position = match.end()
    pieces.extend(literal(position, len(joined)))
    return pieces
