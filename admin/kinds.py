"""One descriptor per template kind, for the admin views.

:mod:`admin.store` owns where a kind is *stored* — its spec directory, accepted
extensions and the spec key naming its asset. This module owns how a kind is
*presented*: its label and icon, the noun for the thing it produces, the wording
on its forms and confirmations, and whether it declares arguments at all.
:mod:`admin.sections` owns *where* it is presented — which product area's
Templates tab lists it.

The two halves are deliberately separate — ``store`` stays import-light and
FastHTML-free — but a view should only ever need this one lookup, so
:class:`KindDescriptor` re-exposes the storage fields as properties. That is
what ``store.kind_meta``'s docstring promises when it says adding a kind means
editing one table: the table for storage is there, the table for presentation is
here, and neither is a pile of ``if kind == KIND_PPTX`` branches scattered
through the views.

The split that drives most of the wording: a **docx or email** template is a
parameterised document — it declares arguments and becomes an MCP tool of its
own, so "live" means a tool is registered. A **pptx** template is a design —
layouts, theme, aspect — and becomes one more value for the ``template``
argument of ``create_powerpoint_presentation``, so "live" means the registry
has re-read it. It may declare arguments too (``{{name}}`` tokens in its
layouts, passed as ``template_args``), in the same ``args`` shape and through
the same editor. Two flags carry the difference:
:attr:`KindDescriptor.has_args` (declares arguments — every kind) and
:attr:`KindDescriptor.own_tool` (becomes a tool of its own — not pptx).
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Dict, Tuple

from admin.store import KIND_DOCX, KIND_EMAIL, KIND_PPTX, kind_meta

# Argument types offered in the argument editor.
ARG_TYPES = ("string", "int", "float", "bool", "list", "date")
# The subset a PowerPoint template can show: no conditionals and no
# multi-choice content controls there (pptx_tools.template_args).
PPTX_ARG_TYPES = ("string", "int", "float", "date")

# Every style-mapping key docx_tools.style_map recognises, grouped so the
# editor stays scannable. Keep in step with style_map's _HEADING_KEYS /
# _LIST_NUMBER_KEYS / _LIST_BULLET_KEYS / _SCALAR_KEYS —
# tests/test_admin_style_keys.py fails if the two drift apart.
STYLE_GROUPS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("Headings", tuple(f"heading_{i}" for i in range(1, 7))),
    ("Numbered lists", ("list_number", "list_number_2", "list_number_3")),
    ("Bulleted lists", ("list_bullet", "list_bullet_2", "list_bullet_3")),
    ("Other blocks", ("quote", "table", "normal", "code")),
)

#: Flattened, in display order.
STYLE_KEYS: Tuple[str, ...] = tuple(
    key for _group, keys in STYLE_GROUPS for key in keys
)

#: Media type for each asset extension, for serving a template's source file.
MEDIA_TYPES = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".html": "text/html; charset=utf-8",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".potx": "application/vnd.openxmlformats-officedocument.presentationml.template",
}


def content_disposition(filename: str, disposition: str = "attachment") -> str:
    """An RFC 6266 ``Content-Disposition`` value for *filename*.

    Not an f-string: the filename comes from a spec file, which is plain YAML a
    person can hand-write, so interpolating it raw would let a quote or a
    newline break out of the header. Emits an ASCII-safe ``filename=`` for old
    clients plus ``filename*=UTF-8''…`` so a non-ASCII name survives intact —
    a raw one would not be a legal header value at all.
    """
    from urllib.parse import quote

    ascii_name = (filename.encode("ascii", "replace").decode("ascii")
                  .replace("\\", "_").replace('"', "_"))
    ascii_name = "".join(ch if ch.isprintable() else "_" for ch in ascii_name)
    encoded = quote(filename, safe="")
    return (f'{disposition}; filename="{ascii_name}"; '
            f"filename*=UTF-8''{encoded}")


def media_type(filename: str) -> str:
    """Media type for *filename*, by extension."""
    from pathlib import Path as _Path
    return MEDIA_TYPES.get(_Path(filename).suffix.lower(),
                           "application/octet-stream")


@dataclass(frozen=True)
class KindDescriptor:
    """Everything the views need to know about one template kind."""

    kind: str
    label: str                  # "Word"
    icon: str                   # "📝"
    has_args: bool              # declares arguments (the args editor)
    name_label: str             # "Tool name" / "Template name"
    name_placeholder: str
    name_hint: str
    detail_header: str          # the middle column of the template table
    file_help: str              # how the source file is authored
    draft_hint: str             # flash after a successful upload+analysis
    save_ok: str                # confirmation when registration succeeded
    save_warn: str              # confirmation when it did not
    save_disabled: str          # confirmation when it is off on purpose
    preview_label: str
    preview_hint: str = ""
    section_blurb: str = ""     # extra prose under the index section heading
    # Confirmation when the new version could not be built but the previous
    # one is still serving (#192). Empty for a kind with no live tool to keep.
    save_warn_kept: str = ""
    # Becomes an MCP tool of its own. False for pptx: a presentation template
    # is a value of create_powerpoint_presentation's 'template' argument.
    own_tool: bool = True
    # The types the argument editor offers for this kind.
    arg_types: Tuple[str, ...] = ARG_TYPES

    # -- storage metadata, delegated so a view needs one lookup --------------

    @property
    def _meta(self) -> Dict[str, Any]:
        return kind_meta(self.kind)

    @property
    def subdir(self) -> str:
        return self._meta["subdir"]

    @property
    def asset_ext(self) -> str:
        """The canonical extension, used when deriving a filename from a name."""
        return self._meta["asset_ext"]

    @property
    def asset_exts(self) -> Tuple[str, ...]:
        """Every extension accepted on upload."""
        return tuple(self._meta["asset_exts"])

    @property
    def master_file(self) -> str:
        """The hand-written master YAML's filename, beside the ``*.d`` dir."""
        subdir = self.subdir
        stem = subdir[:-2] if subdir.endswith(".d") else subdir
        return f"{stem}.yaml"

    @property
    def path_key(self) -> str:
        """The spec key naming the asset file (``docx_path``, ``pptx_path``…)."""
        return self._meta["path_key"]

    @property
    def accept(self) -> str:
        """The accepted extensions as an HTML ``accept`` list."""
        return ",".join(self.asset_exts)

    def detail_cell(self, spec: Dict[str, Any]) -> str:
        """The middle column for *spec* in the template table.

        Argument count for a kind that becomes a tool; for a presentation
        template, what distinguishes one in the list is whether it is the
        default.
        """
        if self.own_tool:
            return str(len(spec.get("args") or []))
        return "★ default" if spec.get("default") else "—"


_DOCX = KindDescriptor(
    kind=KIND_DOCX,
    label="Word",
    icon="📝",
    has_args=True,
    name_label="Tool name",
    name_placeholder="e.g. formal_letter",
    name_hint="Letters, digits and underscores — this is what the AI calls.",
    detail_header="Args",
    file_help="Word",
    draft_hint="Analyzed {filename} — review the arguments below, preview, then save.",
    save_ok="Saved — the tool '{name}' is now live and ready for the AI to use.",
    save_warn="Saved, but the tool '{name}' could not be registered (check the logs).",
    save_warn_kept="Saved, but the new version of '{name}' could not be built, so the "
                   "AI keeps the previous version's arguments and style mapping — "
                   "rendering whatever Word file is stored now — until the server "
                   "restarts or the template is switched off. Check the logs, fix "
                   "the template and save again.",
    save_disabled="Saved. '{name}' stays disabled, so the AI cannot call it — "
                  "enable it from the template list when you are ready.",
    preview_label="Preview",
)

_EMAIL = KindDescriptor(
    kind=KIND_EMAIL,
    label="Email",
    icon="✉️",
    has_args=True,
    name_label="Tool name",
    name_placeholder="e.g. welcome_email",
    name_hint="Letters, digits and underscores — this is what the AI calls.",
    detail_header="Args",
    file_help="any HTML editor",
    draft_hint="Analyzed {filename} — review the arguments below, preview, then save.",
    save_ok="Saved — the tool '{name}' is now live and ready for the AI to use.",
    save_warn="Saved, but the tool '{name}' could not be registered (check the logs).",
    save_warn_kept="Saved, but the new version of '{name}' could not be built, so the "
                   "AI keeps using the previous version until the server restarts or "
                   "the template is switched off. Check the logs, fix the template "
                   "and save again.",
    save_disabled="Saved. '{name}' stays disabled, so the AI cannot call it — "
                  "enable it from the template list when you are ready.",
    preview_label="Preview",
)

_PPTX = KindDescriptor(
    kind=KIND_PPTX,
    label="PowerPoint",
    icon="📊",
    has_args=True,
    own_tool=False,
    arg_types=PPTX_ARG_TYPES,
    name_label="Template name",
    name_placeholder="e.g. corporate_16_9",
    name_hint="Letters, digits and underscores — this is the value passed as the "
              "'template' argument when generating a deck.",
    detail_header="Default",
    file_help="PowerPoint",
    draft_hint="Analyzed {filename} — check the layouts below, preview a sample deck, "
               "then save.",
    # No tool is created for a presentation template, so calling one "live"
    # would be a lie; what changed is the set of templates the presentation
    # tool can build on.
    save_ok="Saved — '{name}' is now one of the templates the presentation tool "
            "can build on.",
    save_disabled="Saved. '{name}' stays disabled, so the presentation tool will "
                  "not offer it — enable it from the template list when you are "
                  "ready.",
    save_warn="Saved, but '{name}' did not come back out of the template registry — "
              "check that its file is in custom_templates/ and see the logs.",
    preview_label="Preview sample deck",
    preview_hint="Preview builds a six-slide sample deck on this template, using the "
                 "layout choices above — including ones you have not saved yet.",
    section_blurb="Designs the presentation tool can build on. These are not tools of "
                  "their own — they are choices for its 'template' argument.",
)

DESCRIPTORS: Dict[str, KindDescriptor] = {d.kind: d for d in (_DOCX, _EMAIL, _PPTX)}

#: Every supported kind. The order no longer decides a page's layout — each
#: kind is listed on its own section's Templates tab — but it is still the
#: order anything iterating the kinds reports them in.
KINDS: Tuple[str, ...] = tuple(DESCRIPTORS)


def descriptor(kind: str) -> KindDescriptor:
    """The descriptor for *kind*, or ``KeyError`` if it is not a known kind."""
    return DESCRIPTORS[kind]


def is_kind(kind: str) -> bool:
    return kind in DESCRIPTORS

