"""The template pages: the index, the new-template form, and the editor.

Three kinds share these views. A docx or email template is a parameterised
document, so its editor is an argument table; a pptx template is a design, so
its editor is a layout-role map and deck defaults. Where the two genuinely
differ they get their own function (:func:`edit_form` dispatches); where they
only differ in wording, the wording comes from
:class:`~admin.kinds.KindDescriptor` and the markup is shared.
"""
from __future__ import annotations

import dataclasses
from typing import Any, Dict, List, Optional

from fasthtml.common import (
    A, Button, Code, Div, Form, Input, Li, Option, P, Pre, Select, Span,
    Template, Textarea, Th, Tr, Td, Ul,
)

from admin import components as c
from admin.analysis import (
    Analysis, PptxAnalysis, pptx_placeholders, propose_args_from_controls, reconcile,
)
from admin.kinds import ARG_TYPES, STYLE_GROUPS, descriptor
from admin.sections import section_for_kind
from admin.store import KIND_DOCX, KIND_PPTX
from admin.views.shell import back_link, form_actions, kind_page, name_field
from pptx_tools.template_args import canonical_type
from template_registry import is_enabled

# ---------------------------------------------------------------------------
# Template table
# ---------------------------------------------------------------------------


def _enabled_toggle(ctx, kind: str, name: str, enabled: bool, csrf: str):
    """The Enable / Disable button for one row.

    A POST, not a link: it changes server state, and a crawler or a prefetch
    following a GET would take a template off the air.
    """
    return c.post_form(
        ctx.u(f"/{kind}/{name}/enabled"),
        c.hidden("enabled", "" if enabled else "true"),
        Button("Disable" if enabled else "Enable", type="submit",
               cls="btn btn-secondary btn-sm",
               title=("Keep the configuration but stop the AI calling it"
                      if enabled else "Put the tool back on the server")),
        csrf=csrf, cls="inline-form",
    )


def template_table(ctx, kind: str, csrf: str = ""):
    """Every managed template of *kind*, plus read-only ones from the master YAML."""
    d = descriptor(kind)
    managed = ctx.store.list_specs(kind)
    managed_names = {s.get("name") for s in managed}
    live = set(ctx.live_names(kind))

    rows = []
    for spec in managed:
        name = spec.get("name")
        enabled = is_enabled(spec)
        rows.append(Tr(
            Td(A(name, href=ctx.u(f"/{kind}/{name}/edit"))),
            Td(d.detail_cell(spec)),
            Td(c.status_badge(name in live, enabled)),
            Td(c.action_bar(
                A("Edit", href=ctx.u(f"/{kind}/{name}/edit"), cls="btn btn-secondary btn-sm"),
                A("Clone", href=ctx.u(f"/{kind}/{name}/clone"),
                  cls="btn btn-secondary btn-sm",
                  title="Start a new template from this one"),
                _enabled_toggle(ctx, kind, name, enabled, csrf),
                A("Delete", href=ctx.u(f"/{kind}/{name}/delete"), cls="btn btn-danger btn-sm"),
            )),
        ))
    # Hand-written master-YAML templates that no managed spec overrides.
    # Listed from the YAML rather than from the live tool names, so one that
    # is disabled or failed to register is still shown, inspectable and
    # adoptable rather than simply absent (#167).
    for spec in ctx.unmanaged_master_specs(kind):
        name = spec.get("name")
        rows.append(Tr(
            Td(A(name, href=ctx.u(f"/{kind}/{name}/master"))),
            Td(d.detail_cell(spec)),
            Td(c.status_badge(name in live, is_enabled(spec))),
            Td(c.action_bar(
                A("Inspect", href=ctx.u(f"/{kind}/{name}/master"),
                  cls="btn btn-secondary btn-sm"),
                c.badge("master YAML", "ro", plain=True),
            )),
        ))

    # Every kind keeps a create link in both states. When the empty state was
    # the only one that had one, adding a template removed the only route to
    # the page that made it — invisible for Word and Email, which the top bar
    # also covered, but a dead end for PowerPoint, which it did not (#157).
    # The top bar no longer carries "New …" at all, so the button on this tab
    # is now the only one and must be present whether or not the list is.
    if not rows:
        return c.empty_state(
            f"No {d.label} templates yet.",
            A(f"Create your first {d.label} template",
              href=ctx.u(f"/new/{kind}"), cls="btn btn-primary"),
            icon=d.icon,
        )
    return c.data_table(["Name", d.detail_header, "Status", "Actions"], rows)


def new_template_button(ctx, kind: str, cls: str = "btn btn-primary"):
    """The create action for *kind*, for the Templates tab's header."""
    d = descriptor(kind)
    return A(f"+ New {d.label} template", href=ctx.u(f"/new/{kind}"), cls=cls)


def templates_panel(ctx, kind: str, csrf: str = ""):
    """The Templates tab: just the list.

    The create action lives in the page header (the section route adds it) and,
    when the list is empty, in the empty state. It is deliberately not on this
    card as well: three copies of one button on one screen reads as a mistake,
    and two is already what #157 needs — one that is there whatever the list
    is doing, and one where a first-time admin is looking.

    Returns the panel only — :func:`admin.views.sections.section_page` wraps
    it — so the same body can be rendered under any section without this
    module knowing which one it belongs to.
    """
    d = descriptor(kind)
    return c.card(
        template_table(ctx, kind, csrf),
        title=f"{d.label} templates", level=2,
        subtitle=d.section_blurb or None,
    )


# ---------------------------------------------------------------------------
# Argument editor
# ---------------------------------------------------------------------------


def arg_row(arg: Optional[Dict[str, Any]] = None, cond: bool = False,
            types=ARG_TYPES):
    """One editable argument row (parallel-indexed fields + remove button).

    The fields carry no ids: they repeat once per row under the same names, so
    an id would not be unique. The column headers label them instead.
    """
    arg = arg or {}
    name = arg.get("name", "")
    atype = str(arg.get("type", "string")).lower()
    required = bool(arg.get("required", True))
    default = arg.get("default", "")
    if isinstance(default, list):  # a multi-choice default, shown like its options
        default = ", ".join(map(str, default))
    desc = arg.get("description", "")
    options = ", ".join(map(str, arg.get("enum") or []))

    type_opts = [Option(t, value=t, selected=(t == atype)) for t in types]
    req_opts = [
        Option("required", value="true", selected=required),
        Option("optional", value="false", selected=not required),
    ]
    name_cell = [Input(name="arg_name", value=name, placeholder="argument_name")]
    if cond:
        name_cell.append(c.badge("if", "if", title="Conditional flag"))
    return Tr(
        Td(*name_cell, cls="col-name"),
        Td(Select(*type_opts, name="arg_type"), cls="col-type"),
        Td(Select(*req_opts, name="arg_required"), cls="col-req"),
        Td(Input(name="arg_default", value="" if default in (None,) else str(default),
                 placeholder="optional"), cls="col-def"),
        Td(Input(name="arg_enum", value=options, placeholder="a, b, c"), cls="col-opt"),
        Td(Input(name="arg_desc", value=desc, placeholder="what this is, for the AI")),
        Td(Button("✕", type="button", cls="btn-icon", title="Remove",
                  onclick="adminRemoveRow(this)"), cls="col-x"),
        cls="arg-row",
    )


def _arg_rows(spec: Dict[str, Any], analysis: Optional[Analysis]):
    """Declared args first, then detected-but-undeclared placeholders.

    No blank spares — users add rows with the "Add argument" button.
    """
    cond_set = set(analysis.conditionals) if analysis else set()
    existing = spec.get("args") or []
    existing_names = {a.get("name") for a in existing if isinstance(a, dict)}
    rows = [arg_row(a, cond=a.get("name") in cond_set) for a in existing]
    if analysis:
        for ph in analysis.placeholders:
            if ph not in existing_names:
                is_cond = ph in cond_set
                rows.append(arg_row(
                    {"name": ph, "type": "bool" if is_cond else "string",
                     "required": not is_cond, "description": ""}, cond=is_cond))
                existing_names.add(ph)
        for cond in analysis.conditionals:
            if cond not in existing_names:
                rows.append(arg_row({"name": cond, "type": "bool", "required": False,
                                     "description": ""}, cond=True))
                existing_names.add(cond)
        # Tagged content controls: the control says what the argument is.
        for name, proposal in propose_args_from_controls(analysis).items():
            if name not in existing_names:
                rows.append(arg_row(proposal))
                existing_names.add(name)
    return rows or [arg_row()]


def builtin_style_names() -> Dict[str, Optional[str]]:
    """What each style-mapping key resolves to when nothing overrides it.

    Read off the renderer's own defaults rather than restated here, so the
    editor cannot drift from what a document actually gets.
    """
    from docx_tools.style_map import DEFAULT_STYLE_MAP as d

    names: Dict[str, Optional[str]] = {}
    for i, value in enumerate(d.heading, start=1):
        names[f"heading_{i}"] = value
    for i, value in enumerate(d.list_number):
        names["list_number" if i == 0 else f"list_number_{i + 1}"] = value
    for i, value in enumerate(d.list_bullet):
        names["list_bullet" if i == 0 else f"list_bullet_{i + 1}"] = value
    for key in ("quote", "table", "normal", "code"):
        names[key] = getattr(d, key, None)
    return names


def _inherited_label(key: str, global_mapping: Dict[str, Any],
                     builtin: Dict[str, Optional[str]]) -> str:
    """The "leave this alone" option's label, saying what that actually means.

    It used to read "(use built-in)", which is a lie wherever the global
    style_mapping overrides that key — there it means "use the global
    mapping", and nothing on screen said what the global mapping was (#161).
    """
    inherited = (global_mapping or {}).get(key)
    if inherited:
        return f"(inherit from global: {inherited})"
    default = builtin.get(key)
    return f"(use built-in: {default})" if default else "(use built-in: none)"


def style_mapping_block(analysis: Optional[Analysis], spec: Dict[str, Any],
                        global_mapping: Optional[Dict[str, Any]] = None):
    """The per-template style map: every key style_map recognises, grouped."""
    styles = (analysis.styles_present if analysis else []) or []
    current = (spec or {}).get("style_mapping") or {}
    builtin = builtin_style_names()

    groups = []
    for title, keys in STYLE_GROUPS:
        fields = []
        for key in keys:
            cur = current.get(key, "")
            opts = [Option(_inherited_label(key, global_mapping, builtin),
                           value="__default__", selected=not cur)]
            opts += [Option(s, value=s, selected=(s == cur)) for s in styles]
            fields.append(c.field(key, Select(*opts, name=f"style_{key}")))
        groups.append(Div(P(title, cls="group-title"),
                          Div(*fields, cls="role-grid")))

    note = P("Only needed if your Word template renames the built-in styles. "
             "Each dropdown lists the styles your document actually defines; "
             "leaving one alone keeps what its label says.", cls="muted")
    if not styles:
        note = P("The template's styles could not be read, so there is nothing "
                 "to choose from here.", cls="muted")
    return c.details_block(
        "Advanced — map markdown styles to your template's own style names",
        note, *groups,
    )


def spec_yaml_block(spec: Dict[str, Any], managed: bool = True):
    """The YAML this template is stored as, read-only (#163).

    The YAML *is* the documented interface — config/*.yaml is hand-written and
    docs/templates.md teaches templates in it — so a template built by
    clicking should be readable in the same vocabulary.

    *managed* is False on the master-YAML detail page, where the UI wrote
    nothing: saying it did would be a plain lie on the one page whose whole
    point is that the file belongs to the admin (#167).
    """
    from admin.store import FileTemplateStore

    try:
        text = FileTemplateStore.dump_spec(spec)
    except Exception:  # pragma: no cover - a spec that will not serialise
        return None
    caption = (
        "Read-only. This is what the UI wrote into the template directory, "
        "merged on top of the hand-written master file at load time."
        if managed else
        "Read-only, and written by you: this is the entry as it stands in "
        "your master YAML file."
    )
    return c.details_block(
        "The YAML this is stored as",
        P(caption, cls="muted"),
        Pre(Code(text), cls="yaml-view"),
    )


# ---------------------------------------------------------------------------
# Analysis reports
# ---------------------------------------------------------------------------


def analysis_report(analysis, spec: Dict[str, Any]):
    if isinstance(analysis, PptxAnalysis):
        return pptx_analysis_report(analysis, spec)
    rec = reconcile(analysis, spec.get("args") or [])
    cond_set = set(analysis.conditionals)
    # c.static_row, not c.field: these are read-only reports, not controls.
    items: List[Any] = [
        c.static_row("Detected placeholders", c.chips(analysis.placeholders)),
        c.static_row("Detected conditionals",
                     c.chips(analysis.conditionals, cond_set)),
    ]
    if analysis.missing_required_styles:
        items.append(c.flash(
            "⚠ The document is missing some Word styles the renderer uses: "
            + ", ".join(analysis.missing_required_styles)
            + ". Lists/headings using them will fall back to the default style.", "warn"))
    for w in analysis.warnings:
        items.append(c.flash("⚠ " + w, "warn"))
    if rec.orphan_args:
        items.append(c.flash("Args with no matching placeholder (they'll be ignored by "
                             "the document): " + ", ".join(rec.orphan_args), "warn"))
    if rec.non_bool_conditions:
        items.append(c.flash("Conditional flags should be type 'bool': "
                             + ", ".join(rec.non_bool_conditions), "warn"))
    if any(cc.get("tag") or cc.get("supported") for cc in analysis.content_controls):
        items.append(c.static_row("Content controls", _content_controls_table(analysis)))
    for issue in rec.control_issues:
        items.append(c.flash("⚠ " + issue, "warn"))
    return c.card(*[i for i in items if i is not None],
                  title="What we found in the document")


#: How a control kind reads in the admin (docx_tools.content_controls kinds).
_CONTROL_KIND_LABELS = {
    "checkbox": "check box", "dropdown": "drop-down list", "text": "plain text",
    "richtext": "rich text", "combobox": "combo box", "date": "date picker",
    "picture": "picture", "repeating": "repeating section", "other": "other",
}


def _content_controls_table(analysis):
    """Each Word content control: its tag, kind, title and what it will do.

    An untagged control of a kind that is never filled (a page-number field in
    a footer, a building block) is left out: it is noise, not a missing tag.
    """
    rows = []
    for cc in analysis.content_controls:
        if not cc.get("tag") and not cc.get("supported"):
            continue
        if not cc.get("tag"):
            status = Span("no tag — left as is", cls="muted")
        elif not cc.get("supported"):
            status = Span("not filled yet", cls="muted")
        else:
            status = "filled from " + cc["name"]
        rows.append(Tr(
            Td(Code(cc["tag"]) if cc.get("tag") else Span("—", cls="muted")),
            Td(_CONTROL_KIND_LABELS.get(cc.get("kind"), cc.get("kind", ""))),
            Td(cc.get("alias") or Span("—", cls="muted")),
            Td(", ".join(cc.get("items") or []) or Span("—", cls="muted")),
            Td(status),
        ))
    return c.data_table(["Tag", "Kind", "Title", "Items", "Effect"], rows)


def pptx_analysis_report(analysis: PptxAnalysis, spec: Optional[Dict[str, Any]] = None):
    """What we found in a PowerPoint template: size, layouts, roles, theme,
    and its ``{{name}}`` placeholders against the declared arguments."""
    rows = [
        Tr(
            Td(layout.name),
            Td(c.chip(layout.role) if layout.role
               else Span("name it explicitly", cls="muted")),
            Td(c.chips(layout.placeholders)),
            Td("—" if layout.has_footer else Span("no footer", cls="muted")),
        )
        for layout in analysis.layouts
    ]

    area = analysis.content_area
    if area:
        # The same x/y/w/h percentages docs/templates.md shows, because they
        # are what a caller positioning a blank slide's elements writes.
        content_area = Span(
            Code(f"x {area['x']}  y {area['y']}  w {area['w']}  h {area['h']}"),
            Span(f" — read from '{area['layout']}'", cls="muted"),
        )
    else:
        content_area = Span("none declared; a fixed band is used instead",
                            cls="muted")

    facts = Div(
        c.static_row("Slide size",
                    Span(f"{analysis.slide_size} ({analysis.aspect})"
                         if analysis.slide_size else "unknown")),
        c.static_row("Content area", content_area),
        c.static_row("Theme fonts",
                    Span(", ".join(f"{k}: {v}" for k, v in analysis.theme_fonts.items())
                         or "not declared",
                         cls="muted" if not analysis.theme_fonts else "")),
        c.static_row("Theme colours",
                    Span(*[c.swatch(k, v) for k, v in analysis.theme_colors.items()])
                    if analysis.theme_colors else Span("not declared", cls="muted")),
        cls="facts",
    )

    items: List[Any] = [facts]
    # What the builder fills for this spec: the footer default's tokens and,
    # when the spec keeps them, the template slides' too.
    placeholders = pptx_placeholders(analysis, spec)
    if placeholders:
        items.append(c.static_row("Detected placeholders", c.chips(placeholders)))
    for w in analysis.warnings:
        items.append(c.flash("⚠ " + w, "warn"))
    args = (spec or {}).get("args") or []
    rec = reconcile(dataclasses.replace(analysis, placeholders=placeholders), args)
    if rec.missing_args:
        items.append(c.flash("Placeholders with no argument (left as written in the "
                             "deck): " + ", ".join(rec.missing_args), "warn"))
    if rec.orphan_args:
        items.append(c.flash("Args with no matching placeholder (they'll be ignored by "
                             "the deck): " + ", ".join(rec.orphan_args), "warn"))
    # canonical_type, not the kind's arg_types: "str" and "integer" are spellings
    # the builder accepts, and only bool and list are left unpublished.
    unsupported = [a.get("name") for a in args if isinstance(a, dict)
                   and canonical_type(a.get("type")) is None]
    if unsupported:
        items.append(c.flash("A PowerPoint template cannot show bool or list "
                             "arguments; these are not offered to the AI: "
                             + ", ".join(map(str, unsupported)), "warn"))
    if rows:
        items.append(c.data_table(
            ["Layout", "Detected role", "Placeholders", "Footer"], rows))
    return c.card(*items, title="What we found in the template")


# ---------------------------------------------------------------------------
# Edit forms
# ---------------------------------------------------------------------------


def edit_form(ctx, kind: str, spec: Dict[str, Any],
              analysis, is_new: bool, csrf: str = ""):
    if kind == KIND_PPTX:
        return _pptx_edit_form(ctx, spec, analysis, is_new, csrf)
    return _document_edit_form(ctx, kind, spec, analysis, is_new, csrf)


def _form_shell(ctx, kind: str, spec: Dict[str, Any], is_new: bool,
                csrf: str, asset_filename: str, *cards):
    """The ``<form>`` every editor shares: hidden state, cards, action bar."""
    return Form(
        c.csrf_input(csrf),
        c.hidden("kind", kind),
        c.hidden("asset_filename", asset_filename),
        # What the template is called *now*, so the save route can tell a
        # rename from an edit. The visible name input is editable in both
        # states (#165).
        c.hidden("original_name", spec.get("name", "")) if not is_new else None,
        *cards,
        form_actions(ctx, kind, "" if is_new else spec.get("name", "")),
        action=ctx.u(f"/{kind}/save"), method="post",
    )


def _document_edit_form(ctx, kind: str, spec: Dict[str, Any],
                        analysis: Optional[Analysis], is_new: bool, csrf: str = ""):
    d = descriptor(kind)
    annotations = spec.get("annotations") or {}

    details = c.card(
        name_field(kind, spec.get("name", ""), is_new),
        c.field("Title", Input(name="title", value=annotations.get("title", ""),
                               placeholder="Friendly name shown to the user")),
        c.field("Description",
                Textarea(spec.get("description", ""), name="description", rows="3",
                         placeholder="Tell the AI when and how to use this template."),
                hint="This is the instruction the AI sees when choosing the tool."),
        title="Tool details",
    )

    args = c.card(
        P("Every placeholder, conditional and tagged content control in your "
          "document needs an argument. We pre-filled them from the document — adjust "
          "types and descriptions, then save. Options (comma-separated) make the "
          "argument a choice; with type list, several may be chosen.", cls="muted"),
        c.data_table(
            [Th("Name", cls="col-name"), Th("Type", cls="col-type"),
             Th("Required", cls="col-req"), Th("Default", cls="col-def"),
             Th("Options", cls="col-opt"), Th("Description"), Th("", cls="col-x")],
            _arg_rows(spec, analysis),
            cls="args-table", body_id="argrows",
        ),
        Div(Button("+ Add argument", type="button", cls="btn btn-secondary btn-sm",
                   onclick="adminAddArgRow()"), style="margin-top:.6rem"),
        title="Arguments",
    )

    cards = [details, args]
    if kind == KIND_DOCX:
        cards.append(c.card(style_mapping_block(analysis, spec,
                                                ctx.global_style_mapping)))
    return _form_shell(ctx, kind, spec, is_new, csrf, spec.get(d.path_key, ""), *cards)


def _pptx_edit_form(ctx, spec: Dict[str, Any], analysis: Optional[PptxAnalysis],
                    is_new: bool, csrf: str = ""):
    """The PowerPoint template form.

    Mostly about the design: which layout plays each slide role, and the
    deck-wide defaults. Its arguments use the same editor as a Word
    template's, offering only the types a deck can show.
    """
    from pptx_tools.layouts import ROLES

    kind = KIND_PPTX
    configured = spec.get("layouts") or {}
    defaults = spec.get("defaults") or {}
    detected = analysis.role_map if analysis else {}
    layout_names = analysis.layout_names if analysis else []

    details = c.card(
        name_field(kind, spec.get("name", ""), is_new),
        c.field("Description",
                Textarea(spec.get("description", ""), name="description", rows="3",
                         placeholder="When should the AI reach for this deck? "
                                     "e.g. 'Brand deck, widescreen. Use for "
                                     "client-facing work.'"),
                hint="This is what the AI sees when choosing between templates."),
        c.checkbox_field("is_default", "Use this template when none is named",
                         checked=bool(spec.get("default"))),
        c.checkbox_field("strip_slides",
                         "Drop any slides the template file itself contains",
                         checked=bool(spec.get("strip_slides", True)),
                         hint="Sample slides a designer left in the file never belong "
                              "in generated output. Leave this on unless you know "
                              "otherwise."),
        title="Template details",
    )

    # One dropdown per role, populated from the template's real layout names.
    role_fields = []
    for role in ROLES:
        current = configured.get(role, "")
        auto = detected.get(role)
        opts = [Option(f"(auto-detected: {auto})" if auto else "(not detected)",
                       value="", selected=not current)]
        opts += [Option(n, value=n, selected=(n == current)) for n in layout_names]
        role_fields.append(c.field(
            role, Select(*opts, name=f"layout_{role}"),
            hint=None if auto else "No layout matches this role — slides needing it "
                                   "fall back by position unless you pick one.",
            hint_cls="muted warn-text",
        ))

    layouts = c.card(
        P("Layouts are matched automatically by their placeholders, so most templates "
          "need nothing here. Override a role only when the automatic choice is wrong, "
          "or when it says 'not detected'.", cls="muted"),
        Div(*role_fields, cls="role-grid"),
        title="Layout for each slide role",
    )

    deck_defaults = c.card(
        P("Applied when the tool call does not set the same option.", cls="muted"),
        c.field("Footer text",
                Input(name="default_footer_text",
                      value=defaults.get("footer_text", "") or "",
                      placeholder="e.g. ACME s.r.o. · Confidential")),
        c.field("Language",
                Input(name="default_language", value=defaults.get("language", "") or "",
                      placeholder="e.g. cs-CZ"),
                hint="BCP-47 tag stamped on every text run, so the deck is proof-read "
                     "in the right language."),
        c.checkbox_field("default_slide_numbers", "Show slide numbers",
                         checked=bool(defaults.get("show_slide_numbers"))),
        title="Deck defaults",
    )

    return _form_shell(ctx, kind, spec, is_new, csrf, spec.get("pptx_path", ""),
                       details, _pptx_args_card(spec, analysis), layouts, deck_defaults)


def _pptx_arg_rows(spec: Dict[str, Any], analysis: Optional[PptxAnalysis]):
    """Declared args first, then placeholders found in the file but not declared."""
    types_offered = descriptor(KIND_PPTX).arg_types
    rows = []
    names = set()
    for arg in spec.get("args") or []:
        if isinstance(arg, dict):
            canonical = canonical_type(arg.get("type"))
            if canonical is None:
                # A bool or list arg keeps its own type as an option, or the
                # select would fall back to "string" and a save would publish
                # an argument the report says is not offered.
                types = types_offered + (str(arg.get("type")).lower(),)
            else:
                arg, types = {**arg, "type": canonical}, types_offered
            rows.append(arg_row(arg, types=types))
            names.add(arg.get("name"))
    for name in pptx_placeholders(analysis, spec):
        if name not in names:
            rows.append(arg_row({"name": name, "type": "string", "required": True,
                                 "description": ""}, types=types_offered))
            names.add(name)
    return rows


def _pptx_args_card(spec: Dict[str, Any], analysis: Optional[PptxAnalysis]):
    """The argument editor, for the ``{{name}}`` placeholders of a deck."""
    rows = _pptx_arg_rows(spec, analysis)
    return c.card(
        P("Placeholders like {{presenter}} in the template's layouts, slide master "
          "or deck footer, filled by the presentation tool's template_args. We "
          "pre-filled every placeholder found in the file. Most templates have "
          "none — then leave this empty.", cls="muted"),
        c.data_table(
            [Th("Name", cls="col-name"), Th("Type", cls="col-type"),
             Th("Required", cls="col-req"), Th("Default", cls="col-def"),
             Th("Options", cls="col-opt"), Th("Description"), Th("", cls="col-x")],
            rows,
            cls="args-table", body_id="argrows",
        ),
        # "Add argument" clones this row rather than the page-wide one, so a
        # new row offers only the types a deck can show.
        Template(arg_row(types=descriptor(KIND_PPTX).arg_types), id="argrow-template"),
        title="Arguments",
        actions=[Button("+ Add argument", type="button", cls="btn btn-secondary btn-sm",
                        onclick="adminAddArgRow()")],
    )


# ---------------------------------------------------------------------------
# Whole pages
# ---------------------------------------------------------------------------


def _authoring_help(kind: str):
    """How a template of this kind is authored, as a collapsible block."""
    d = descriptor(kind)
    if not d.own_tool:
        return _pptx_help()
    blocks = [
        P("Author your document in ", d.file_help,
          " and insert placeholders like ", c.chip("{{recipient_name}}"),
          " wherever a value should go."),
    ]
    if kind == KIND_DOCX:
        blocks.append(
            P("Wrap optional content in ", c.chip("{{#if include_clause}}"),
              " … ", c.chip("{{/if}}"),
              " to show it only when a flag is set.", cls="muted"))
    blocks.append(
        P("When you upload, we scan the file, list every placeholder, and pre-build "
          "the argument form for you. Nothing goes live until you press Save.",
          cls="muted"))
    return c.details_block("How does this work?", *blocks)


def _pptx_help():
    """How a presentation template differs from the other two kinds."""
    return c.details_block(
        "How does this work?",
        P("A PowerPoint template is a ", c.chip("design"),
          " first: what it contributes is the slide master, the layouts, the theme "
          "fonts and the colour palette."),
        P("It can also carry placeholders, the way a Word template does: type ",
          c.chip("{{presenter}}"), " into a text box on a layout or the slide master "
          "and declare it below as an argument. The presentation tool fills it from "
          "its ", c.chip("template_args"), ". Use a plain text box: text inside a "
          "layout's placeholders (title, footer, slide number) never reaches a "
          "slide. For the footer, use the deck default's footer text, which takes "
          "placeholders too.", cls="muted"),
        P("So this does not become a tool of its own, the way a Word template does. It "
          "becomes one more choice for the ", c.chip("template"),
          " argument of the presentation tool, alongside any others you register."),
        P("Design your deck in PowerPoint and save it as .pptx or .potx. Every layout "
          "you want used should carry the placeholders it needs — a title, a content "
          "box, a picture frame — and we work out which slide role each layout plays "
          "from those. Sample slides left in the file are dropped from generated "
          "decks.", cls="muted"),
        P("When you upload, we report the slide size, every layout with the role we "
          "detected for it, and the theme. Nothing goes live until you press Save.",
          cls="muted"),
    )


def new_page(ctx, kind: str, csrf: str = "", error: Optional[str] = None):
    d = descriptor(kind)
    return kind_page(
        ctx, kind, f"New {d.label} template",
        c.page_header(f"New {d.label} template",
                      f"Upload the {d.file_help} file this template builds on. "
                      "Nothing goes live until you save.",
                      crumb=back_link(ctx, kind)),
        c.flash(error, "err"),
        c.card(c.post_form(
            ctx.u(f"/{kind}/draft"),
            c.field(d.name_label,
                    Input(name="name", required=True, placeholder=d.name_placeholder),
                    hint=d.name_hint),
            c.field(f"{d.label} file ({d.accept})",
                    Input(name="file", type="file", accept=d.accept, required=True)),
            Button("Upload & analyze", type="submit", cls="btn btn-primary"),
            csrf=csrf, enctype="multipart/form-data",
        )),
        _authoring_help(kind),
    )


def _value_control(arg: Dict[str, Any], value: Any, is_cond: bool):
    """One control for one argument, matched to its declared type."""
    from admin.preview import VALUE_PREFIX

    name = arg.get("name", "")
    field = f"{VALUE_PREFIX}{name}"
    atype = str(arg.get("type", "string")).lower()
    desc = arg.get("description") or ""

    if atype in ("bool", "boolean") or is_cond:
        return c.checkbox_field(
            field, f"{name} — show this block", checked=bool(value),
            hint=desc or ("Untick it to see the document with this "
                          "conditional off."))
    if arg.get("enum"):
        chosen = {str(v) for v in (value if isinstance(value, list) else [value])}
        options = [Option(str(o), value=str(o), selected=str(o) in chosen) for o in arg["enum"]]
        multi = atype == "list"
        return c.field(name, Select(*options, name=field, multiple=multi),
                       hint=desc or ("Pick any number." if multi else None))
    if atype == "date":
        return c.field(name, Input(name=field, value=str(value or ""), type="date"),
                       hint=desc or "An ISO date (YYYY-MM-DD).")
    if atype in ("int", "integer", "float"):
        return c.field(name, Input(name=field, value=str(value), type="number",
                                   step="any" if atype == "float" else "1"),
                       hint=desc)
    # A textarea, not an input: the whole point is to try real content, and
    # these templates promise Markdown inside a placeholder value.
    return c.field(name, Textarea(str(value), name=field, rows="3"), hint=desc)


def preview_values_page(ctx, kind: str, spec: Dict[str, Any],
                        values: Dict[str, Any], conditionals: List[str],
                        csrf: str = ""):
    """Fill in the arguments yourself before previewing (#168).

    Generated samples prove the placeholders are wired up. They cannot prove
    the template works: `[body]` is a plain string, so no sample ever renders
    a list, a heading or a bold run through a placeholder — and every flag is
    forced on, so no preview ever shows a conditional block *off*.
    """
    import json

    from admin.forms import CARRIED_SPEC_FIELD
    from admin.preview import VALUES_MARKER

    d = descriptor(kind)
    cond_set = set(conditionals or [])
    args = [a for a in (spec.get("args") or []) if isinstance(a, dict)]
    by_name = {a.get("name"): a for a in args}
    # Conditionals detected in the document but never declared still need a
    # control, or they could not be turned off.
    for cond in sorted(cond_set - set(by_name)):
        args.append({"name": cond, "type": "bool", "description": ""})

    controls = [_value_control(a, values.get(a.get("name")),
                               a.get("name") in cond_set) for a in args]
    if not controls:
        controls = [P("This template declares no arguments.", cls="muted")]

    return kind_page(
        ctx, kind, f"Preview {spec.get('name', '')}",
        c.page_header(
            f"Preview {spec.get('name', '')}",
            "Pre-filled with the same samples the one-click preview uses — "
            "change what you want to try. Markdown works in any text value, "
            "which is the thing a generated sample can never show you.",
            crumb=back_link(ctx, kind)),
        c.card(
            c.post_form(
                ctx.u(f"/{kind}/preview"),
                c.hidden(CARRIED_SPEC_FIELD, json.dumps(spec)),
                c.hidden(VALUES_MARKER, "1"),
                *controls,
                c.action_bar(
                    Button(d.preview_label, type="submit",
                           cls="btn btn-primary", formtarget="_blank"),
                    A("Back", href=ctx.u(f"/{kind}/{spec.get('name', '')}/edit"),
                      cls="btn"),
                ),
                csrf=csrf,
            ),
        ),
    )


def _readonly_args_table(spec: Dict[str, Any]):
    """The declared arguments, as a table rather than an editor."""
    args = spec.get("args") or []
    if not args:
        return P("This template declares no arguments.", cls="muted")
    rows = [
        Tr(
            Td(Code(a.get("name", ""))),
            Td(str(a.get("type", "string"))),
            Td("required" if a.get("required", True) else "optional"),
            Td(Code(str(a["default"])) if a.get("default") not in (None, "")
               else Span("—", cls="muted")),
            Td(", ".join(map(str, a.get("enum") or [])) or Span("—", cls="muted")),
            Td(a.get("description", "") or Span("—", cls="muted")),
        )
        for a in args if isinstance(a, dict)
    ]
    return c.data_table(["Name", "Type", "Required", "Default", "Options", "Description"], rows)


def _readonly_style_mapping(spec: Dict[str, Any]):
    mapping = spec.get("style_mapping") or {}
    if not mapping:
        return P("No per-template style mapping; the built-in names are used.",
                 cls="muted")
    return c.data_table(
        ["Style key", "Name in the document"],
        [Tr(Td(Code(k)), Td(Code(str(v)))) for k, v in sorted(mapping.items())],
    )


def master_page(ctx, kind: str, name: str, spec: Dict[str, Any], analysis,
                asset_path, live: bool, csrf: str = "",
                error: Optional[str] = None):
    """A hand-written master-YAML template, read only, with an Adopt action.

    The UI knew all of this already — `gather_specs()` returned the spec to
    build the row — and showed none of it. For anyone whose templates predate
    the admin UI, that was most of their templates, permanently second-class
    (#167).
    """
    d = descriptor(kind)
    filename = spec.get(d.path_key) or "—"
    where = "not found in any template directory"
    if asset_path is not None:
        where = ("custom_templates/" if "custom" in str(asset_path.parent)
                 else str(asset_path.parent.name) + "/")

    details = [
        c.static_row("Status", c.status_badge(live, is_enabled(spec))),
        c.static_row("Description", spec.get("description") or
                     Span("none", cls="muted")),
        c.static_row("Source file", Span(Code(filename), " — ", where)),
    ]
    if d.has_args:
        details.append(c.static_row("Arguments", str(len(spec.get("args") or []))))

    cards = [
        c.flash(error, "err"),
        c.card(*details, title="Details"),
        c.card(_readonly_args_table(spec), title="Arguments") if d.has_args else None,
    ]
    if kind == KIND_DOCX:
        cards.append(c.card(_readonly_style_mapping(spec), title="Style mapping"))
    if analysis is not None:
        cards.append(c.card(analysis_report(analysis, spec),
                            title="What we found in the document"))
    cards.append(c.card(spec_yaml_block(spec, managed=False), title="As written"))

    adopt = c.post_form(
        ctx.u(f"/{kind}/{name}/adopt"),
        P("Adopting copies this entry into the templates this UI manages, so "
          "you can edit it here. Your master YAML is not modified — the copy "
          "simply takes precedence, matched by name. From then on the copy is "
          "the template: later edits to this entry in the YAML, including "
          "turning it off, no longer have any effect.", cls="muted"),
        c.action_bar(
            Button("Adopt for editing", type="submit", cls="btn btn-primary"),
            A("Cancel", href=section_for_kind(kind).href(ctx.u, "templates"),
              cls="btn"),
        ),
        csrf=csrf,
    )
    cards.append(c.card(adopt, title="Bring it under UI management"))

    return kind_page(
        ctx, kind, name,
        c.page_header(name,
                      "Defined in your hand-written master YAML, so it is "
                      "shown read-only here.",
                      crumb=back_link(ctx, kind)),
        *[card for card in cards if card is not None],
    )


def clone_page(ctx, kind: str, name: str, spec: Dict[str, Any],
               csrf: str = "", error: Optional[str] = None):
    """Ask what to call the copy. Everything else comes from the original."""
    d = descriptor(kind)
    asset = spec.get(d.path_key) or "—"
    carried = ["Its description and every argument, with their types, "
               "defaults and descriptions."] if d.has_args else [
        "Its description."]
    if not d.own_tool:
        carried.append("Its layout choices and deck defaults.")
    carried.append(f"A copy of the source file ({asset}) under the new name — "
                   "a copy, so replacing one template's document never "
                   "changes the other's.")
    if kind == KIND_PPTX:
        carried.append("Not the default-template flag: only one template can "
                       "be the default.")

    return kind_page(
        ctx, kind, f"Clone {name}",
        c.page_header(f"Clone {name}", crumb=back_link(ctx, kind)),
        c.flash(error, "err"),
        c.card(
            P("The copy starts with everything the original has:", cls="muted"),
            Ul(*[Li(item) for item in carried]),
            c.post_form(
                ctx.u(f"/{kind}/{name}/clone"),
                c.field(f"New {d.name_label.lower()}",
                        Input(name="name", required=True,
                              placeholder=d.name_placeholder),
                        hint=d.name_hint),
                c.action_bar(
                    Button("Create the copy", type="submit", cls="btn btn-primary"),
                    A("Cancel", href=section_for_kind(kind).href(ctx.u, "templates"),
                      cls="btn"),
                ),
                csrf=csrf,
            ),
        ),
    )


def configure_page(ctx, kind: str, name: str, filename: str,
                   analysis, spec: Dict[str, Any], csrf: str = ""):
    """Shown straight after a successful upload, with the form pre-filled."""
    d = descriptor(kind)
    return kind_page(
        ctx, kind, f"Configure {name}",
        c.page_header(f"Configure {name}", crumb=back_link(ctx, kind)),
        c.flash(d.draft_hint.format(filename=filename), "ok"),
        analysis_report(analysis, spec),
        # A create, not an edit: this is the form you land on straight after
        # uploading a new file. Saying so is what keeps `original_name` off
        # the form, and with it any inherited state from a template that
        # happens to share the name (#165).
        edit_form(ctx, kind, spec, analysis, is_new=True, csrf=csrf),
    )


def delete_page(ctx, kind: str, name: str, asset: Optional[str],
                shared_with: List[str], csrf: str = ""):
    """Confirm deleting a template, and offer to remove its source file.

    Replaces a JavaScript ``confirm()`` that could only ever ask yes/no, and
    always kept the asset — so `custom_templates/` collected files nothing
    referenced and nothing listed (#158). Keeping it is still the default;
    this only makes the choice, and what is about to happen, visible.
    """
    d = descriptor(kind)
    removed = ["Its configuration (arguments, description, options)."]
    removed.append("The live MCP tool — the AI can no longer call it."
                   if d.own_tool else
                   "Its entry in the presentation tool's template list.")

    if not asset:
        asset_choice = P("This template has no source file recorded.", cls="muted")
    elif shared_with:
        asset_choice = c.flash(
            f"The source file {asset} is also used by {', '.join(shared_with)}, "
            "so it will be kept.", "info")
    else:
        asset_choice = c.checkbox_field(
            "delete_asset", f"Also delete the source file ({asset})",
            hint="Off by default. A kept file stays in custom_templates/ and "
                 "shows up under Source files, where it can be removed later.")

    return kind_page(
        ctx, kind, f"Delete {name}",
        c.page_header(f"Delete {name}?", crumb=back_link(ctx, kind)),
        c.card(
            P("This removes:", cls="muted"),
            Ul(*[Li(item) for item in removed]),
            c.post_form(
                ctx.u(f"/{kind}/{name}/delete"),
                asset_choice,
                c.action_bar(
                    Button(f"Delete {name}", type="submit", cls="btn btn-danger"),
                    A("Cancel", href=section_for_kind(kind).href(ctx.u, "templates"),
                      cls="btn"),
                ),
                csrf=csrf,
            ),
            title=f"{d.icon} {d.label} template",
        ),
    )


def edit_page(ctx, kind: str, name: str, spec: Dict[str, Any], analysis,
              csrf: str = "", message: Optional[str] = None,
              message_kind: str = "ok", report: bool = True):
    """The edit page. *analysis* prefills the argument rows; *report* shows it.

    The two are separate on purpose. When a re-upload is rejected, the file on
    disk is still the old one, so its analysis is the right thing to prefill
    the argument rows from — but the wrong thing to show under "What we found
    in the document", which on every other path describes the file the admin
    just uploaded. Same card, two meanings, nothing on screen to tell them
    apart; so the reject path passes ``report=False`` and shows only its error.
    """
    from admin.views.shell import replace_card

    body: List[Any] = [c.page_header(f"Edit {name}",
                                     crumb=back_link(ctx, kind))]
    if message:
        body.append(c.flash(message, message_kind))
    if report:
        if analysis is not None:
            body.append(analysis_report(analysis, spec))
        else:
            body.append(c.flash("The template's source file is missing — arguments "
                                "can still be edited.", "warn"))
    body.append(edit_form(ctx, kind, spec, analysis, is_new=False, csrf=csrf))
    body.append(replace_card(ctx, kind, name, csrf,
                             asset=spec.get(descriptor(kind).path_key)))
    yaml_block = spec_yaml_block(spec)
    if yaml_block is not None:
        body.append(c.card(yaml_block))
    return kind_page(ctx, kind, f"Edit {name}", *body)
