# Dynamic template tools

Word and email templates declared in YAML, or saved through the admin UI,
become MCP tools of their own at startup and can be added, replaced or
removed while the server runs. This page explains the mechanism. For **what**
a template file may contain, see [`../templates.md`](../templates.md) and the
commented master files under `config/`.

PowerPoint templates are a different thing: a design, not a fill-in
document. They do not become tools; they become values for the `template`
argument of the presentation tool. See
[`tools/powerpoint.md`](tools/powerpoint.md).

They do share one thing with Word: the `args:` list. A PowerPoint spec
declares arguments in the same shape (`name`, `type`, `description`,
`required`, `default`, `enum`), and the caller fills them through the
presentation tool's `template_args` parameter rather than a tool of their own.
The admin UI reuses the same argument editor and `reconcile()` for them; the
kind descriptor's `own_tool = False` is what keeps PowerPoint out of the tool
listing while `has_args = True` turns the editor on. PowerPoint publishes a
narrower type set (`string`, `int`, `float`, `date`) — see
[Template arguments](tools/powerpoint.md#template-arguments).

## Where specs come from

| Source | Path | Written by |
|--------|------|------------|
| Master file | `config/docx_templates.yaml`, `config/email_templates.yaml` | a person; heavily commented; never rewritten by tooling |
| Per-template files | `config/docx_templates.d/<name>.yaml`, `config/email_templates.d/<name>.yaml` | the admin UI (`admin/store.py`) |
| Kind-wide settings | `config/<kind>_templates.d/_global.yaml` | the admin UI (`admin/store.py`) |

`template_registry.gather_specs()` merges the two: master entries in their
original order, a `.d` entry replacing a master entry with the same `name`,
and `.d`-only entries appended in name order. It also returns the kind's
top-level config so callers can read `style_mapping` — see
[Kind-wide settings](#kind-wide-settings). A malformed `.d` file is logged and
skipped; it never aborts the load. The same loader serves the PowerPoint
registry.

### Kind-wide settings

`<kind>_templates.d/_global.yaml` is the merge layer's home for what the
master file keeps at *top level* rather than under `templates:` — for Word,
`style_mapping`. It exists so the admin UI can edit those settings without
rewriting the master file, which is hand-written documentation the tooling
never touches ([#161](https://github.com/ForLegalAI/mcp-ms-office-documents/issues/161)).

`template_registry.global_config(master_yaml, spec_dir)` is the one merge
point, as `gather_specs()` is for templates. Three rules:

- **A key here replaces the master's key outright; it does not merge into
  it.** A key-wise merge would make a setting the admin cleared fall back to
  the master's value, so the UI would show "(use built-in)" while the master's
  name went on being applied — the lie #161 is about.
- **Presence is what counts.** An explicit `style_mapping: {}` means *nothing
  overridden*; deleting the file hands the kind back to the master. The two
  are different states and the UI offers both (Save with every field cleared,
  and Revert).
- **`templates:` is never taken from it.** That list is `gather_specs()`'s
  business; one file able to register tools by a back door is not a power this
  layer should have.

The filename is reserved: `read_spec_dir()` skips it so it is never read as a
template, and `admin.store.validate_name()` refuses the name `_global` so a
template cannot be written over it.

**`enabled: false` is where a template is turned off.** `gather_specs()`
drops those specs, so a disabled template is never registered — at startup or
after an edit — and stays disabled across a restart without anything having to
remember it. The key is absent from every spec written before #165 and absent
means enabled, so nothing goes dark on upgrade. Only the admin UI passes
`include_disabled=True`, because it has to list a disabled template in order
to offer Enable. Filtering here rather than at each registration site is
deliberate: a future consumer of `gather_specs()` cannot register a disabled
template by forgetting to check.

`is_enabled()` accepts more than a bare `false`, because PyYAML only coerces
the full words — `enabled: n` stays the string `"n"`, and so does `disable`,
which mirrors the admin UI's own button. Reading either as *enabled* would
invert the author's intent silently, so both count as off. A string in
neither vocabulary is treated as enabled — the safe direction, since a
template the AI cannot call looks like a broken server — but it is logged
with the template's name, so a typo is visible rather than guessed at.

`main.py` registers email templates first, then Word templates, whenever
either the master file or the `.d` directory exists.

## What a spec becomes

`_build_template_tool()` in `docx_tools/dynamic_docx_tools.py` and
`_build_email_template_tool()` in `email_tools/dynamic_email_tools.py`
follow the same steps. They build the tool without touching the server;
`register_*_template()` swaps it in (see [Live registration](#live-registration)):

1. **Validate the spec.** `name` is required. `docx_path` or `html_path`
   must be a bare filename; it is resolved through `template_utils`, custom
   directory first. A missing file skips the template with an error log.
2. **Build the argument model.** Each entry in `args` becomes a field on a
   Pydantic model created with `create_model()`. `TYPE_MAP` translates the
   YAML `type` string to a Python type; `enum` produces a `Literal`, and
   `type: list` with an `enum` (Word only) a `list[Literal]` — a multi-choice
   that a group of check boxes binds to.
   `required` and `default` decide optionality. The email model starts from
   `BASE_FIELDS` (`subject` required, `to`, `cc`, `bcc` optional); the Word
   model starts empty.
3. **Expose the model in module globals.** FastMCP resolves the handler's
   annotation by name against the module namespace when it builds the
   schema, so the class must be importable from there.
4. **Build the tool** with `Tool.from_function()` around an `async def` handler whose body is
   `await run_blocking(_sync_impl, data)`. The synchronous body renders,
   assembles the file and uploads it in one go. See
   [`architecture.md`](architecture.md#dynamic-template-tools) for why it does
   not go through the shared upload helper.
5. **Return it** to `register_*_template()`, which swaps it in and records
   the registration in a lock-guarded module dict so the admin Status page
   can list live tools.

### Rendering, Word

The `_sync_impl` body opens the template with python-docx and runs, in order:

1. `conditionals.resolve_conditionals()` with the argument payload — it
   deletes whole blocks, so it goes first and nothing inside a pruned block
   is filled;
2. `content_controls.resolve_content_controls()` with the same payload — see
   below;
3. `_replace_placeholders_in_document()` with every value stringified.

Placeholder replacement is the intricate part. Word splits text across runs
as it is edited, so `{{name}}` is often three runs. `_replace_placeholder_in_paragraph()`
joins the run texts, finds the placeholder, and captures the formatting of
the run it starts in. Only the runs the placeholder spans are removed and
rebuilt; the new runs are built with python-docx's append-only API and then
moved back to where the removed runs stood (`_restore_position()`), so other
runs and anything in the paragraph that is not a run — a content control, a
hyperlink — keep their place (`tests/test_docx_placeholder_keeps_inline_content.py`).
A paragraph holding such content is never "whole", so a block value does not
delete it. Then:

- a value with no block-level Markdown is rendered inline through
  `parse_inline_formatting()` into the paragraph, with the placeholder run's
  font, size, colour and emphasis re-applied to the new runs;
- a value with block-level Markdown (`contains_block_markdown()`) — which
  includes two or more *consecutive* lines starting with `|`, since #144
  even without trailing pipes, and, as before, a single line with both
  pipes (`| a |`); a single line like `|x| < 5` is not — is rendered
  through `process_markdown_content(..., return_elements=True)` and the
  produced elements are inserted after the paragraph, with the placeholder
  paragraph's properties propagated.

Body, tables (including nested tables), headers and footers are all scanned.
Table cells, headers and footers get inline rendering only.

Conditionals are block markers on their own paragraphs (`{{#if flag}}`,
`{{^if flag}}`, `{{/if}}`) evaluated against argument truthiness. Unbalanced
markers keep all content and strip the markers; an unknown name keeps its
content. Body only.

### Content controls, Word

`docx_tools/content_controls.py` fills Word content controls (`<w:sdt>`)
bound by their **Tag**: `name` takes the argument's value, `name=option`
(check boxes only) ticks when the value equals the option or a list value
contains it. The module is the whole feature:

| Piece | Role |
|---|---|
| `iter_content_controls()` | Every `w:sdt` in the body, tables, headers and footers (linked headers skipped, never created), as a `ContentControl` |
| `classify()` | The kind, from the one typing element of `w:sdtPr`; none means rich text |
| `parse_tag()` | `"size=small"` → `("size", "small")` |
| `FILLERS` | kind → filler: check box, drop-down list, plain text, combo box, date picker |
| `resolve_content_controls()` | The entry point the tool body and the admin preview call |
| `describe_content_controls()` | What the admin analyser shows and proposes arguments from |

How each kind is filled:

- **Check box** (`w14:checkbox`): `w14:checked` and the glyph from the box's
  own `checkedState`/`uncheckedState` (and its font). The box stays a box.
- **Drop-down list** (`w:dropDownList`): the item whose value or display text
  matches (case-insensitive) is shown and recorded in `w:lastValue`. No match
  leaves the control and logs. An item with an empty value (Word's own
  "Choose an item.") is a prompt and never offered or matched.
- **Plain text** (`w:text`): one run in the control's own formatting; a
  `multiLine` control gets `w:br` per line, a single-line one spaces.
- **Combo box** (`w:comboBox`): like a drop-down when an item matches (display
  text shown, `w:lastValue` = item value); otherwise the value is written as
  free text and becomes `w:lastValue`. Free text is valid here, so no warning.
- **Date picker** (`w:date`): `_parse_iso_date()` takes a `datetime.date` (the
  `date` argument type) or a whole ISO date or date-time string (a time part
  is dropped); anything else, including trailing text, is
  `control_value_invalid`. `w:fullDate` is set to `YYYY-MM-DDT00:00:00Z` and
  the text is `_format_date()` of the control's `w:dateFormat`, numeric codes
  only (`d dd M MM yy yyyy`, quoted literals). A format with names (`MMM`,
  `ddd` and longer), a time code, or a year code Word does not define (`y`,
  `yyy`) returns `None`, and the numeric default for
  `w:lid` (`_DEFAULT_DATE_FORMATS`) is used instead, reported as
  `control_date_format_simplified` (info); a control with no format uses that
  default silently. No month or day names are ever produced, so there is no
  locale table to keep.

Invariants:

- **Only a declared argument binds.** An untagged control, a tag naming no
  argument and a kind without a filler (rich text, picture, repeating
  section, building blocks) are left exactly as the template has them.
- **The placeholder pass never sees a control's content.** It reads paragraph
  runs, and a control's runs sit inside `w:sdt`; a value that looks like
  `{{other}}` stays literal (tested).
- **Unset is not a value.** `None` or a blank string leaves the control alone,
  so a form keeps its "click here" prompt for the client to finish by hand —
  unlike a `{{placeholder}}`, which renders blank. `False` and `[]` are values
  and untick.
- **A control that showed its prompt** (`w:showingPlcHdr`) loses that flag and
  its run's character style (the "Placeholder Text" style), or the value
  would print grey.
- **A filled control drops `w:dataBinding`.** Word re-reads a bound control
  from the document's custom XML store on open and would overwrite the value.
- **The caller is told.** A value sent for a control that could not take it
  — a drop-down with no such item (`control_item_missing`), a tag on a kind
  without a filler or `=option` on a non-check box (`control_not_filled`), a
  date that is not ISO (`control_value_invalid`) — is
  added to the build's `WarningChannel` with the control's `tag`. `_sync_impl`
  records the warnings with `metrics` and returns them through
  `warning_channel.attach()`: a clean build still returns the bare URL, one
  with warnings returns `{"file": …, "warnings": […]}`, the same shape as the
  static tools. The admin preview passes no channel.
- **Extension point:** a new kind is a new function in `FILLERS`
  (`(control, value, warnings) -> filled`); nothing else dispatches on kind.

### Rendering, email

The body renders the HTML with a default `pystache.Renderer` (so `{{x}}`
escapes and `{{{x}}}` is raw), wraps it in a base64 `MIMEText`, sets
`Subject`, recipients and `X-Unsent`, and uploads. The context is exactly the
declared arguments, with `None` flattened to `""` — nothing is synthesised.
An optional value is shown with a Mustache section over the argument itself
(`{{#arg}}…{{/arg}}`), in the template where it can be seen and styled.

## Live registration

`register_docx_template()` / `register_email_template()` **build first, swap
second** (#192). The new tool is built in full — spec validation, file
resolution, the argument model, `Tool.from_function()` — and only then is the
existing tool of the same name removed through
`template_registry.safe_remove_tool()` (which treats FastMCP's `KeyError` for
an unknown name as nothing to remove) and the new one added with
`mcp.add_tool()`. `unregister_*` removes and forgets. The admin UI calls these
after writing the `.d` file and the asset, so a saved template is callable
immediately.

A build that is skipped or raises returns `False` — logged, never propagated —
and **leaves the previous tool serving**. Re-registration runs on admin
actions about something else (saving the global style mapping rebuilds every
Word tool), so removing first used to take a working tool off the server as a
side effect. Two consequences:

- **A kept tool runs, or it is removed.** An email tool rendered from the
  HTML it read at build time, so it keeps working whatever happened to the
  file. A Word tool opens its `.docx` on every call, so after a failed rebuild
  it is kept only while that file (`_LIVE_SOURCE[name]`) still exists; with
  the file gone it is removed, as before #192, and the style-mapping save
  reports it (see [admin-ui.md](admin-ui.md)). Existence is all that is
  checked: a Word file replaced on the volume or through *Replace document*
  is rendered with the kept tool's old arguments and style mapping, which is
  what the docx `save_warn_kept` wording says.
- **A kept tool is stale.** It keeps the style mapping baked in when it was
  built, so a later style-mapping save cannot move it either.
  `register_docx_template_tools_from_yaml()` returns the names whose build
  failed, and `resync_docx_style_map()` reports the ones still live as
  `stale` rather than counting them as re-registered.
- **Kept is until the next reload.** The stored spec is the new one, so at
  startup — or when the template is switched off and on — the build fails
  again and nothing registers. The admin's save page says so
  (`save_warn_kept` in `admin/kinds.py`).

A **rename** is the exception the swap does not cover: the save route
unregisters the old name, then registers the new one, so a failed build of the
new name leaves nothing live under either. Keeping the old name instead would
leave a live tool with no stored spec, which the admin could neither edit,
disable nor delete.

The remove and the add run with **no `await` between them**, so on the event
loop — where startup and every admin route call them — no tool call can see
the name missing. Calling them from a synchronous handler (which Starlette
runs in a threadpool) would open that gap.

`metrics.record_call()` and `record_error()` are called from the tool body,
keyed by kind and template name, for the Status page.

## What the admin UI reads a template with

Two modules under `admin/` serve the UI rather than the MCP tools, and are
the pieces of that package with no page of their own. Both are deliberately
import-light — no FastHTML — so they can be unit tested without standing the
UI up.

`admin/analysis.py` reads an uploaded asset and reports what the renderer
will act on, which is what lets the UI offer arguments instead of asking an
admin to type them:

| Function | Reports |
|---|---|
| `analyze_docx()` | `{{placeholders}}`, `{{#if}}` conditionals, the content controls (`describe_content_controls()`), the paragraph styles the file defines (for the style-mapping dropdowns) and which styles the renderer expects but the file lacks |
| `analyze_html()` | Mustache variables and sections |
| `analyze_pptx()` | Layouts, their placeholders, theme fonts and colours, the `{{placeholders}}` in template-owned text (`scan_template()`), plus warnings from `_add_pptx_warnings()` and the scan |
| `analyze()` | Dispatches on kind |
| `reconcile()` | Compares what was detected against the spec's declared `args`, so the UI can offer to add the missing ones and flag orphans; a tagged control counts as a use, and `control_issues` explains tags that will not fill (an option outside the enum, a drop-down missing an item, an unsupported kind) |
| `propose_args_from_controls()` | An argument row per tag: a check-box group → a choice of its options, a bare check box → `bool`, a drop-down → a choice of its items, plain text → string; the control's Title becomes the description |

It shares `PLACEHOLDER_PATTERN` with `dynamic_docx_tools`, so detection and
substitution cannot disagree about what a placeholder looks like.

`admin/preview.py` renders a managed template with sample values, in memory:
`render_docx_preview()`, `render_pptx_preview()` and `render_email_preview()`,
with `sample_values()` inventing plausible values from the declared args.
Two properties matter. It **never touches the upload backend** — the bytes
are returned, so a preview works on a server configured for S3 — and the Word
path goes through the *production* substitution pipeline
(`resolve_conditionals` + `resolve_content_controls` +
`replace_placeholders_in_document`), so the preview
cannot drift from what the live tool produces. The email path mirrors the
dynamic email tool's pystache rendering, building the context the same way:
declared arguments only, `None` flattened to `""`.

## The argument-schema rules

Four rules exist because of how MCP clients and models read schemas. They
are tested by `tests/test_dynamic_args_schema.py`.

- **Never `Optional[...]`.** An optional argument keeps its plain type and is
  simply absent from `required`. `anyOf: [type, null]` puts the description
  beside the `anyOf`, and several clients drop it.
- **A description is a sibling of a flat type.** Same reason.
- **No `"default": null`.** Every argument field comes from
  `template_registry.arg_field()`. An optional argument with no declared
  default keeps `None` as its Python default — omitted, it reaches the tool
  body as `None` — but publishes no `default` key. `null` would tell the model
  it may send null, which the plain type refuses (the explicit-null test), and
  it cost one key per optional argument in the model's context: about 13 % of
  the schema of a template with 75 optional fields. A real default (`""`,
  `false`, an enum value) is still published.
- **`add_unique_prefix` has no default in the tool body.** The payload is
  built only from declared args, so `payload.get("add_unique_prefix")` yields
  `None` for a template that does not declare it, and `upload_file()` then
  applies the strategy default. A `False` default here would suppress the
  prefix on every backend.

`file_name` and `add_unique_prefix` are ordinary args: a template that wants
them must declare them. The email tool falls back to the subject, then the
template name, for the filename.

## Differences between the two kinds

| | Word | Email |
|-|------|-------|
| `TYPE_MAP` | string, int, float, bool, list, `date` (ISO, `format: date`) | string, int, float, bool, list, `dict`/`object`; `date` falls back to string |
| `type: list` + `enum` | multi-choice (`list[Literal]`) | a single choice, as before |
| Content controls | filled by Tag | n/a |
| Base fields | none | `subject`, `to`, `cc`, `bcc` |
| Global config | `style_mapping` from `global_config()`, merged with a per-template one | none |
| Escaping | Markdown rendering, no HTML | Mustache HTML escaping on `{{x}}` |
| Conditionals | `{{#if}}` block markers | Mustache sections `{{#x}}…{{/x}}` |
| Headers set | n/a | `Subject`, `To`/`Cc`/`Bcc`, `X-Unsent` only |

## Known limitations

- **Unavailable under `UPLOAD_STRATEGY=LIBRECHAT`** ([#113](https://github.com/ForLegalAI/mcp-ms-office-documents/issues/113)). The tool body calls the
  synchronous `upload_file()`, which refuses that strategy. Fixing this means
  reading the user context on the event loop before dispatch and calling
  `upload_file_async()` from an async body, mirroring the static tools.
- **Single instance.** Live registration assumes one process owns the
  template files. With replicas, use shared storage and restart.
- **Block content is body-only** in Word templates; see rendering above.
- **A `{{placeholder}}` typed inside a content control is not replaced.** The
  placeholder scan reads paragraph runs, which do not include a control's
  content. Bind the control by its Tag instead.
- **Content controls:** rich text, picture and repeating sections are
  detected but not filled yet. A date picker shows dates numerically only, and
  never a time.
- **Only content controls report warnings in dynamic Word templates.** The
  tool body has a `WarningChannel`, but placeholder Markdown rendering and the
  conditionals (an unknown name) still only log. Email templates have no
  channel.

## Tests

| File | Covers |
|------|--------|
| `tests/test_admin_config.py`, `tests/test_admin_app.py`, `tests/test_admin_pptx.py` | Spec analysis, reconciliation and preview rendering for the admin UI |
| `tests/test_docx_templates.py` | Registration from YAML, placeholder replacement across runs, block content insertion |
| `tests/test_docx_placeholder_formatting.py` | Run formatting preserved through replacement |
| `tests/test_docx_conditionals.py` | Marker parsing, balance, nesting, unknown names |
| `tests/test_docx_content_controls_phase2.py` | Combo box and date picker: items vs free text, numeric date formats and their fallback, ISO validation, the `date` schema end to end |
| `tests/test_docx_content_controls.py` | Each control kind, tags, unset values, prompt and data-binding removal, tables and headers |
| `tests/test_docx_template_content_controls.py` | Controls through a registered tool: order against conditionals and placeholders, `list` + `enum` schema |
| `tests/test_admin_content_controls.py` | Analysis, proposals, reconcile issues, the Options column round trip, preview |
| `tests/test_dynamic_args_schema.py` | The flat-schema rules for both kinds |
| `tests/test_template_registry.py` | `gather_specs()` merging and live (un)registration |
| `tests/test_admin_template_lifecycle.py` | `enabled: false` across the merge, the loaders and a restart |
| `tests/test_template_store.py`, `tests/test_admin_app.py` | The admin store and UI paths that write `.d` files |
