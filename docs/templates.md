# Templates

Customise the look of generated documents by providing your own templates,
register several PowerPoint designs by name, and turn a Word or email file
with placeholders into a tool of its own.

## Static Templates

Place files in the `custom_templates/` folder:

| Document | Filename | Notes |
|----------|----------|-------|
| PowerPoint 4:3 | `custom_pptx_template_4_3.pptx` | Or register several by name — see below |
| PowerPoint 16:9 | `custom_pptx_template_16_9.pptx` | Or register several by name — see below |
| Word | `custom_docx_template.docx` | A lone empty paragraph may carry a style, numbering, paragraph-mark formatting or Word's empty `_GoBack` bookmark. The renderer skips this placeholder and retains other bookmarks, content and page layout. |
| Email wrapper | `custom_email_template.html` | Base it on `default_templates/default_email_template.html` |
| Excel named styles | `custom_xlsx_template.xlsx` | Any named cell style in it becomes usable as `style:<Name>` in a `styles:` directive; see [Markdown reference](markdown-reference.md#excel) |

## Named PowerPoint Templates

### Register several decks, and how layouts are matched

Dropping the two files above is still all you need. To offer your AI a *choice*
of decks — or to configure one — create `config/pptx_templates.yaml`:

```yaml
templates:
  - name: corporate_16_9
    description: Brand deck, widescreen. Use for client-facing presentations.
    pptx_path: corporate_16_9.pptx    # bare filename, in custom_templates/
    default: true
    defaults:
      footer_text: "ACME s.r.o. · Confidential"
      language: cs-CZ
  - name: legacy_4_3
    pptx_path: legacy_4_3.potx        # .potx works too
```

Each entry becomes a value for the `template` argument, and
`list_presentation_templates` reports them with their aspect ratio and layout
names. Anything under `defaults:` applies when the tool call does not set it.

With `include_layouts`, each entry also carries the diagnostics that say how
the template will actually be used:

| Field | What it answers |
|-------|-----------------|
| `layouts` | every layout with its index, placeholder types and the **role it was detected as** — `null` when it matched none |
| `roles` | the role → layout mapping the builder will use, `null` for a role nothing serves |
| `missing_roles` | roles no layout provides, where slides fall back to a layout by position and warn |
| `content_area` | the rectangle the template reserves for content, as percentages of the slide |

The per-layout role is what makes a mis-detected template diagnosable. A
section layout that carries only a title is `title_only` by signature, so
`section` goes unserved *and* that layout is what `kpi` and `timeline` slides
get when it comes before the real title-only layout — visible at a glance in
`layouts` and `roles`, where a list of layout names said nothing.

The `content_area` is read from the template's own content layout. Slides the
tool positions itself stay inside it — a `blank` or title-only layout keeps
the template's logo, rules and footer, so drawing from the top-left corner
would land on them — and a `blank` slide's own `elements`, whose coordinates
are absolute, can be positioned against it:

```json
{"content_area": {"layout": "Nadpis a obsah",
                  "x": "6.9%", "y": "26.6%", "w": "86.2%", "h": "63.4%"}}
```

**Layouts are matched by name and by shape, never by position.** A template
that reorders, renames or deletes layouts still works — previously a reordered
template silently built the title slide on the section layout. Resolution order:

1. the `layout` field on the slide itself,
2. a `layouts:` mapping in the template's entry,
3. automatic detection from each layout's placeholders,
4. the positional index, with a warning returned to the caller.

Detection reads placeholder *types*, so it is language-independent — a Czech or
German template classifies from the same rules as an English one. It recognises
`title`, `section`, `content`, `two_column`, `comparison`, `image_text`,
`title_only` and `blank`. Vertical-text layouts are never picked automatically,
since they share a signature with their horizontal counterparts; name one
explicitly if you want it.

There is a ninth role, `closing`, that detection never assigns. A contact or
thank-you slide is a designer's layout — a QR code, a photo, the firm's
details — and no arrangement of placeholders identifies one, so map it by name
if your template has one. Without a mapping, `closing` slides use the `title`
layout, which is the documented default rather than a fallback, so nothing is
reported about it.

Only add a `layouts:` mapping when detection picks the wrong one, or for
`closing`, which has no detection to get right:

```yaml
    layouts:
      content: "Brand Body"
      section: "Brand Divider"
      closing: "kontakt"
```

When a role you mapped is missing from the file, or detection finds none, the
tool tries a near neighbour that your template does have before falling back by
position — `comparison` becomes `two_column` and then `content`, for instance —
so a slide degrades into a layout that can still hold its text instead of one
that cannot. Anything approximate is returned in `warnings`.

Every registered template is opened once at startup and its coverage logged, so
a template missing a layout the tool needs shows up then rather than as a
strangely laid-out deck later. Templates are re-read when the config or
template directories change, so a new or edited template takes effect **without
restarting the server**.

The file `config/pptx_templates.yaml` in this repository documents every option
in full.

You can also register and configure templates from the browser instead of
writing YAML — see [Template Admin UI](admin-ui.md). It reports
each layout's detected role and previews a sample deck through the template
before you save.

### Arguments: placeholders in a deck

A deck can carry text that changes per presentation — the presenter's name on
the title slide, a contact line in the corner of every slide. Type a
placeholder such as `{{presenter}}` into a **text box** on a layout or the
slide master, and declare it under `args`, exactly as a
[dynamic Word template](#dynamic-word-docx-templates) declares its
arguments:

```yaml
templates:
  - name: corporate_16_9
    pptx_path: corporate_16_9.pptx
    args:
      - name: presenter
        type: string
        description: Name of the presenter, with academic titles
      - name: presenter_email
        type: string
        description: E-mail of the presenter
        required: false
    defaults:
      footer_text: "{{presenter}} · ACME s.r.o."
```

`list_presentation_templates` reports each template's `args`, and the caller
passes values in `create_powerpoint_presentation`'s `template_args`:

```json
"template_args": [
  {"name": "presenter", "value": "Mgr. Jana Nováková"},
  {"name": "presenter_email", "value": "jana.novakova@acme.cz"}
]
```

The rules are Word's:

- **Keys and types.** `name`, `type`, `description`, `required`, `default` and
  `enum` mean what they mean for a Word template. A deck can show `string`,
  `int`, `float`, `date` (ISO `YYYY-MM-DD`) and a choice from `enum`; `bool` and
  `list` drive Word's conditionals and multi-choice controls, which a deck does
  not have, so such an argument is not offered.
- **Required by default.** An argument without `required:` is required. A call
  that names the template and leaves out a required argument with no
  `default`, gives a value of the wrong type, or a value over 500 characters
  fails, and the error names every problem at once — including any name the
  template does not declare (names are case-sensitive) and the optional
  arguments the call did not give. On a call that succeeds, an undeclared name
  is only reported as an info warning.
- **A template the caller did not choose.** A call that names no template gets
  the default (or the first template of its aspect ratio), and one that names
  a template that is not registered gets a stand-in. Such a call never knew
  about that template's arguments, so it is not failed for leaving out a
  required one: the placeholder is left blank and the response carries a
  `template_arg_missing` warning naming it. A bad value the call *did* give
  still fails. The startup log names the templates this can happen to — give
  their required arguments a `default` to avoid the blank.
- **Optional and missing.** An optional argument the call leaves out takes its
  `default`, or nothing. A blank value for an `int`, `float`, `date` or a
  choice from `enum` counts as left out when the argument is optional or has
  a `default`.
- **Undeclared placeholders.** A placeholder with no declared argument stays as
  written; the admin and the startup log point it out.
- **Values.** Inline markdown works (`**bold**`, `*italic*`,
  `[label](https://…)`) and a line break starts a new line. The value takes the
  format the template gave the placeholder.

Where placeholders are filled:

| Place | Filled? |
|-------|---------|
| text boxes, groups and tables on layouts and the slide master | yes |
| the template's own slides, when `strip_slides: false` | yes |
| link targets, e.g. a `mailto:{{presenter_email}}` link | yes — the value is URL-encoded, and a link whose result is not http, https, mailto or tel is removed (its text stays) and reported; a link whose placeholder is left empty is removed quietly, its text kept |
| `defaults.footer_text` | yes, as plain text |
| the caller's own text and `footer_text` | no — the caller writes the value directly |
| placeholders (title, footer, slide number boxes) on a layout | no — they never reach a slide; use a text box, or `defaults.footer_text` for the footer |
| charts, SmartArt, the notes master | no |

A template without `args` behaves exactly as before. The admin UI's
PowerPoint form has the same argument editor as a Word template, pre-filled
from the placeholders it finds in the file, and "Preview with my values…"
shows the deck with yours.

## Dynamic Email Templates

Create reusable, parameterized email layouts that your AI can fill in automatically.

### How to set up dynamic email templates

**1.** Create `config/email_templates.yaml`:

```yaml
templates:
  - name: welcome_email
    description: Welcome email with optional promo code
    html_path: welcome_email.html  # must be in custom_templates/ or default_templates/
    annotations:
      title: Welcome Email
    args:
      - name: first_name
        type: string
        description: Recipient's first name
        required: true
      - name: promo_code
        type: string
        description: Optional promotional code
        required: false
```

**2.** Create the HTML file in `custom_templates/welcome_email.html`:

```html
<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8" /></head>
<body>
  <h2>Welcome {{first_name}}!</h2>
  <p>We're excited to have you on board.</p>
  {{#promo_code}}<div class="promo">Use promo code <strong>{{promo_code}}</strong>.</div>{{/promo_code}}
  <p>Regards,<br/>Support Team</p>
</body>
</html>
```

**How it works:**
- Each template becomes a separate AI tool at startup
- Standard email fields (`subject`, `to`, `cc`, `bcc`) are added automatically; declare `file_name` or `add_unique_prefix` as args if a template needs them
- Use `{{variable}}` for escaped text, `{{{variable}}}` for raw HTML
- The context is exactly the arguments you declare. The tool does not invent
  values alongside them — show an optional value with a section, as above

## Dynamic Word (DOCX) Templates

Create reusable Word documents with `{{placeholders}}` that support full Markdown formatting.

### How to set up dynamic DOCX templates

**1.** Create `config/docx_templates.yaml`:

```yaml
templates:
  - name: formal_letter
    description: Generate a formal business letter
    docx_path: letter_template.docx  # must be in custom_templates/ or default_templates/
    # enabled: false                 # optional; turns the tool off without deleting it
    annotations:
      title: Formal Letter Generator
    args:
      - name: recipient_name
        type: string
        description: Full name of the recipient
        required: true
      - name: recipient_address
        type: string
        description: Recipient's address
        required: true
      - name: subject
        type: string
        description: Letter subject
        required: true
      - name: body
        type: string
        description: Main body of the letter (supports markdown)
        required: true
      - name: sender_name
        type: string
        description: Sender's name
        required: true
      - name: date
        type: string
        description: Letter date
        required: false
        default: ""
```

**2.** Create a Word document with placeholders and save as `custom_templates/letter_template.docx`:

```
{{date}}

{{recipient_name}}
{{recipient_address}}

Subject: {{subject}}

{{body}}

{{sender_name}}
```

**How it works:**
- Each template becomes a separate AI tool at startup
- Placeholders can be in the document body, tables, headers, and footers
- Placeholder values support full Markdown (bold, italic, lists, headings…). Block-level Markdown (lists, headings, tables) renders only for placeholders in the body; placeholders in table cells, headers and footers take inline formatting
- The placeholder's own formatting — font, size, colour, **bold, italic, underline, highlight** — is captured and applied to the replacement text (markdown in the value, e.g. `**bold**`, still wins where it sets formatting)
- Formatting of the surrounding text in the same paragraph (before/after the placeholder) is preserved

### Word content controls (check boxes, lists, text and date fields)

A form built with Word's own controls (Developer ▸ Controls) is filled without
any `{{placeholder}}`: each control is bound to an argument by its **Tag**
(Developer ▸ Properties ▸ Tag). The generated file keeps the controls, so it is
still a form the client can edit.

| Control | Tag | Argument | Result |
|---|---|---|---|
| Check box | `consent` | `bool` | ticked when true |
| Check box | `size=small` | string with `enum` | ticked when the value is `small` |
| Check box | `channels=email` | `list` with `enum` | ticked when the list contains `email` |
| Drop-down list | `plan` | string, usually with `enum` | the item whose value or display text matches is selected |
| Plain text | `full_name` | string | the text replaces the prompt, in the control's own formatting; a multi-line control keeps line breaks, a single-line one joins the lines with spaces |
| Combo box | `country` | string | an item whose value or display text matches is shown as that item; any other text is written as typed (a combo box allows it) |
| Date picker | `signed` | `date` | the AI sends an ISO date (`2026-10-06`); it is shown in the control's own format, numerically (see below) |

```yaml
args:
  - name: size                    # three boxes: size=small / =medium / =large
    type: string
    enum: [small, medium, large]
    required: false
    description: Size
  - name: channels                # several boxes may apply
    type: list
    enum: [email, phone, post]
    required: false
    description: Channels the customer agreed to
```

- **A group of check boxes is one argument.** `type: list` with `enum` lets the
  AI pick several options; a plain `string` with `enum` picks one.
- **Nothing sent, nothing changed.** An argument the AI leaves out (or sends
  blank) leaves its controls exactly as the template has them — the grey
  "click here" prompt stays for the client to fill by hand. `false` or an empty
  list unticks.
- **Only tags naming a declared argument are filled.** Controls without a tag,
  or with any other tag, are left alone. The tag must spell the argument name
  exactly (`Consent` does not bind `consent`); the *values* compared after `=`
  and in drop-down items ignore upper/lower case.
- **A default is a value.** A `bool` argument with `default: false` unticks its
  box when the AI leaves it out, even if the template ships the box ticked.
- A bare-tag check box bound to a *text* argument is ticked by `true`, `yes`,
  `y`, `1`, `x` or `ano` (any case); any other text unticks it. Bind it to a
  `bool` argument instead where you can.
- A `{{placeholder}}` and content controls may share a paragraph or table
  cell; replacing the placeholder leaves the controls where they are.
- A drop-down's empty-value entry (Word's own "Choose an item.") is a prompt,
  never a choice.
- **Where:** body, tables, headers and footers. A control inside a
  `{{#if}}` block that is dropped is dropped with it.
- **The AI is told what did not fit.** A value a control cannot take — a
  drop-down with no such item, or a value for a control of a kind that is not
  filled — leaves the control as it is and comes back in the tool result:
  `{"file": "…", "warnings": [{"code": "control_item_missing", "severity":
  "error", "tag": "plan", "message": "…"}]}`. A build with nothing to report
  returns the plain link, as before.
- **Dates are numbers.** A `date` argument only accepts `YYYY-MM-DD`. The
  picker shows it in its own format (Developer ▸ Properties ▸ Display the date
  like this), using only `d`, `dd`, `M`, `MM`, `yy`, `yyyy` and quoted text. A
  format with month or day names, or with a time, is replaced by the numeric
  default for the control's language — Czech/Slovak `d. M. yyyy`, German/Polish
  `dd.MM.yyyy`, US English `M/d/yyyy`, other English `dd/MM/yyyy`, otherwise
  `yyyy-MM-dd` — and the result says so (`control_date_format_simplified`). A
  value that is not an ISO date leaves the picker as the template has it and
  is reported
  (`control_value_invalid`). In a `{{placeholder}}` a `date` prints as ISO.
- **Not filled yet:** rich text, picture and repeating section controls are
  left as they are. A `{{placeholder}}` typed *inside* a
  control is not replaced either — tag the control instead.
- The admin UI lists the controls it finds and proposes the arguments for you:
  a group of tagged boxes becomes a choice of their options, a drop-down a
  choice of its items, a combo box a text argument whose description lists its
  items as suggestions, a date picker a `date`; the control's Title becomes
  the description.

### Word style requirements for custom templates

For proper formatting, make sure these styles exist in your `.docx` template:

| Category | Styles |
|----------|--------|
| Headings | Heading 1 – Heading 6 |
| Bullet lists | List Bullet, List Bullet 2, List Bullet 3 |
| Numbered lists | List Number, List Number 2, List Number 3 |
| Other | Normal, Quote, Table Grid |

> **Tip:** Customize these styles (font, size, color, spacing) in your template — the server will use your styling.

### Custom style mapping (use your own style names)

If your template defines styles under **different names** than the built-ins above, map them in `config/docx_templates.yaml` so rendered Markdown uses them — no need to rename styles in Word.

A top-level `style_mapping:` applies to every document; each template may add its own `style_mapping:` which overrides the global one for that template.

> The global mapping is also editable from the admin UI's **Word ▸ Style mapping** tab, which stores it in `config/docx_templates.d/_global.yaml` rather than rewriting this file. While that file exists its `style_mapping` **replaces** the one below entirely — so a key set here and not there is off. Reverting on that page deletes it and hands the setting back to this file. See [admin-ui.md](admin-ui.md).

```yaml
# config/docx_templates.yaml

# Global — applies to all conversions:
style_mapping:
  heading_1: "Brand Title"
  list_number: "Brand Numbers"
  quote: "Brand Quote"
  table: "Brand Table"

templates:
  - name: formal_letter
    docx_path: letter_template.docx
    # Per-template override (wins over the global mapping):
    style_mapping:
      quote: "Letter Quote"
    args: [ ... ]
```

**Recognized keys:** `heading_1`…`heading_6`, `list_number` / `_2` / `_3`, `list_bullet` / `_2` / `_3`, `quote`, `table`, `normal`, `code` (style for fenced code blocks).

**Ad-hoc style tag:** to apply any style to a single block without a mapping, put a directive directly above it:

```markdown
<!-- style: Callout -->
This paragraph uses the "Callout" style.
```

Unknown style names fall back to the document default (with a logged warning) rather than failing the document.

