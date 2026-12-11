# Shared root modules

The modules at the repository root that more than one tool package uses.
Each is small and independent; this page says what each owns and the rule
it enforces. The request path that ties them together is in
[`architecture.md`](architecture.md).

## `config.py`

The only module that reads the environment. `Config.from_env()` builds
nested Pydantic models: `LoggingSettings` (level from `DEBUG`),
`StorageSettings` (strategy plus exactly one populated backend settings
object), `AdminSettings`, and the flat flags for thread offload, worker
count, SSRF override and stateless HTTP. Each backend settings model has a
validator that requires its fields, so a misconfigured deployment fails at
startup with `ValueError("Invalid configuration: …")` rather than on the
first upload.

`get_config()` returns the process singleton and configures logging once.
Invalid numeric values fall back to defaults silently: a bad
`SIGNED_URL_EXPIRES_IN` becomes 3600, a bad `RUN_BLOCKING_MAX_WORKERS`
becomes 4, an unknown `UPLOAD_STRATEGY` becomes `LOCAL`.

The full variable list is in [`../configuration.md`](../configuration.md);
a test guards that the list matches what `from_env()` reads.

## `async_runner.py`

`run_blocking(func, *args, **kwargs)`: awaitable dispatch of a blocking
callable to a bounded process-wide `ThreadPoolExecutor`, or inline on the
event loop when `RUN_BLOCKING_BY_ASYNCIO_THREAD_ENABLED` is false. The flag
is read on every call so tests can flip the config singleton. The module
docstring records the production incident behind the bounded pool. Every
tool handler, static and dynamic, goes through this and nothing else.

## `middleware.py`

`ApiKeyAuthMiddleware`, a FastMCP middleware registered only when `API_KEY`
is set. Reads `Authorization: Bearer <key>`, a plain `Authorization: <key>`,
or `x-api-key`, compares in constant time, and raises an `mcp.MCPError`
(`-32600`, `UNAUTHORIZED_MESSAGE`). It must be an `MCPError`: the MCP SDK
logs any other exception from a request handler as a crash, with a
traceback, and on the 2026-07-28 protocol tells the client only "Internal
server error".
Failed attempts are counted and logged at WARNING at most once a minute, so
a misconfigured client cannot flood the log. It reads headers through
`get_http_headers(include={"authorization"})` because FastMCP strips that
header by default.

## `librechat_integration.py`

Two functions on the request path. `extract_user_context_from_request()`
reads `X-User-Id`, `X-User-Email` and `X-Conversation-Id` from the current
HTTP request on the event loop through FastMCP's `get_http_headers()`, which
returns `{}` outside a request (every value is then `None`). The headers are
trusted as-is, on the assumption that only LibreChat can reach the endpoint.
`upload_and_format_response()`
is the branch between a LibreChat artifact and a traditional URL, and the
place that offloads the synchronous upload. See
[`upload-backends.md`](upload-backends.md).

## `template_utils.py`

Resolves template files across four directories in priority order:
`/app/custom_templates`, `./custom_templates`, `/app/default_templates`,
`./default_templates`. `find_file_in_template_dirs(name)` is the primitive;
`find_docx_template()`, `find_email_template()` and `find_pptx_templates()`
apply the `custom_<kind>_template.<ext>` then `default_<kind>_template.<ext>`
convention. The chosen file and whether it was custom or default are logged
at INFO. The Excel styles module and the PowerPoint registry both go through
the primitive.

Two orders decide which file wins, and they are independent: the directory
order settles a filename that exists in more than one directory, the
candidate-name order settles `custom_` against `default_`. A test that gives
the two files different names exercises only the second — and one that names
a single pair of directories exercises only that boundary, which is how the
`APP_DEFAULT_DIR` / `LOCAL_DEFAULT_DIR` pair went unguarded through the first
two drafts of its own test. `tests/test_template_resolution.py` therefore
walks the whole list: the same filename goes into every directory and the
winner is removed each round, so each boundary is exercised in turn and a
fifth directory is covered the day it is added.

## `template_registry.py`

Shared by the Word, email and PowerPoint dynamic registries.
`gather_specs(master_yaml, spec_dir)` merges the hand-written master file
with the admin-written per-template files, the latter winning by name, and
drops anything `is_enabled()` rejects unless `include_disabled=True`.
`read_spec_file()` is the canonical loader for one `.d` file and tolerates a
`{templates: [spec]}` wrapper. `is_enabled(spec)` reads the `enabled` key —
absent means enabled, so every spec written before #165 stays live. It also
accepts the string forms PyYAML leaves uncoerced (`n`, `disable`, `disabled`)
and logs anything it recognises in neither direction. `safe_remove_tool(mcp, name)` removes a live
tool through `mcp.local_provider.remove_tool()` and returns `False` for a
name that is not registered. `arg_field(default, description)` is the
pydantic `Field` every dynamic-template argument is built with: a `None`
default publishes no `"default": null` (see
[dynamic-templates.md](dynamic-templates.md#the-argument-schema-rules)). It
lives at the root so the core tool modules never import the optional `admin`
package.

`global_config(master_yaml, spec_dir)` is the same idea for the master file's
*top-level* keys (for Word, `style_mapping`): the parsed master under a
reserved `<kind>_templates.d/_global.yaml`, which the admin UI writes so those
settings can be edited without rewriting the hand-written master. A key there
**replaces** the master's key rather than merging into it, `templates:` is
never taken from it, and `read_spec_dir()` skips the file so it is never read
as a template. `overlay_global(master_cfg, settings)` is the merge rule alone,
for a caller that already holds the settings. `spec_dir_for(master_yaml)`
names the `.d` directory (`x.yaml` → `x.d`) for a module that only has the
master path. See
[dynamic-templates.md](dynamic-templates.md#kind-wide-settings).

## `inline_markdown.py`

The single inline-emphasis grammar. `build_inline_pattern(highlight=,
superscript=, subscript=)` compiles one alternation with a capturing group
so `pattern.split(text)` yields tokens interleaved with plain text, the
convention both renderers use. The flags let a renderer omit spans it cannot
draw: Word asks for all three, PowerPoint omits highlight. Flanking rules
follow CommonMark so arithmetic is not read as emphasis; `ESCAPE_RE` escapes
only ASCII punctuation so `C:\new` survives. The module docstring records
the drift that motivated unifying the two copies. Change the grammar here
and nowhere else; `tests/test_inline_markdown.py` covers it.

Every branch must have one reading per character. The bold span's body once
allowed both a lone `*` and a nested-italic unit starting with `*`, so an
unclosed span had exponentially many parses to reject (1.5 s for a
67-character title, under the GIL); the nested unit now sits only in the
closer. `test_unclosed_bold_with_stars_between_letters_is_linear` guards it.

The module also owns the link-scheme rule: `is_safe_link_target()` allows
`http`, `https`, `mailto` and `tel` (`SAFE_LINK_SCHEMES`), and both renderers
keep any other link as its label. They have no warnings channel of their own,
so each build pre-scans its caller text with `refused_link_targets()` and
reports `link_refused` once, worded by `refused_links_message()`. The scan
counts `![alt](src)` as a link, because that is how the inline renderers draw
it; a caller that turns some of that shape into something else removes it
first (Word's `_inline_text()` drops whole-line images and fenced code).

`normalize_newlines()` lives here too: every newline spelling — a literal
`\n` a model typed as two characters, CR and CRLF — becomes a real `\n`.
It moved from `docx_tools/patterns.py` (which re-exports it, so Word's
importers are unchanged) when PowerPoint's template arguments needed the same
normalisation Word applies to a placeholder value.

## `template_tokens.py`

The `{{name}}` token grammar for template arguments, as pure functions with
no Office XML in sight. `TOKEN_RE` matches `{{name}}` and `{{{name}}}` with
the same meaning — the two spellings Word accepts — and, unlike Word's
`PLACEHOLDER_PATTERN`, refuses a stray brace on one side (`{{{name}}`).
`find_tokens()`, `find_near_misses()` (`{{ name }}`, `{{first-name}}`, a
lopsided brace) and `find_conditional_markers()` serve validation and the
admin analysis. `plan_runs(run_texts, wanted)` works out how to rebuild a
group of adjacent runs so each wanted token is whole: literal text keeps its
own run, a token takes the format of the run it starts in, the rule Word's
placeholder replacement follows. PowerPoint's `pptx_tools.template_args` is
the user today; moving Word's own placeholder handling onto it is a
follow-up. `tests/test_template_tokens.py` covers it.

## `markdown_table.py`

The Markdown table-row grammar the Word and Excel renderers share.
`is_table_line(stripped)` says whether a line is a row: it starts with `|`,
and the trailing pipe is optional, as in GitHub-flavoured Markdown (a lone
`|` is a row with no cells, so it does not end a table). `split_row(line)`
adds a missing trailing `|` and splits the row into stripped cells.
`is_separator_cells(cells)` says whether split cells are a `|---|:---:|` row:
every cell, empty ones included, is dashes with optional colons. Each tool's
`parse_table()` decides the rest — where the table ends, and that only the
row directly under the header can be the separator. Excel had always read
rows this way and Word had demanded both pipes, so a row missing its trailing
pipe kept its place in a sheet and fell out of a Word table as prose with
nothing reported
([#144](https://github.com/ForLegalAI/mcp-ms-office-documents/issues/144)).
It lives at the root, like `inline_markdown.py`, because `xlsx_tools` must
not import `docx_tools`.

Word's pre-parse block detection (`docx_tools.patterns.line_starts_block()`)
reads a pipe line more strictly on purpose, so prose such as `|x| < 5` is not
taken for a table before parsing; see
[word.md](tools/word.md#table-rows). PowerPoint takes table rows as JSON
arrays and keeps its own separator check in `pptx_tools/helpers.py`.
`tests/test_table_trailing_pipe_144.py` covers the module and the two
parsers agreeing.

## `image_utils.py`

`load_image(source)` returns `(BytesIO, extension)` for an `https` URL or a
`data:` URI. Shared by the Word and PowerPoint renderers.

- `download_image()` validates the scheme, then `_get_following_redirects()`
  fetches with redirects disabled and follows up to five hops by hand,
  calling `assert_url_is_public()` on every hop, under one shared timeout.
  Content type must be an allowed image type and the body is capped at 10 MB
  while streaming.
- `assert_url_is_public()` resolves the hostname through `getaddrinfo` (so
  alternative IP encodings normalise) and refuses any address that is not
  globally routable: private, loopback, link-local including the cloud
  metadata address, reserved, multicast. `SSRF_ALLOW_PRIVATE_ADDRESSES=true`
  skips the check. DNS rebinding between the check and the connect is a
  documented residual risk.
- `decode_data_uri()` accepts base64 data URIs of allowed types, with the
  size guard applied before decoding.

`tests/test_image_ssrf.py` covers the guard.

## `warning_channel.py`

The channel a builder grows when it has to work around something: the
severity vocabulary (`error`, `warning`, `info`), the `DocumentWarning`
record and the `WarningChannel` collector. Introduced by
[#114](https://github.com/ForLegalAI/mcp-ms-office-documents/issues/114),
which gave Word and Excel what PowerPoint had had since
[#122](https://github.com/ForLegalAI/mcp-ms-office-documents/issues/122).

A warning is not an error: the file was produced, and something in it is not
what the caller asked for. Left in the log that fact never reaches the model
that could fix it, so it rides back in the response instead.

- `DocumentWarning(code, message, severity, location)` — `code` is what a
  caller branches on, `severity` follows from the code, and `location` is
  whatever that tool counts positions by. `as_dict()` spreads the location in,
  so a caller reads `warning["line"]` or `warning["cell"]`, and `str()`
  renders the log line (`line 42: …`).
- `WarningChannel(severities, limit=DEFAULT_LIMIT)` — one per build, passed
  down the call chain as an argument. Builds run concurrently on
  `async_runner` worker threads, so a module-level list would mix two
  callers' documents together. It de-duplicates identical
  `(code, message, location)` entries (a template missing one style warns
  once, not once per paragraph) and caps the number it carries, appending a
  single `warnings_truncated` record instead.

Each tool owns its codes and their severities: `docx_tools/warnings.py`,
`xlsx_tools/warnings.py`. `pptx_tools/warnings.py` shares the severity
vocabulary but keeps its own `SlideWarning` record — a slide index is not a
line or a cell, and its published shape predates this module.
`attach()` is the one place a result is widened from a bare URL string into
`{"file", …, "warnings"}` (or gains a `warnings` key, for a LibreChat artifact
dict); a clean build returns its result unchanged. It has two callers.
`main._with_warnings()` wraps it for the static tools and, because every
channel-carrying static tool passes through it on success, also counts the
warnings for the Status page — it takes the tool's `kind` and `name` as
required arguments for that reason, so a new tool that forgets them fails
there rather than going silently uncounted. The dynamic Word template tools
call `metrics.record_warnings()` and `attach()` themselves in their offloaded
body, since they do not return through `main.py`.

`tests/test_warning_channel.py` covers the record and the collector; each
tool's own codes are covered by `tests/test_<tool>_warnings.py`.

## `metrics.py`

In-process counters per tool (`record_call`, `record_error`,
`record_warnings`, `tool_stats`) under a lock, plus a `RecentLogHandler` ring
buffer of `LOG_BUFFER_CAPACITY` records that the admin app attaches to the
root logger when enabled. No external dependencies, so the core tool modules
can import it.
`reset()` is for tests.

`recent_logs()` filters the buffer by level, top-level logger package and a
case-insensitive substring (matched against the message *and* the logger name)
before applying its limit, so the limit bounds matches rather than records
scanned. `log_sources()` lists the packages present, for the Status page's
filter; `capture_level()` reports what the buffer is recording at, so the page
can withhold a level filter that could never match.

`record_warnings()` is what makes a degrading build visible. A build that
substitutes a style or drops a row still *succeeds*, so `calls` counts it and
`errors` does not — without this it looked identical to a clean one on the
Status page (#173). Warnings are counted per severity rather than totalled,
because `info` is a substitution the caller will not mind and would otherwise
mask an `error`, which means something they asked for is not in the file;
`ToolStat.degraded` is the total excluding `info`. A severity the table does
not recognise counts as degraded rather than being dropped.

Counters cover static tools as well as template-backed ones — a Word
conversion quietly degrading is the same operator question as a template tool
doing it.

## Where the other root files fit

`main.py` is the entry point and is described in
[`architecture.md`](architecture.md). `admin/` is the optional UI, covered in
[`../admin-ui.md`](../admin-ui.md) for users and touched on in
[`dynamic-templates.md`](dynamic-templates.md) for its registration calls.
