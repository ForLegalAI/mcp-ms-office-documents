"""Admin UI support for PowerPoint templates (Phase 3b).

A presentation template is not the same kind of thing as a Word or email
template — it becomes no tool of its own — so most of what these tests assert
is that the pptx path says and does something different from the other two.
Its {{name}} arguments are the exception: they reuse Word's argument editor,
reconciliation and preview values (TestPptxArguments).
"""
import asyncio
import io
import re
import sys
import tempfile
import zipfile
from pathlib import Path

project_root = Path(__file__).parent.parent
sys.path.insert(0, str(project_root))

import pytest
from pptx import Presentation as PptxReader
from pptx.oxml.ns import qn as pptx_qn
from lxml import etree
from starlette.testclient import TestClient

import admin.store as store_mod
import metrics
import pptx_tools.templates as templates_mod
import template_utils as tu
from admin.analysis import PptxAnalysis, _read_theme, analyze, analyze_pptx
from admin.preview import SAMPLE_DECK, render_pptx_preview
from admin.store import KIND_PPTX, TemplateStoreError, kind_meta, validate_asset_filename
from config import Config

TEMPLATE_16_9 = project_root / "default_templates" / "default_pptx_template_16_9.pptx"
TEMPLATE_4_3 = project_root / "default_templates" / "default_pptx_template_4_3.pptx"


@pytest.fixture
def pptx_bytes():
    return TEMPLATE_16_9.read_bytes()


def _template_with_a_duplicate_role() -> bytes:
    """A template where two layouts classify as the same role.

    Neither shipped template has one: their eight detected layouts map one to
    one onto the eight roles, so first-wins and last-wins tie-breaking are
    indistinguishable on them. Turning a vertical-text layout horizontal gives
    it the TITLE+BODY signature of a section header — which is precisely the
    collision ``_is_vertical`` exists to prevent — and so produces the tie a
    tie-breaking test needs.
    """
    prs = PptxReader(str(TEMPLATE_16_9))
    for placeholder in prs.slide_layouts[9].placeholders:      # 'Nadpis a svislý text'
        body_pr = placeholder.text_frame._txBody.find(pptx_qn("a:bodyPr"))
        if body_pr is not None and body_pr.get("vert"):
            body_pr.set("vert", "horz")
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _as_potx(data: bytes) -> bytes:
    """Rewrite a .pptx into the .potx content type, as PowerPoint would."""
    src = io.BytesIO(data)
    out = io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            blob = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                blob = blob.decode("utf-8").replace(
                    "presentationml.presentation.main+xml",
                    "presentationml.template.main+xml",
                ).encode("utf-8")
            zout.writestr(item, blob)
    return out.getvalue()


# =============================================================================
# Store
# =============================================================================

class TestStoreKind:

    def test_pptx_is_a_known_kind(self):
        meta = kind_meta(KIND_PPTX)
        assert meta["subdir"] == "pptx_templates.d"
        assert meta["path_key"] == "pptx_path"

    def test_potx_is_accepted_alongside_pptx(self):
        """A designer's brand deck routinely arrives as a .potx."""
        assert validate_asset_filename("brand.pptx", KIND_PPTX) == "brand.pptx"
        assert validate_asset_filename("brand.potx", KIND_PPTX) == "brand.potx"

    def test_a_wrong_extension_is_still_refused(self):
        with pytest.raises(TemplateStoreError):
            validate_asset_filename("brand.docx", KIND_PPTX)

    def test_a_pptx_is_not_accepted_for_the_docx_kind(self):
        with pytest.raises(TemplateStoreError):
            validate_asset_filename("brand.pptx", "docx")

    def test_directory_traversal_is_refused(self):
        with pytest.raises(TemplateStoreError):
            validate_asset_filename("../../etc/brand.pptx", KIND_PPTX)


# =============================================================================
# Analysis
# =============================================================================

class TestAnalyzePptx:

    def test_reports_aspect_and_slide_size(self, pptx_bytes):
        a = analyze_pptx(pptx_bytes)
        assert a.aspect == "16:9"
        assert "13.33" in a.slide_size

    def test_four_three_template_reads_as_four_three(self):
        assert analyze_pptx(TEMPLATE_4_3.read_bytes()).aspect == "4:3"

    def test_every_layout_is_listed_with_its_placeholders(self, pptx_bytes):
        a = analyze_pptx(pptx_bytes)
        assert len(a.layouts) == len(PptxReader(str(TEMPLATE_16_9)).slide_layouts)
        title = [layout for layout in a.layouts if layout.role == "title"][0]
        assert "CENTER_TITLE" in title.placeholders
        assert "SUBTITLE" in title.placeholders

    def test_roles_are_detected_for_the_shipped_template(self, pptx_bytes):
        """The shipped deck covers every role, so nothing falls back by position."""
        a = analyze_pptx(pptx_bytes)
        assert a.missing_roles == []
        assert set(a.role_map) >= {"title", "section", "content", "two_column", "blank"}

    def test_theme_fonts_and_colours_are_read(self, pptx_bytes):
        """Regression: the theme is a generic Part with no parsed element.

        Reaching for ``_element`` returned None and silently produced an empty
        palette — a feature that looks present and does nothing.
        """
        a = analyze_pptx(pptx_bytes)
        assert a.theme_fonts.get("body")
        assert a.theme_colors.get("accent1", "").startswith("#")
        assert len(a.theme_colors["accent1"]) == 7

    def test_system_colours_resolve_through_last_clr(self, pptx_bytes):
        """dk1/lt1 are sysClr, not srgbClr; without lastClr they read as blank."""
        colors = analyze_pptx(pptx_bytes).theme_colors
        assert colors.get("dk1") == "#000000"
        assert colors.get("lt1") == "#FFFFFF"

    def test_an_unconvertible_colour_node_is_logged_not_dropped_silently(self, caplog):
        """OOXML permits scrgbClr/hslClr; Office writes neither, but say so.

        Dropping an unreadable entry without a word is the failure this reader
        was written to avoid — it just happens to be a narrower input space.
        """
        import logging

        prs = PptxReader(str(TEMPLATE_16_9))
        theme = prs.slide_masters[0].part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
        root = etree.fromstring(theme.blob)
        accent1 = root.find(".//" + pptx_qn("a:clrScheme") + "/" + pptx_qn("a:accent1"))
        for child in list(accent1):
            accent1.remove(child)
        etree.SubElement(accent1, pptx_qn("a:scrgbClr"), r="50000", g="50000", b="50000")
        theme._blob = etree.tostring(root)

        with caplog.at_level(logging.INFO, logger="admin.analysis"):
            fonts, colors = _read_theme(prs)

        assert "accent1" not in colors
        assert "accent2" in colors, "the other entries must still be read"
        assert any("scrgbClr" in record.getMessage() for record in caplog.records)

    def test_unrecognised_layouts_are_reported_not_guessed(self, pptx_bytes):
        """Vertical-text and content-with-caption are deliberate refusals."""
        a = analyze_pptx(pptx_bytes)
        unrecognised = [layout.name for layout in a.layouts if layout.role is None]
        assert unrecognised
        assert any("match no known role" in w for w in a.warnings)

    def test_a_potx_is_analysed_like_a_pptx(self, pptx_bytes):
        assert analyze_pptx(_as_potx(pptx_bytes)).aspect == "16:9"

    def test_a_file_that_is_not_a_presentation_warns_rather_than_raising(self):
        a = analyze_pptx(b"this is not a presentation")
        assert any("Could not open" in w for w in a.warnings)
        assert a.layouts == []

    def test_dispatch_by_kind_returns_the_pptx_shape(self, pptx_bytes):
        assert isinstance(analyze("pptx", pptx_bytes), PptxAnalysis)

    def test_layout_names_drive_the_role_dropdowns(self, pptx_bytes):
        a = analyze_pptx(pptx_bytes)
        assert a.layout_names == [layout.name for layout in a.layouts]

    @pytest.mark.parametrize("path", [TEMPLATE_16_9, TEMPLATE_4_3])
    def test_the_reported_role_map_is_what_the_builder_will_actually_use(self, path):
        """The UI's claim must match the resolver's behaviour, not merely resemble it.

        Both pick the first layout classifying as each role, but that is two
        separate implementations of the same rule in two modules. If either
        side's tie-breaking drifts, the admin page would report a mapping the
        tool does not honour — worse than reporting nothing, because it looks
        authoritative.
        """
        from pptx_tools.layouts import (
            CONFIGURED_ROLE_DEFAULT, ROLES, LayoutResolver,
        )
        from pptx_tools.templates import open_template

        reported = analyze_pptx(path.read_bytes()).role_map
        resolver = LayoutResolver(open_template(path))

        for role in ROLES:
            layout, warning = resolver.resolve(role)
            if role in reported:
                assert reported[role] == layout.name, f"{role} disagrees"
                assert warning is None, f"{role} resolved with a warning: {warning}"
            elif role in CONFIGURED_ROLE_DEFAULT:
                # No signature detects it, so the UI cannot report one and the
                # resolver does not warn: it uses the role's documented default,
                # which the template does provide.
                default, _ = resolver.resolve(CONFIGURED_ROLE_DEFAULT[role])
                assert layout.name == default.name, f"{role} is not its default"
                assert warning is None, f"{role} warned about its own default"
            else:
                # A role the UI reports as missing must be one the resolver
                # cannot satisfy either — it falls back by position and says so.
                assert warning is not None, f"{role} was omitted but resolves cleanly"

    def test_a_contested_role_reports_the_layout_the_resolver_picks(self):
        """The agreement test above cannot see tie-breaking; this one can.

        On the shipped templates every detected role has exactly one layout, so
        first-wins and last-wins agree and a divergence would go unnoticed. With
        two layouts claiming ``section``, only the earlier one is correct.
        """
        from pptx_tools.layouts import LayoutResolver
        from pptx_tools.templates import open_template

        data = _template_with_a_duplicate_role()
        analysis = analyze_pptx(data)

        claimants = [layout.name for layout in analysis.layouts if layout.role == "section"]
        assert len(claimants) == 2, "fixture no longer produces a contested role"

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "tie.pptx"
            path.write_bytes(data)
            layout, warning = LayoutResolver(open_template(path)).resolve("section")

        assert analysis.role_map["section"] == claimants[0]
        assert analysis.role_map["section"] == layout.name
        assert warning is None


# =============================================================================
# strip_slides
# =============================================================================

def _template_carrying_its_own_slide(tmp_path) -> Path:
    """A template file with a sample slide of its own, as a designer might leave."""
    prs = PptxReader(str(TEMPLATE_16_9))
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "SAMPLE COVER"
    path = tmp_path / "with_sample.pptx"
    prs.save(str(path))
    return path


def _build_on(path, strip_slides: bool):
    from pptx_tools.slide_builder import PowerpointPresentation
    from pptx_tools.templates import TemplateSpec, aspect_of, open_template

    spec = TemplateSpec(name="sampled", path=Path(path), strip_slides=strip_slides,
                        aspect=aspect_of(open_template(Path(path))))
    pres = PowerpointPresentation(
        [{"type": "content", "title": "Generated", "body": "- something"}],
        "16:9", template_spec=spec,
    )
    doc = PptxReader(pres.save())
    texts = [shape.text_frame.text for slide in doc.slides
             for shape in slide.shapes if shape.has_text_frame]
    return doc, texts


class TestStripSlides:
    """The admin checkbox has to change the deck, not just the YAML.

    Found in review: `strip_slides` was parsed into the spec and offered in the
    UI, but `_remove_template_slides` ran unconditionally and nothing ever read
    the field. Unticking the box changed nothing and said nothing — the same
    silent-failure class as the theme reader this phase already fixed. The
    round-trip test alone could not see it, because it only checked the YAML.
    """

    def test_enabled_drops_the_templates_own_slides(self, tmp_path):
        doc, texts = _build_on(_template_carrying_its_own_slide(tmp_path), True)
        assert len(doc.slides) == 1
        assert not any("SAMPLE COVER" in t for t in texts)

    def test_disabled_keeps_them_ahead_of_the_generated_slides(self, tmp_path):
        doc, texts = _build_on(_template_carrying_its_own_slide(tmp_path), False)
        assert len(doc.slides) == 2
        assert "SAMPLE COVER" in doc.slides[0].shapes.title.text
        assert any("Generated" in t for t in texts)

    def test_with_no_template_spec_the_previous_behaviour_is_unchanged(self):
        """The built-in-theme path has no spec to consult and must still strip."""
        from pptx_tools.slide_builder import PowerpointPresentation

        pres = PowerpointPresentation(
            [{"type": "content", "title": "Generated", "body": "- x"}], "16:9")
        assert len(PptxReader(pres.save()).slides) == 1


# =============================================================================
# Preview
# =============================================================================

class TestPptxPreview:

    def test_builds_the_sample_deck_on_the_template(self):
        data, warnings = render_pptx_preview(TEMPLATE_16_9, {"name": "brand"})
        doc = PptxReader(io.BytesIO(data))
        assert len(doc.slides) == len(SAMPLE_DECK)
        assert warnings == []

    def test_each_slide_lands_on_the_layout_its_role_asks_for(self):
        data, _ = render_pptx_preview(TEMPLATE_16_9, {"name": "brand"})
        doc = PptxReader(io.BytesIO(data))
        # title, section, content: the three roles with an unambiguous layout.
        assert doc.slides[0].slide_layout.name == "Úvodní snímek"
        assert doc.slides[1].slide_layout.name == "Záhlaví oddílu"
        assert doc.slides[2].slide_layout.name == "Nadpis a obsah"

    def test_an_unsaved_layout_override_is_honoured(self):
        """The whole point of previewing before saving."""
        data, _ = render_pptx_preview(
            TEMPLATE_16_9, {"name": "brand", "layouts": {"content": "Obsah s titulkem"}}
        )
        doc = PptxReader(io.BytesIO(data))
        assert doc.slides[2].slide_layout.name == "Obsah s titulkem"

    def test_defaults_are_applied_to_the_preview(self):
        data, _ = render_pptx_preview(
            TEMPLATE_16_9,
            {"name": "brand", "defaults": {"footer_text": "ACME · Confidential"}},
        )
        doc = PptxReader(io.BytesIO(data))
        text = "\n".join(
            shape.text_frame.text
            for shape in doc.slides[2].shapes if shape.has_text_frame
        )
        assert "ACME · Confidential" in text

    def test_the_preview_follows_the_templates_own_aspect(self):
        data, _ = render_pptx_preview(TEMPLATE_4_3, {"name": "legacy"})
        doc = PptxReader(io.BytesIO(data))
        assert doc.slide_width < doc.slide_height * 1.45

    def test_template_sample_slides_do_not_leak_into_the_preview(self):
        data, _ = render_pptx_preview(TEMPLATE_16_9, {"name": "brand"})
        assert len(PptxReader(io.BytesIO(data)).slides) == len(SAMPLE_DECK)


# =============================================================================
# Admin routes
# =============================================================================

@pytest.fixture
def admin_client(tmp_path, monkeypatch):
    """A logged-in client whose store *and* pptx registry live under tmp_path."""
    custom = tmp_path / "custom"
    cfg = tmp_path / "config"
    custom.mkdir()
    cfg.mkdir()

    monkeypatch.setattr(store_mod, "_APP_CUSTOM_DIR", tmp_path / "nope_custom")
    monkeypatch.setattr(store_mod, "_APP_CONFIG_DIR", tmp_path / "nope_config")
    monkeypatch.setattr(store_mod, "_LOCAL_CUSTOM_DIR", custom)
    monkeypatch.setattr(store_mod, "_LOCAL_CONFIG_DIR", cfg)
    monkeypatch.setattr(tu, "APP_CUSTOM_DIR", tmp_path / "nope_custom")
    monkeypatch.setattr(tu, "LOCAL_CUSTOM_DIR", custom)
    # The pptx registry resolves its config dir independently of the store.
    monkeypatch.setattr(templates_mod, "_APP_CONFIG_DIR", tmp_path / "nope_config")
    monkeypatch.setattr(templates_mod, "_LOCAL_CONFIG_DIR", cfg)
    templates_mod.clear_cache()

    monkeypatch.setenv("ADMIN_ENABLED", "true")
    monkeypatch.setenv("ADMIN_PASSWORD", "pw")
    monkeypatch.delenv("API_KEY", raising=False)

    from fastmcp import FastMCP
    from admin.app import build_combined_app

    mcp = FastMCP("test-admin-pptx")
    client = TestClient(build_combined_app(mcp, Config.from_env()))
    metrics.reset()
    client.__enter__()
    client.post("/admin/login", data={"password": "pw"})
    yield client, cfg, custom, mcp
    client.__exit__(None, None, None)
    metrics.reset()
    templates_mod.clear_cache()


def _tool_names(mcp) -> list:
    """The MCP tools currently registered, from a synchronous test body."""
    return sorted(t.name for t in asyncio.run(mcp.list_tools()))


def _csrf(client) -> str:
    html = client.get("/admin/new/pptx").text
    tag = re.search(r'<input[^>]*name="csrf"[^>]*>', html)
    assert tag, "no CSRF input found"
    return re.search(r'value="([^"]*)"', tag.group(0)).group(1)


def _post(client, url, data=None, files=None):
    payload = dict(data or {})
    payload["csrf"] = _csrf(client)
    return client.post(url, data=payload, files=files)


class TestAdminRoutes:

    def test_the_powerpoint_section_lists_its_templates(self, admin_client):
        client, _cfg, _custom, _mcp = admin_client
        html = client.get("/admin/powerpoint/templates").text
        assert "PowerPoint templates" in html
        # And the section is on the dashboard, so the tab is reachable.
        assert 'href="/admin/powerpoint"' in client.get("/admin/").text

    def test_the_new_page_explains_it_is_a_design_not_a_tool(self, admin_client):
        """The distinction the whole phase turns on; say it where it matters."""
        client, _cfg, _custom, _mcp = admin_client
        html = client.get("/admin/new/pptx").text
        assert "design" in html
        assert ".pptx,.potx" in html

    def test_upload_reports_the_layouts_and_offers_role_overrides(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/draft", data={"name": "brand"},
                  files={"file": ("brand.pptx", pptx_bytes,
                                  "application/vnd.openxmlformats-officedocument"
                                  ".presentationml.presentation")})
        assert r.status_code == 200
        assert "Úvodní snímek" in r.text          # a real layout name
        assert "layout_title" in r.text            # the role dropdown
        assert "Aptos" in r.text                   # theme font
        assert (custom / "brand.pptx").is_file()

    def test_the_upload_form_offers_the_argument_editor_with_deck_types(
            self, admin_client, pptx_bytes):
        """A deck may declare {{name}} arguments, through Word's editor, but
        a template with no placeholders gets no pre-filled rows, and a new
        row offers only the types a deck can show."""
        client, _cfg, _custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/draft", data={"name": "brand"},
                  files={"file": ("brand.pptx", pptx_bytes, "application/vnd.ms-powerpoint")})
        assert "Add argument" in r.text
        assert 'id="argrow-template"' in r.text
        rows = r.text.split('id="argrows"', 1)[1].split("</tbody>", 1)[0]
        assert 'name="arg_name"' not in rows
        template = r.text.split('id="argrow-template"', 1)[1].split("</template>", 1)[0]
        assert 'value="date"' in template
        assert 'value="bool"' not in template and 'value="list"' not in template

    def test_a_potx_upload_keeps_its_extension(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/draft", data={"name": "brand"},
                  files={"file": ("brand.potx", _as_potx(pptx_bytes),
                                  "application/vnd.openxmlformats-officedocument"
                                  ".presentationml.template")})
        assert r.status_code == 200
        assert (custom / "brand.potx").is_file()
        assert not (custom / "brand.pptx").exists()

    def test_a_file_that_is_not_a_presentation_is_rejected(self, admin_client):
        client, _cfg, custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/draft", data={"name": "brand"},
                  files={"file": ("brand.pptx", b"not a deck", "application/octet-stream")})
        assert "Could not open" in r.text
        assert not (custom / "brand.pptx").exists()

    def test_saving_writes_a_spec_the_registry_picks_up(self, admin_client, pptx_bytes):
        client, cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)

        r = _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx",
            "description": "Brand deck", "is_default": "1", "strip_slides": "1",
            "layout_content": "Obsah s titulkem",
            "default_footer_text": "ACME · Confidential",
            "default_language": "cs-CZ", "default_slide_numbers": "1",
        })
        assert r.status_code == 200

        spec_file = cfg / "pptx_templates.d" / "brand.yaml"
        assert spec_file.is_file()
        import yaml
        spec = yaml.safe_load(spec_file.read_text())
        assert spec["pptx_path"] == "brand.pptx"
        assert spec["default"] is True
        assert spec["layouts"] == {"content": "Obsah s titulkem"}
        assert spec["defaults"] == {
            "footer_text": "ACME · Confidential",
            "language": "cs-CZ",
            "show_slide_numbers": True,
        }

    def test_a_saved_template_becomes_usable_without_a_restart(self, admin_client, pptx_bytes):
        """"Live" for pptx means the registry re-read it, not that a tool exists."""
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        assert "brand" not in templates_mod.template_names()

        _post(client, "/admin/pptx/save",
              data={"name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1"})

        assert "brand" in templates_mod.template_names()

    def test_saving_does_not_create_an_mcp_tool(self, admin_client, pptx_bytes):
        """One presentation tool exists; templates are its argument, not tools.

        A Word template of the same name would appear in the tool list. This
        asserts against the live MCP tool registry, not against page text.
        """
        client, _cfg, custom, mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)

        names_before = _tool_names(mcp)
        _post(client, "/admin/pptx/save",
              data={"name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1"})

        assert _tool_names(mcp) == names_before
        assert "brand" not in _tool_names(mcp)

    def test_the_save_message_does_not_promise_a_tool(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        r = _post(client, "/admin/pptx/save",
                  data={"name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1"})

        assert "one of the templates the presentation tool can build on" in r.text
        assert "is now live and ready for the AI to use" not in r.text

    def test_saving_with_no_uploaded_file_is_refused_outright(self, admin_client):
        """The store refuses before the registry is ever consulted."""
        client, cfg, _custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/save",
                  data={"name": "ghost", "asset_filename": "ghost.pptx", "strip_slides": "1"})

        assert "Save failed" in r.text
        assert "does not exist yet" in r.text
        assert not (cfg / "pptx_templates.d" / "ghost.yaml").exists()

    def test_a_spec_the_registry_cannot_resolve_is_not_called_live(self):
        """The store and the registry search different directory sets.

        A file present to the store but absent from the template search path is
        a misconfiguration, not a success — the admin must not be told the
        template is usable when the tool will not find it.
        """
        from admin.app import AdminContext

        templates_mod.clear_cache()
        assert AdminContext._refresh_pptx_registry("definitely_not_registered") is False

    def test_unticked_checkboxes_are_recorded_as_off(self, admin_client, pptx_bytes):
        """An HTML checkbox sends nothing when unticked; absence must mean False."""
        client, cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        _post(client, "/admin/pptx/save",
              data={"name": "brand", "asset_filename": "brand.pptx"})

        import yaml
        spec = yaml.safe_load((cfg / "pptx_templates.d" / "brand.yaml").read_text())
        assert spec["strip_slides"] is False
        assert "default" not in spec
        assert "defaults" not in spec

    def test_preview_returns_a_deck(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        r = _post(client, "/admin/pptx/preview",
                  data={"name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1"})

        assert r.status_code == 200
        assert "presentationml.presentation" in r.headers["content-type"]
        assert len(PptxReader(io.BytesIO(r.content)).slides) == len(SAMPLE_DECK)

    def test_editing_shows_what_was_saved(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx",
            "description": "Brand deck", "layout_content": "Obsah s titulkem",
            "default_language": "cs-CZ", "strip_slides": "1",
        })
        html = client.get("/admin/pptx/brand/edit").text
        assert "Brand deck" in html
        assert "cs-CZ" in html
        assert 'value="Obsah s titulkem" selected' in html

    def test_deleting_removes_it_from_the_registry(self, admin_client, pptx_bytes):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(pptx_bytes)
        _post(client, "/admin/pptx/save",
              data={"name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1"})
        assert "brand" in templates_mod.template_names()

        _post(client, "/admin/pptx/brand/delete")

        assert "brand" not in templates_mod.template_names()
        # The source file is kept, matching the other kinds.
        assert (custom / "brand.pptx").is_file()


# =============================================================================
# Template arguments ({{name}} placeholders)
# =============================================================================

def _pptx_with_token(text="By {{presenter}}") -> bytes:
    """The shipped template with *text* in a text box on every layout."""
    import copy
    from pptx.util import Inches
    prs = PptxReader(str(TEMPLATE_16_9))
    scratch = prs.slides.add_slide(prs.slide_layouts[6])
    box = scratch.shapes.add_textbox(Inches(1), Inches(6.6), Inches(6), Inches(0.5))
    box.text_frame.text = text
    for layout in prs.slide_layouts:
        layout.shapes._spTree.append(copy.deepcopy(box._element))
    buffer = io.BytesIO()
    prs.save(buffer)
    return buffer.getvalue()


def _layout_text(deck_bytes: bytes) -> str:
    doc = PptxReader(io.BytesIO(deck_bytes))
    layout = doc.slides[0].slide_layout
    return " ".join(s.text_frame.text for s in layout.shapes
                    if s.has_text_frame and not s.is_placeholder)


ARG_FIELDS = {"arg_name": "presenter", "arg_type": "string", "arg_required": "true",
              "arg_default": "", "arg_enum": "", "arg_desc": "Who presents"}


class TestPptxArguments:

    def test_analysis_finds_the_placeholders(self):
        analysis = analyze_pptx(_pptx_with_token("{{presenter}} {{ typo }}"))
        assert analysis.placeholders == ["presenter"]
        assert analysis.conditionals == [] and analysis.content_controls == []
        assert any("{{ typo }}" in w for w in analysis.warnings)

    def test_the_upload_prefills_a_row_per_placeholder(self, admin_client):
        client, _cfg, _custom, _mcp = admin_client
        r = _post(client, "/admin/pptx/draft", data={"name": "brand"},
                  files={"file": ("brand.pptx", _pptx_with_token(), "application/octet-stream")})
        rows = r.text.split('id="argrows"', 1)[1].split("</tbody>", 1)[0]
        assert 'value="presenter"' in rows
        assert "Detected placeholders" in r.text

    def test_saving_writes_args_in_words_shape(self, admin_client):
        import yaml
        client, cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            **ARG_FIELDS})
        spec = yaml.safe_load((cfg / "pptx_templates.d" / "brand.yaml").read_text())
        assert spec["args"] == [{"name": "presenter", "type": "string", "required": True,
                                 "description": "Who presents"}]
        assert templates_mod.load_specs(force=True)[0].args[0]["name"] == "presenter"

    def test_a_save_keeps_what_the_form_cannot_show(self, admin_client):
        """defaults.table / defaults.chart written by hand used to be dropped."""
        import yaml
        client, cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        spec_dir = cfg / "pptx_templates.d"
        spec_dir.mkdir(exist_ok=True)
        (spec_dir / "brand.yaml").write_text(yaml.safe_dump({
            "name": "brand", "pptx_path": "brand.pptx",
            "defaults": {"language": "cs-CZ", "table": {"zebra": False},
                         "chart": {"legend": "bottom"}},
            "notes": "hand-written",
        }), encoding="utf-8")
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "original_name": "brand", "asset_filename": "brand.pptx",
            "strip_slides": "1", "default_language": "de-DE"})
        spec = yaml.safe_load((spec_dir / "brand.yaml").read_text())
        assert spec["defaults"]["table"] == {"zebra": False}
        assert spec["defaults"]["chart"] == {"legend": "bottom"}
        assert spec["defaults"]["language"] == "de-DE"   # the form's to set
        assert spec["notes"] == "hand-written"

    def test_the_edit_page_reconciles_placeholders_and_args(self, admin_client):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            **dict(ARG_FIELDS, arg_name="speaker")})
        html = client.get("/admin/pptx/brand/edit").text
        assert "Placeholders with no argument" in html and "presenter" in html
        assert "Args with no matching placeholder" in html and "speaker" in html

    def test_footer_and_kept_slide_tokens_are_not_orphans(self, admin_client):
        """The builder fills defaults.footer_text and, with strip_slides off,
        the template's own slides; the report must not call those args unused."""
        client, _cfg, custom, _mcp = admin_client
        data = _pptx_with_token()
        prs = PptxReader(io.BytesIO(data))
        prs.slides[0].shapes[0].text_frame.text = "{{client}}"
        buffer = io.BytesIO()
        prs.save(buffer)
        (custom / "brand.pptx").write_bytes(buffer.getvalue())
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx",
            "default_footer_text": "{{email}} · ACME",
            "arg_name": ["presenter", "email", "client"],
            "arg_type": ["string"] * 3, "arg_required": ["true"] * 3,
            "arg_default": [""] * 3, "arg_enum": [""] * 3, "arg_desc": [""] * 3})
        html = client.get("/admin/pptx/brand/edit").text
        assert "Args with no matching placeholder" not in html
        assert "Placeholders with no argument" not in html

    def test_a_failed_placeholder_scan_does_not_refuse_the_upload(self, monkeypatch):
        """is_unusable() reads "Could not …" as fatal; the builder never scans."""
        from admin.analysis import is_unusable
        from pptx_tools import template_args

        def boom(*_a, **_k):
            raise RuntimeError("odd part")
        monkeypatch.setattr(template_args, "scan_template", boom)
        analysis = analyze_pptx(_pptx_with_token())
        assert any("odd part" in w for w in analysis.warnings)
        assert is_unusable(analysis) is None

    def test_it_is_still_a_template_not_a_tool(self, admin_client):
        client, _cfg, custom, mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            "is_default": "1", **ARG_FIELDS})
        assert "brand" not in _tool_names(mcp)
        listing = client.get("/admin/powerpoint/templates").text
        assert "★ default" in listing
        delete = client.get("/admin/pptx/brand/delete").text
        assert "The live MCP tool" not in delete
        assert "design" in client.get("/admin/new/pptx").text

    def test_plain_preview_fills_a_required_arg_with_a_stand_in(self, admin_client):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        r = _post(client, "/admin/pptx/preview", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            **ARG_FIELDS})
        assert r.status_code == 200
        assert _layout_text(r.content) == "By [presenter]"

    def test_preview_with_my_values_uses_them(self, admin_client):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        r = _post(client, "/admin/pptx/preview", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            "preview_values": "1", "value_presenter": "Jana", **ARG_FIELDS})
        assert r.status_code == 200
        assert _layout_text(r.content) == "By Jana"

    def test_render_pptx_preview_passes_the_args_to_the_builder(self, tmp_path):
        path = tmp_path / "brand.pptx"
        path.write_bytes(_pptx_with_token())
        spec = {"name": "brand", "args": [{"name": "presenter", "type": "string"}]}
        data, _ = render_pptx_preview(path, spec, values={"presenter": "Jana"})
        assert _layout_text(data) == "By Jana"

    def test_a_bool_arg_keeps_its_type_in_the_editor(self, admin_client):
        """The select used to fall back to "string", so a save published it."""
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        _post(client, "/admin/pptx/save", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            **dict(ARG_FIELDS, arg_type="bool")})
        html = client.get("/admin/pptx/brand/edit").text
        rows = html.split('id="argrows"', 1)[1].split("</tbody>", 1)[0]
        assert '<option value="bool" selected>' in rows
        assert "cannot show bool or list" in html

    def test_type_spellings_the_builder_accepts_are_not_unsupported(self, admin_client):
        import yaml
        client, cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token())
        spec_dir = cfg / "pptx_templates.d"
        spec_dir.mkdir(exist_ok=True)
        (spec_dir / "brand.yaml").write_text(yaml.safe_dump({
            "name": "brand", "pptx_path": "brand.pptx",
            "args": [{"name": "presenter", "type": "str"}],
        }), encoding="utf-8")
        html = client.get("/admin/pptx/brand/edit").text
        assert "cannot show bool or list" not in html
        rows = html.split('id="argrows"', 1)[1].split("</tbody>", 1)[0]
        assert '<option value="string" selected>' in rows

    def test_a_refused_preview_value_is_escaped_in_the_error(self, admin_client):
        """The message repeats the admin's value; it must not become markup."""
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token("On {{when}}"))
        r = _post(client, "/admin/pptx/preview", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            "preview_values": "1", "value_when": "<b>soon</b>",
            **dict(ARG_FIELDS, arg_name="when", arg_type="date")})
        assert r.status_code == 400
        assert "<b>soon</b>" not in r.text and "&lt;b&gt;soon&lt;/b&gt;" in r.text

    def test_a_blank_optional_date_previews_as_unset(self, admin_client):
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(_pptx_with_token("On {{when}}"))
        r = _post(client, "/admin/pptx/preview", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            "preview_values": "1", "value_when": "",
            **dict(ARG_FIELDS, arg_name="when", arg_type="date", arg_required="false")})
        assert r.status_code == 200
        assert _layout_text(r.content) == "On "

    def test_a_warning_outside_latin1_does_not_fail_the_preview(self, admin_client):
        """Headers are latin-1; "Jiří" in a refused link target used to 500."""
        import copy
        from pptx.util import Inches
        prs = PptxReader(str(TEMPLATE_16_9))
        scratch = prs.slides.add_slide(prs.slide_layouts[6])
        box = scratch.shapes.add_textbox(Inches(1), Inches(6.6), Inches(6), Inches(0.5))
        box.text_frame.text = "Web"
        for layout in prs.slide_layouts:
            element = copy.deepcopy(box._element)
            layout.shapes._spTree.append(element)
            shape = next(s for s in layout.shapes if s._element is element)
            shape.text_frame.paragraphs[0].runs[0].hyperlink.address = "{{site}}"
        buffer = io.BytesIO()
        prs.save(buffer)
        client, _cfg, custom, _mcp = admin_client
        (custom / "brand.pptx").write_bytes(buffer.getvalue())
        r = _post(client, "/admin/pptx/preview", data={
            "name": "brand", "asset_filename": "brand.pptx", "strip_slides": "1",
            "preview_values": "1", "value_site": "Jiří",
            **dict(ARG_FIELDS, arg_name="site")})
        assert r.status_code == 200
        assert "Ji??" in r.headers["X-Preview-Warnings"]
