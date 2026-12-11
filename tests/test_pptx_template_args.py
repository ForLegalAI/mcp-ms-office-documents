"""Template arguments: {{name}} tokens in a PowerPoint template (template_args).

A template author types {{presenter}} into a layout and declares it under
``args`` in the template's YAML, in the same shape a Word dynamic template
uses; the caller passes ``template_args``. These tests build templates with
tokens in every place the builder fills — layouts, the master, groups,
tables, kept slides, link targets — and in the places it deliberately does
not, and assert on the saved deck.
"""

import copy
import sys
from pathlib import Path
from types import SimpleNamespace

project_root = Path(__file__).parent.parent
sys.path.insert(0, str(project_root))

import pytest  # noqa: E402
from lxml import etree  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE  # noqa: E402
from pptx.enum.shapes import PP_PLACEHOLDER  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Inches  # noqa: E402

from pptx_tools import template_args as ta  # noqa: E402
from pptx_tools import warnings as W  # noqa: E402
from pptx_tools.slide_builder import PowerpointPresentation  # noqa: E402
from pptx_tools.templates import TemplateSpec, open_template  # noqa: E402

BASE = project_root / "default_templates" / "default_pptx_template_16_9.pptx"
DECK = [{"type": "title", "title": "Deck", "subtitle": "Sub"},
        {"type": "content", "title": "Body", "body": "- a"}]

PRESENTER = {"name": "presenter", "type": "string", "description": "Who presents",
             "required": True}
EMAIL = {"name": "email", "type": "string", "description": "E-mail", "required": False}


# =============================================================================
# Building templates with tokens
# =============================================================================

class TemplateBuilder:
    """Puts text boxes with tokens on the layouts and the master of a copy of
    the shipped template. Shapes are drawn on a scratch slide (layout shapes
    cannot be added through python-pptx) and moved; the builder strips the
    scratch slide like any template slide."""

    def __init__(self):
        self.prs = Presentation(str(BASE))
        self.scratch = self.prs.slides.add_slide(self.prs.slide_layouts[6])

    def _box(self, runs):
        box = self.scratch.shapes.add_textbox(Inches(1), Inches(6.6), Inches(8), Inches(0.5))
        paragraph = box.text_frame.paragraphs[0]
        for spec in runs:
            text, bold = (spec, False) if isinstance(spec, str) else spec
            run = paragraph.add_run()
            run.text = text
            if bold:
                run.font.bold = True
        return box

    def _move(self, shape, owner):
        element = copy.deepcopy(shape._element)
        owner.shapes._spTree.append(element)
        return next(s for s in owner.shapes if s._element is element)

    def on_layouts(self, runs, link=None, click=None):
        box = self._box(runs)
        for layout in self.prs.slide_layouts:
            moved = self._move(box, layout)
            if link:
                for run in moved.text_frame.paragraphs[0].runs:
                    run.hyperlink.address = link
            if click:
                moved.click_action.hyperlink.address = click
        return self

    def on_master(self, runs):
        self._move(self._box(runs), self.prs.slide_masters[0])
        return self

    def group_on_layouts(self, text):
        group = self.scratch.shapes.add_group_shape()
        box = group.shapes.add_textbox(Inches(1), Inches(6.6), Inches(4), Inches(0.5))
        box.text_frame.text = text
        for layout in self.prs.slide_layouts:
            self._move(group, layout)
        return self

    def table_on_layouts(self, text):
        frame = self.scratch.shapes.add_table(1, 1, Inches(1), Inches(6.6),
                                              Inches(4), Inches(0.5))
        frame.table.cell(0, 0).text = text
        for layout in self.prs.slide_layouts:
            self._move(frame, layout)
        return self

    def in_footer_placeholders(self, text):
        for layout in self.prs.slide_layouts:
            for ph in layout.placeholders:
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                    ph.text_frame.text = text
        return self

    def on_scratch_slide(self, text):
        self._box([text])
        return self

    def save(self, path):
        self.prs.save(str(path))
        return path


def spec_for(path, args=(), **kwargs):
    return TemplateSpec(name="tpl", path=Path(path), args=[dict(a) for a in args], **kwargs)


def build(path, args=(), template_args=None, slides=DECK, **kwargs):
    spec_kwargs = {k: kwargs.pop(k) for k in ("defaults", "strip_slides") if k in kwargs}
    spec = spec_for(path, args, **spec_kwargs)
    pres = PowerpointPresentation(slides, "16:9", template_spec=spec,
                                  template_args=template_args, **kwargs)
    return pres, Presentation(pres.save())


def layout_box(deck, slide_index=0, needle=None):
    """The token box on the layout a built slide sits on."""
    layout = deck.slides[slide_index].slide_layout
    for shape in layout.shapes:
        if shape.has_text_frame and not shape.is_placeholder and (
                needle is None or needle in shape.text_frame.text):
            return shape
    raise AssertionError("no text box on the layout")


def codes(pres):
    return [w.code for w in pres.warnings]


def dangling_ids(part):
    return [rid for rid in part._element.xpath("//@r:id") if rid not in part.rels]


# =============================================================================
# Where tokens are filled
# =============================================================================

class TestWhereTokensAreFilled:

    def test_a_layout_token_reaches_every_slide_on_that_layout(self, tmp_path):
        path = TemplateBuilder().on_layouts(["By {{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER], [{"name": "presenter", "value": "Jana"}])
        for index in range(len(deck.slides)):
            assert layout_box(deck, index).text_frame.text == "By Jana"

    def test_a_master_token_is_filled(self, tmp_path):
        path = TemplateBuilder().on_master(["© {{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        master = deck.slide_masters[0]
        assert any(s.has_text_frame and s.text_frame.text == "© Jana" for s in master.shapes)

    def test_groups_and_tables_are_reached(self, tmp_path):
        path = (TemplateBuilder().group_on_layouts("G {{presenter}}")
                .table_on_layouts("T {{presenter}}").save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        layout = deck.slides[0].slide_layout
        group = next(s for s in layout.shapes if s.shape_type == 6)
        assert group.shapes[0].text_frame.text == "G Jana"
        table = next(s for s in layout.shapes if getattr(s, "has_table", False) and s.has_table)
        assert table.table.cell(0, 0).text == "T Jana"

    def test_placeholders_in_layouts_are_left_alone(self, tmp_path):
        """A footer placeholder is never copied onto a slide; filling it would
        promise something the deck does not show. The scan says so."""
        path = TemplateBuilder().in_footer_placeholders("{{presenter}}").save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        footers = [ph for ph in deck.slide_layouts[0].placeholders
                   if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER]
        assert footers and footers[0].text_frame.text == "{{presenter}}"
        scan = ta.scan_template(open_template(path))
        assert scan.in_placeholders == ["presenter"]
        assert "presenter" not in scan.tokens

    def test_kept_template_slides_are_filled(self, tmp_path):
        path = TemplateBuilder().on_scratch_slide("Kept {{presenter}}").save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"}, strip_slides=False)
        texts = [s.text_frame.text for s in deck.slides[0].shapes if s.has_text_frame]
        assert "Kept Jana" in texts

    def test_every_master_is_walked(self):
        layout_a, layout_b = SimpleNamespace(shapes="la"), SimpleNamespace(shapes="lb")
        masters = [SimpleNamespace(shapes="ma", slide_layouts=[layout_a]),
                   SimpleNamespace(shapes="mb", slide_layouts=[layout_b])]
        fake = SimpleNamespace(slide_masters=masters, slides=[])
        walked = [shapes for _owner, shapes, _skip in ta._sources(fake, False)]
        assert walked == ["ma", "la", "mb", "lb"]

    def test_charts_are_not_reached_and_the_scan_says_so(self, tmp_path):
        builder = TemplateBuilder()
        data = CategoryChartData()
        data.categories = ["{{presenter}}"]
        data.add_series("s", [1])
        builder.scratch.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1),
                                         Inches(4), Inches(3), data)
        path = builder.save(tmp_path / "t.pptx")
        scan = ta.scan_template(open_template(path), keep_slides=True)
        assert any("/charts/" in part for part in scan.unreached_parts)

    def test_the_caller_text_is_left_as_written(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        slides = [{"type": "content", "title": "Hi {{presenter}}", "body": "- {{presenter}}"}]
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"}, slides=slides,
                        footer_text="By {{presenter}}")
        texts = " ".join(s.text_frame.text for s in deck.slides[0].shapes if s.has_text_frame)
        assert "Hi {{presenter}}" in texts and "By {{presenter}}" in texts


# =============================================================================
# Runs and values
# =============================================================================

class TestRunsAndValues:

    def test_a_split_token_takes_the_format_of_the_run_it_starts_in(self, tmp_path):
        path = (TemplateBuilder().on_layouts([("By {{pres", True), "enter}} today"])
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        runs = layout_box(deck).text_frame.paragraphs[0].runs
        assert "".join(r.text for r in runs) == "By Jana today"
        jana = next(r for r in runs if r.text == "Jana")
        assert jana.font.bold is True
        today = next(r for r in runs if r.text == " today")
        assert today.font.bold is not True

    def test_inline_markdown_in_a_value(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER],
                        {"presenter": "**Dr.** Jana [web](https://e.cz) `c`"})
        runs = layout_box(deck).text_frame.paragraphs[0].runs
        by_text = {r.text: r for r in runs}
        assert by_text["Dr."].font.bold is True
        assert by_text["web"].hyperlink.address == "https://e.cz"
        assert by_text["c"].font.name == "Courier New"

    def test_an_unsafe_markdown_link_is_kept_as_its_label_and_reported(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        pres, deck = build(path, [PRESENTER], {"presenter": "[x](file:///etc/passwd)"})
        run = layout_box(deck).text_frame.paragraphs[0].runs[0]
        assert run.text == "x" and run.hyperlink.address is None
        assert W.LINK_REFUSED in codes(pres)

    def test_a_markdown_link_inside_a_template_link_renders_as_its_label(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["{{presenter}}"], link="https://firm.cz")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER], {"presenter": "[x](https://other.cz)"})
        run = layout_box(deck).text_frame.paragraphs[0].runs[0]
        assert run.text == "x" and run.hyperlink.address == "https://firm.cz"

    @pytest.mark.parametrize("value", ["Jana\nNová", "Jana\\nNová", "Jana\r\nNová"])
    def test_a_newline_becomes_a_line_break(self, tmp_path, value):
        """Normalised the way a Word template normalises one, literal \\n included."""
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER], {"presenter": value})
        paragraph = layout_box(deck).text_frame.paragraphs[0]
        assert len(paragraph._p.findall(qn("a:br"))) == 1
        assert [r.text for r in paragraph.runs] == ["Jana", "Nová"]

    def test_control_characters_are_removed_and_reported(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        pres, deck = build(path, [PRESENTER], {"presenter": "Ja\x01na"})
        assert layout_box(deck).text_frame.text == "Jana"
        assert W.CONTROL_CHARS_REMOVED in codes(pres)

    def test_a_value_is_written_once_not_expanded_again(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["{{presenter}} {{email}}"])
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER, EMAIL],
                        {"presenter": "{{email}}", "email": "x@y.cz"})
        assert layout_box(deck).text_frame.text == "{{email}} x@y.cz"


# =============================================================================
# Link targets
# =============================================================================

class TestLinkTargets:

    def _targets(self, deck):
        part = deck.slides[0].slide_layout.part
        return {rid: rel.target_ref for rid, rel in part.rels.items() if rel.is_external}

    def test_a_token_inside_a_target_is_percent_encoded(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["mail"], link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [EMAIL], {"email": "jana@x.cz?bcc=evil@y.cz"})
        assert list(self._targets(deck).values()) == ["mailto:jana@x.cz%3Fbcc%3Devil@y.cz"]

    def test_a_whole_target_token_takes_the_value_as_written(self, tmp_path):
        path = TemplateBuilder().on_layouts(["web"], link="{{email}}").save(tmp_path / "t.pptx")
        _, deck = build(path, [EMAIL], {"email": "https://firm.cz/?a=1"})
        assert list(self._targets(deck).values()) == ["https://firm.cz/?a=1"]

    def test_an_encoded_token_in_a_target_is_found(self, tmp_path):
        """PowerPoint may store the braces of a typed link percent-encoded."""
        path = (TemplateBuilder().on_layouts(["mail"], link="mailto:%7B%7Bemail%7D%7D")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [EMAIL], {"email": "jana@x.cz"})
        assert list(self._targets(deck).values()) == ["mailto:jana@x.cz"]

    def test_an_unsafe_result_removes_the_link_and_keeps_the_text(self, tmp_path):
        path = TemplateBuilder().on_layouts(["web"], link="{{email}}").save(tmp_path / "t.pptx")
        pres, deck = build(path, [EMAIL], {"email": "javascript:alert(1)"})
        assert self._targets(deck) == {}
        assert layout_box(deck).text_frame.text == "web"
        assert W.TEMPLATE_ARG_LINK_REFUSED in codes(pres)

    def test_an_empty_value_removes_the_link_quietly(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["mail"], link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        pres, deck = build(path, [EMAIL], None)
        assert self._targets(deck) == {}
        assert W.TEMPLATE_ARG_LINK_REFUSED not in codes(pres)

    def test_a_relationship_shared_by_several_runs_leaves_nothing_dangling(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["a", "b", "c"], link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [EMAIL], {"email": "jana@x.cz"})
        part = deck.slides[0].slide_layout.part
        assert list(self._targets(deck).values()) == ["mailto:jana@x.cz"]
        assert dangling_ids(part) == []
        runs = layout_box(deck).text_frame.paragraphs[0].runs
        assert all(r.hyperlink.address == "mailto:jana@x.cz" for r in runs)

    def test_a_shape_click_link_is_filled(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["logo"], click="https://{{email}}.cz")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [EMAIL], {"email": "firm"})
        assert "https://firm.cz" in self._targets(deck).values()

    def test_a_token_in_a_text_link_run_keeps_the_link(self, tmp_path):
        """The token's run carries a link: every run cloned from it shares the
        relationship, and removing the original runs drops nothing in use."""
        path = (TemplateBuilder().on_layouts(["{{presenter}}"], link="https://firm.cz")
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER], {"presenter": "Jana *Nová*"})
        part = deck.slides[0].slide_layout.part
        runs = layout_box(deck).text_frame.paragraphs[0].runs
        assert all(r.hyperlink.address == "https://firm.cz" for r in runs)
        assert dangling_ids(part) == []

    def test_a_value_is_not_filled_with_another_value(self, tmp_path):
        """A value of "{{other}}" is percent-encoded once, never re-scanned."""
        path = (TemplateBuilder().on_layouts(["mail"], link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        other = {"name": "other", "type": "string", "description": "", "required": False}
        _, deck = build(path, [EMAIL, other], {"email": "{{other}}", "other": "x@y.cz"})
        assert list(self._targets(deck).values()) == ["mailto:%7B%7Bother%7D%7D"]

    def test_a_link_in_a_value_is_caller_text(self, tmp_path):
        """Tokens in the value's own markdown link are never filled."""
        path = TemplateBuilder().on_layouts(["By {{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [PRESENTER, EMAIL],
                        {"presenter": "[Jana](https://firm.cz/{{email}})", "email": "x"})
        assert list(self._targets(deck).values()) == ["https://firm.cz/{{email}}"]


# =============================================================================
# Values: Word's rules
# =============================================================================

class TestValues:

    def test_every_problem_is_raised_together(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        args = [PRESENTER,
                {"name": "count", "type": "int", "description": "", "required": False},
                {"name": "when", "type": "date", "description": "", "required": False},
                {"name": "note", "type": "string", "description": "", "required": False}]
        with pytest.raises(ValueError) as caught:
            build(path, args, [{"name": "count", "value": "many"},
                               {"name": "when", "value": "next week"},
                               {"name": "note", "value": "x" * 501},
                               {"name": "note", "value": "y"}])
        message = str(caught.value)
        assert "missing required argument(s): presenter (Who presents)" in message
        assert "'count' must be a whole number" in message
        assert "'when' must be a date written YYYY-MM-DD" in message
        assert "'note' is 501 characters long" in message
        assert "'note' is given more than once" in message

    def test_a_blank_optional_number_or_date_is_not_set(self, tmp_path):
        """The schema publishes every value as a string, so "" means unset."""
        args = [{"name": "count", "type": "int", "description": "", "required": False,
                 "default": 3},
                {"name": "when", "type": "date", "description": "", "required": False}]
        resolved = ta.resolve_values(args, [{"name": "count", "value": " "},
                                            {"name": "when", "value": ""}], "tpl")
        assert resolved.values == {"count": "3", "when": ""}
        required = [dict(args[0], required=True)]
        required[0].pop("default")
        with pytest.raises(ValueError, match="'count' must be a whole number"):
            ta.resolve_values(required, [{"name": "count", "value": ""}], "tpl")

    def test_a_blank_choice_or_a_blank_value_with_a_default_is_not_set(self):
        """Blank means unset for an enum, and for an argument with a default
        even when it is (by default) required."""
        args = [{"name": "mark", "type": "string", "description": "", "required": False,
                 "enum": ["A", "B"]},
                {"name": "level", "type": "string", "description": "", "required": True,
                 "enum": ["Public", "Internal"], "default": "Internal"},
                {"name": "count", "type": "int", "description": "", "required": True,
                 "default": 7}]
        resolved = ta.resolve_values(args, [{"name": "mark", "value": ""},
                                            {"name": "level", "value": " "},
                                            {"name": "count", "value": ""}], "tpl")
        assert resolved.values == {"mark": "", "level": "Internal", "count": "7"}

    def test_a_failed_call_names_the_undeclared_names_too(self):
        """A misspelt name is usually why a required one is missing; the
        error is the caller's one chance to see it."""
        args = [{"name": "client", "type": "string", "description": "", "required": True}]
        with pytest.raises(ValueError) as caught:
            ta.resolve_values(args, [{"name": "Client", "value": "x"}], "tpl")
        message = str(caught.value)
        assert "missing required argument(s): client" in message
        assert "not declared, and ignored: 'Client'" in message
        assert "case-sensitive; it declares: client" in message

    def test_a_failed_call_names_the_optional_args_it_did_not_give(self):
        """A model that skipped the listing learns the rest from the error."""
        args = [{"name": "client", "type": "string", "description": "", "required": True},
                {"name": "when", "type": "date", "description": "", "required": False},
                {"name": "ref", "type": "string", "description": "", "required": True,
                 "default": "R-1"},
                {"name": "email", "type": "string", "description": "", "required": False}]
        with pytest.raises(ValueError) as caught:
            ta.resolve_values(args, [{"name": "email", "value": "a@b.cz"}], "tpl")
        assert str(caught.value).endswith("optional, not given: when, ref.")

    def test_required_is_the_default_as_in_word(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        undeclared_required = {"name": "presenter", "type": "string", "description": ""}
        spec_args = ta.normalize_args([undeclared_required], "tpl")
        assert spec_args[0]["required"] is True
        with pytest.raises(ValueError, match="missing required"):
            build(path, spec_args, None)

    def test_an_optional_arg_takes_its_default_else_nothing(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["[{{presenter}}|{{email}}]"])
                .save(tmp_path / "t.pptx"))
        args = [dict(PRESENTER, required=False, default="Office"), EMAIL]
        _, deck = build(path, args, None)
        assert layout_box(deck).text_frame.text == "[Office|]"

    def test_a_required_arg_with_a_default_is_satisfied_by_it(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [dict(PRESENTER, default="Office")], None)
        assert layout_box(deck).text_frame.text == "Office"

    def test_an_undeclared_token_stays_as_written(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["{{presenter}} {{other}}"])
                .save(tmp_path / "t.pptx"))
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        assert layout_box(deck).text_frame.text == "Jana {{other}}"

    def test_an_unknown_name_is_ignored_and_reported(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        pres, _ = build(path, [PRESENTER], {"presenter": "Jana", "nickname": "J"})
        warning = next(w for w in pres.warnings if w.code == W.TEMPLATE_ARG_UNKNOWN)
        assert warning.severity == "info" and "'nickname'" in warning.message

    @pytest.mark.parametrize("arg, given, shown", [
        ({"type": "int"}, "042", "42"),
        ({"type": "float"}, "2", "2.0"),
        ({"type": "date"}, "2026-12-11", "2026-12-11"),
        ({"type": "string", "enum": [1, 2]}, "2", "2"),
        ({"type": "string", "enum": ["a", "b"]}, "b", "b"),
    ])
    def test_values_are_shown_as_word_shows_them(self, tmp_path, arg, given, shown):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        declared = dict(PRESENTER, **arg)
        _, deck = build(path, [declared], {"presenter": given})
        assert layout_box(deck).text_frame.text == shown

    @pytest.mark.parametrize("given", ["nan", "inf", "-inf"])
    def test_a_float_must_be_finite(self, tmp_path, given):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        with pytest.raises(ValueError, match="finite"):
            build(path, [dict(PRESENTER, type="float")], {"presenter": given})

    def test_an_enum_refuses_anything_else(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        with pytest.raises(ValueError, match="must be one of '1', '2'"):
            build(path, [dict(PRESENTER, enum=[1, 2])], {"presenter": "3"})

    def test_a_yaml_default_is_substituted_as_written(self, tmp_path):
        """Word does not validate a default either."""
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        _, deck = build(path, [dict(PRESENTER, type="int", default="lots")], None)
        assert layout_box(deck).text_frame.text == "lots"

    def test_the_cap_counts_characters_after_cleaning(self, tmp_path):
        """Newlines are normalised and control characters removed first, so
        neither counts against the limit."""
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        value = "x" * 499 + "\x01\x02"
        build(path, [PRESENTER], {"presenter": value})


# =============================================================================
# Footer, fallbacks, and the shared spec
# =============================================================================

class TestFooterAndFallbacks:

    def test_the_template_footer_takes_arguments_as_plain_text(self, tmp_path):
        path = TemplateBuilder().save(tmp_path / "t.pptx")
        pres, _ = build(path, [PRESENTER], {"presenter": "**Dr.** Jana\nNová"},
                        defaults={"footer_text": "{{presenter}} | Firm"})
        assert pres._footer_text == "Dr. Jana Nová | Firm"

    def test_the_shared_spec_is_not_changed_by_a_build(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        spec = spec_for(path, [PRESENTER], defaults={"footer_text": "{{presenter}}"})
        before = (copy.deepcopy(spec.args), copy.deepcopy(spec.defaults))
        PowerpointPresentation(DECK, "16:9", template_spec=spec,
                               template_args={"presenter": "Jana"}).save()
        assert (spec.args, spec.defaults) == before

    def test_a_template_without_args_is_unchanged(self, tmp_path):
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        pres, deck = build(path, [], None)
        assert layout_box(deck).text_frame.text == "{{presenter}}"
        assert pres.warnings == []

    def test_args_sent_to_a_template_that_takes_none_are_reported(self, tmp_path):
        path = TemplateBuilder().save(tmp_path / "t.pptx")
        pres, _ = build(path, [], {"presenter": "Jana"})
        assert codes(pres) == [W.TEMPLATE_ARG_UNKNOWN]

    def test_the_built_in_theme_fallback_reports_args_as_unknown(self, tmp_path):
        spec = spec_for(tmp_path / "missing.pptx", [PRESENTER])
        pres = PowerpointPresentation(DECK, "16:9", template_spec=spec,
                                      template_args={"presenter": "Jana"})
        assert W.TEMPLATE_UNREADABLE in codes(pres)
        assert W.TEMPLATE_ARG_UNKNOWN in codes(pres)

    def test_a_potx_template_is_filled(self, tmp_path):
        import zipfile
        pptx = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        potx = tmp_path / "t.potx"
        with zipfile.ZipFile(pptx) as src, zipfile.ZipFile(potx, "w") as dst:
            for item in src.infolist():
                data = src.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(b"presentationml.presentation.main+xml",
                                        b"presentationml.template.main+xml")
                dst.writestr(item, data)
        _, deck = build(potx, [PRESENTER], {"presenter": "Jana"})
        assert layout_box(deck).text_frame.text == "Jana"

    def test_an_emptied_placeholder_on_a_kept_slide_is_dropped(self, tmp_path):
        """A kept slide's placeholder holding only an empty argument is an
        unused placeholder like any other, and is removed."""
        builder = TemplateBuilder()
        slide = builder.prs.slides.add_slide(builder.prs.slide_layouts[1])
        slide.shapes.title.text_frame.text = "{{email}}"
        path = builder.save(tmp_path / "t.pptx")
        _, deck = build(path, [EMAIL], None, strip_slides=False)
        kept = deck.slides[1]
        assert all(not (s.is_placeholder and s.placeholder_format.type == PP_PLACEHOLDER.TITLE)
                   for s in kept.shapes)

    def test_the_saved_deck_is_well_formed(self, tmp_path):
        path = (TemplateBuilder().on_layouts([("By {{pres", True), "enter}}"],
                                             link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        pres, _ = build(path, [PRESENTER, EMAIL],
                        {"presenter": "A\nB **c**", "email": "a@b.cz"})
        reopened = Presentation(pres.save())
        for layout in reopened.slide_layouts:
            assert dangling_ids(layout.part) == []
            etree.fromstring(layout.part.blob)


# =============================================================================
# The scan behind validation and discovery
# =============================================================================

class TestScan:

    def test_tokens_in_text_and_link_targets_are_found(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["{{presenter}}"], link="mailto:{{email}}")
                .save(tmp_path / "t.pptx"))
        assert ta.scan_template(open_template(path)).tokens == ["presenter", "email"]

    def test_a_token_crossing_a_line_break_is_a_near_miss(self, tmp_path):
        builder = TemplateBuilder().on_layouts(["{{pres", "enter}}"])
        for layout in builder.prs.slide_layouts:
            for shape in layout.shapes:
                if shape.has_text_frame and "{{pres" in shape.text_frame.text:
                    runs = shape.text_frame.paragraphs[0]._p.findall(qn("a:r"))
                    runs[0].addnext(etree.SubElement(runs[0].getparent(), qn("a:br")))
        path = builder.save(tmp_path / "t.pptx")
        scan = ta.scan_template(open_template(path))
        assert "presenter" not in scan.tokens

    def test_issues_are_worded_for_the_author(self, tmp_path):
        path = (TemplateBuilder().on_layouts(["{{presenter}} {{ typo }} {{#if x}}"])
                .in_footer_placeholders("{{footer}}").save(tmp_path / "t.pptx"))
        scan = ta.scan_template(open_template(path))
        issues = " | ".join(scan.issues([EMAIL]))
        assert "tokens with no declared arg (left as written): presenter" in issues
        assert "args no token uses: email" in issues
        assert "never reach a slide" in issues and "footer" in issues
        assert "{{ typo }}" in issues
        assert "{{#if x}}" in issues
        assert all("declared" not in line for line in scan.issues(None))

    def test_an_arg_used_only_in_the_footer_default_is_not_an_orphan(self, tmp_path):
        """The builder fills defaults.footer_text, so the scan reads it too."""
        path = TemplateBuilder().on_layouts(["{{presenter}}"]).save(tmp_path / "t.pptx")
        scan = ta.scan_template(open_template(path), footer_text="{{email}} · {{ typo }}")
        assert scan.tokens == ["email", "presenter"]
        issues = " | ".join(scan.issues([PRESENTER, EMAIL]))
        assert "args no token uses" not in issues
        assert "{{ typo }}" in issues


# =============================================================================
# The tool boundary
# =============================================================================

class TestToolBoundary:

    @pytest.fixture
    def registered(self, tmp_path, monkeypatch):
        import yaml
        import template_utils
        from pptx_tools import templates as templates_mod

        config, custom = tmp_path / "config", tmp_path / "custom"
        config.mkdir()
        custom.mkdir()
        TemplateBuilder().on_layouts(["{{presenter}}"]).save(custom / "brand.pptx")
        (config / "pptx_templates.yaml").write_text(yaml.safe_dump({"templates": [{
            "name": "brand", "pptx_path": "brand.pptx",
            "args": [{"name": "presenter", "type": "string",
                      "description": "Who presents"}],
        }]}), encoding="utf-8")
        monkeypatch.setattr(templates_mod, "_APP_CONFIG_DIR", tmp_path / "nonexistent")
        monkeypatch.setattr(templates_mod, "_LOCAL_CONFIG_DIR", config)
        monkeypatch.setattr(template_utils, "_candidate_dirs", lambda: [custom])
        templates_mod.clear_cache()
        yield
        templates_mod.clear_cache()

    @staticmethod
    async def call(monkeypatch, tool, **arguments):
        import main
        from fastmcp import Client

        async def fake_upload(file_buffer, extension, file_name, user_context, message, **kw):
            return "https://example.invalid/deck.pptx"

        monkeypatch.setattr(main, "upload_and_format_response", fake_upload)
        async with Client(main.mcp) as client:
            return await client.call_tool(tool, arguments, raise_on_error=False)

    async def test_the_listing_publishes_each_templates_args(self, monkeypatch, registered):
        result = await self.call(monkeypatch, "list_presentation_templates")
        brand = result.data["templates"][0]
        assert brand["args"] == [{"name": "presenter", "type": "string",
                                  "description": "Who presents", "required": True}]

    async def test_values_reach_the_deck(self, monkeypatch, registered):
        result = await self.call(monkeypatch, "create_powerpoint_presentation",
                                 slides=DECK, template="brand",
                                 template_args=[{"name": "presenter", "value": "Jana"}])
        assert not result.is_error

    async def test_a_plain_map_is_understood(self, monkeypatch, registered):
        result = await self.call(monkeypatch, "create_powerpoint_presentation",
                                 slides=DECK, template="brand",
                                 template_args={"presenter": "Jana"})
        assert not result.is_error

    async def test_a_missing_required_arg_fails_the_call_and_says_why(self, monkeypatch,
                                                                       registered):
        result = await self.call(monkeypatch, "create_powerpoint_presentation",
                                 slides=DECK, template="brand")
        assert result.is_error
        assert "presenter (Who presents)" in result.content[0].text


class TestShapesWithoutAType:

    def test_a_shape_python_pptx_cannot_classify_does_not_fail_the_build(self, tmp_path):
        """shape_type raises NotImplementedError for a p:sp with no geometry."""
        builder = TemplateBuilder().on_layouts(["By {{presenter}}"])
        odd = builder.scratch.shapes.add_shape(1, Inches(1), Inches(1), Inches(1), Inches(1))
        odd._element.spPr.remove(odd._element.spPr.find(qn("a:prstGeom")))
        for layout in builder.prs.slide_layouts:
            layout.shapes._spTree.append(copy.deepcopy(odd._element))
        path = builder.save(tmp_path / "t.pptx")
        assert ta.scan_template(open_template(path)).tokens == ["presenter"]
        _, deck = build(path, [PRESENTER], {"presenter": "Jana"})
        assert layout_box(deck, needle="By").text_frame.text == "By Jana"
