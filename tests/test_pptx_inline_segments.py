"""The inline-markdown parse, split from rendering (iter_inline_segments).

Template arguments write a value at a token's position in runs cloned from
the token, so the parse had to stand on its own. The runs apply_inline_formatting
appends must be exactly what they were before the split.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

from pptx_tools.inline_formatting import (  # noqa: E402
    CODE_FONT, InlineSegment, apply_inline_formatting, iter_inline_segments,
)


def segments(text, **kwargs):
    return list(iter_inline_segments(text, **kwargs))


class TestSegments:

    def test_plain_text_is_one_segment(self):
        assert segments("hello") == [InlineSegment("hello")]

    def test_bold_and_italic_nest(self):
        assert segments("**a *b***") == [
            InlineSegment("a ", bold=True),
            InlineSegment("b", bold=True, italic=True),
        ]

    def test_a_link_carries_its_target_on_every_label_segment(self):
        assert segments("[**x** y](https://e.cz)") == [
            InlineSegment("x", bold=True, link="https://e.cz"),
            InlineSegment(" y", link="https://e.cz"),
        ]

    def test_an_unsafe_target_is_reported_as_written(self):
        """The parse does not judge; the renderer refuses unsafe schemes."""
        assert segments("[x](file:///etc)")[0].link == "file:///etc"

    def test_escapes_are_honoured(self):
        assert segments(r"\*not\*") == [InlineSegment("*not*")]

    def test_code_strike_underline_and_baselines(self):
        found = segments("`c` ~~s~~ __u__ ^2^ ~1~")
        assert InlineSegment("c", code=True) in found
        assert InlineSegment("s", strike=True) in found
        assert InlineSegment("u", underline=True) in found
        assert InlineSegment("2", baseline="30000") in found
        assert InlineSegment("1", baseline="-25000") in found

    def test_the_starting_context_is_inherited(self):
        assert segments("x", bold=True) == [InlineSegment("x", bold=True)]


class TestRenderingIsUnchanged:

    def _paragraph(self):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        return box.text_frame.paragraphs[0]

    def test_runs_and_their_format(self):
        paragraph = self._paragraph()
        apply_inline_formatting(paragraph, "a **b** `c` [d](https://e.cz) [f](file:///x)")
        runs = paragraph.runs
        assert [r.text for r in runs] == ["a ", "b", " ", "c", " ", "d", " ", "f"]
        assert runs[1].font.bold is True
        assert runs[3].font.name == CODE_FONT
        assert runs[5].hyperlink.address == "https://e.cz"
        assert runs[7].hyperlink.address is None

    def test_hyperlinks_off_keeps_the_label_only(self):
        paragraph = self._paragraph()
        apply_inline_formatting(paragraph, "[d](https://e.cz)", hyperlinks=False)
        assert paragraph.runs[0].hyperlink.address is None
