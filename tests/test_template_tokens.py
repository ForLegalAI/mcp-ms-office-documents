"""The {{name}} token grammar shared by template arguments (template_tokens).

Pure-function tests: the grammar, the near-miss report, and the plan for
rebuilding a paragraph whose token Office split across several runs.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from template_tokens import (  # noqa: E402
    Piece, find_conditional_markers, find_near_misses, find_tokens, plan_runs,
)


class TestGrammar:

    def test_double_and_balanced_triple_braces_are_tokens(self):
        assert find_tokens("{{a}} and {{{b}}}") == ["a", "b"]

    def test_a_lopsided_triple_brace_is_not_a_token(self):
        """Word's pattern matches "{{{name}}"; this one keeps braces balanced."""
        assert find_tokens("{{{name}}") == []
        assert find_tokens("{{name}}}") == []
        assert find_near_misses("{{{name}} {{other}}}") == ["{{{name}}", "{{other}}}"]

    def test_each_name_is_reported_once_in_order(self):
        assert find_tokens("{{b}} {{a}} {{b}}") == ["b", "a"]

    def test_names_follow_the_word_rule(self):
        assert find_tokens("{{_x1}}") == ["_x1"]
        assert find_tokens("{{1x}}") == []

    def test_near_misses_are_the_usual_typing_mistakes(self):
        found = find_near_misses("{{ name }} {{first-name}} {{Jméno}} {{ok}}")
        assert found == ["{{ name }}", "{{first-name}}", "{{Jméno}}"]

    def test_conditional_markers_are_not_near_misses(self):
        text = "{{#if x}} {{^if y}} {{/if}}"
        assert find_near_misses(text) == []
        assert find_conditional_markers(text) == ["{{#if x}}", "{{^if y}}", "{{/if}}"]


class TestPlanRuns:

    def test_nothing_to_do_returns_none(self):
        assert plan_runs(["plain ", "text"], lambda n: True) is None

    def test_an_unwanted_token_is_left_alone(self):
        assert plan_runs(["{{x}}"], lambda n: False) is None

    def test_a_token_split_across_runs_is_rebuilt_whole(self):
        pieces = plan_runs(["By {{pres", "enter}} · ", "mail"], lambda n: True)
        assert pieces == [
            Piece("text", 0, "By "),
            Piece("token", 0, "presenter"),
            Piece("text", 1, " · "),
            Piece("text", 2, "mail"),
        ]

    def test_the_token_takes_the_run_it_starts_in(self):
        pieces = plan_runs(["a", "{", "{x}}b"], lambda n: True)
        assert Piece("token", 1, "x") in pieces
        assert pieces[-1] == Piece("text", 2, "b")

    def test_several_tokens_in_one_run(self):
        pieces = plan_runs(["{{a}}-{{b}}"], lambda n: True)
        assert [p.kind for p in pieces] == ["token", "text", "token"]

    def test_only_wanted_tokens_become_pieces(self):
        pieces = plan_runs(["{{a}} {{b}}"], lambda n: n == "b")
        assert pieces == [Piece("text", 0, "{{a}} "), Piece("token", 0, "b")]
