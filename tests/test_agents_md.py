"""AGENTS.md, retired by D147 (it was the front page for OpenAI Codex, D83), and vclc's own wildcard expansion that the
Windows commands in CLAUDE.md and the guides rely on."""
import contextlib
import io
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "compiler"))
import vclc  # noqa: E402

AGENTS = ROOT / "AGENTS.md"


class AgentsMd(unittest.TestCase):   # D147: Claude Code only; the Codex helper role has ended
    TEXT = AGENTS.read_text(encoding="utf-8")

    def test_it_is_a_short_note_that_sends_everyone_to_claude_md(self):
        self.assertLess(len(self.TEXT.splitlines()), 20)
        self.assertIn("**`CLAUDE.md`**", self.TEXT)
        self.assertIn("D147", self.TEXT)

    def test_codex_has_no_part_left(self):
        self.assertIn("no longer uses OpenAI Codex", self.TEXT)
        self.assertIn("has ended", self.TEXT)
        for words in ("Your three jobs", "Put every file you changed", "codex_changes/NOTE.md"):
            self.assertNotIn(words, self.TEXT)
        self.assertFalse((ROOT / "codex_changes").exists())


class Wildcards(unittest.TestCase):   # Windows cmd and PowerShell pass specs\*.vcl through unexpanded (D83)
    def test_vclc_expands_a_pattern_itself(self):
        pattern = str(ROOT / "specs" / "task_0[12].vcl")
        with contextlib.redirect_stdout(io.StringIO()) as out:
            code = vclc.main(["vclc.py", "check", pattern])
        self.assertEqual(code, 0, out.getvalue())
        self.assertIn("task_01.vcl", out.getvalue())
        self.assertIn("task_02.vcl", out.getvalue())

    def test_a_pattern_that_matches_nothing_is_still_reported(self):
        with contextlib.redirect_stdout(io.StringIO()) as out:
            code = vclc.main(["vclc.py", "check", str(ROOT / "specs" / "no_such_*.vcl")])
        self.assertEqual(code, 1)
        self.assertIn("no_such_*.vcl", out.getvalue())


if __name__ == "__main__":
    unittest.main()
