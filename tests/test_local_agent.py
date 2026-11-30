import unittest

from app.operator.local_agent import run_local_turn


class LocalAgentTests(unittest.TestCase):
    def test_lists_procedures(self):
        reply, tools, _ctx = run_local_turn("список процедур", {})
        self.assertIn("list_procedures", tools)
        self.assertTrue(reply)

    def test_com_hint(self):
        reply, _, ctx = run_local_turn("COM21042600141", {})
        self.assertEqual(ctx.get("procedure"), "COM21042600141")
        self.assertIn("inbox", reply.lower())


if __name__ == "__main__":
    unittest.main()
