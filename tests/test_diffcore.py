import unittest

from officediff.diffcore import AlignItem, Dice, align, inline_diff, norm


def items(*texts):
    return [AlignItem(t, t, "p") for t in texts]


class DiffCoreTests(unittest.TestCase):
    def test_norm(self):
        self.assertEqual(norm("  a \n b  "), "a b")
        self.assertEqual(norm(None), "")

    def test_dice(self):
        d = Dice()
        self.assertEqual(d("hello world", "hello world"), 1.0)
        self.assertGreater(d("本季度营收 1200 万元", "本季度营收 1500 万元"), 0.6)
        self.assertLess(d("完全不同的内容", "apple banana"), 0.1)
        self.assertEqual(d("", ""), 1.0)
        self.assertEqual(d("abc", ""), 0.0)

    def test_align_replace(self):
        old = items("引言", "本季度营收 1200 万元，同比增长 10%。", "结论")
        new = items("引言", "本季度营收 1500 万元，同比增长 20%。", "结论")
        ops = align(old, new)
        self.assertEqual([o.kind for o in ops], ["equal", "replace", "equal"])
        self.assertEqual((ops[1].old, ops[1].new), (1, 1))

    def test_align_insert_delete(self):
        old = items("A", "B", "C")
        new = items("A", "X", "B", "C")
        self.assertEqual([o.kind for o in align(old, new)], ["equal", "insert", "equal", "equal"])
        self.assertEqual([o.kind for o in align(items("A", "B", "C"), items("A", "C"))],
                         ["equal", "delete", "equal"])

    def test_align_greedy_fallback(self):
        old = items(*[f"旧内容条目 {i} 号" for i in range(40)])
        new = items(*[f"新内容条目 {i} 号" for i in range(40)])
        ops = align(old, new, max_cells=100)
        self.assertEqual(len(ops), 40)
        self.assertTrue(all(o.kind == "replace" for o in ops))
        self.assertEqual([o.kind for o in align(old, new)], ["replace"] * 40)

    def test_inline_diff(self):
        segs = inline_diff("本季度营收 4,820 万元", "本季度营收 5,040 万元")
        old_side = "".join(s.text for s in segs if s.kind != "insert")
        new_side = "".join(s.text for s in segs if s.kind != "delete")
        self.assertEqual(old_side, "本季度营收 4,820 万元")
        self.assertEqual(new_side, "本季度营收 5,040 万元")
        kinds = [s.kind for s in segs]
        self.assertIn("delete", kinds)
        self.assertIn("insert", kinds)
        # numbers with thousand separators stay whole tokens
        self.assertIn("4,820", [s.text for s in segs if s.kind == "delete"])
        self.assertEqual([(s.kind, s.text) for s in inline_diff("abc", "abc")], [("equal", "abc")])
        self.assertEqual(inline_diff("", ""), [])
