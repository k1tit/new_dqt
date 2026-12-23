import unittest

from utils.run_progress import RunProgress, format_duration, render_bar


class RunProgressTests(unittest.TestCase):
    def test_bar_edges(self):
        self.assertEqual(render_bar(0, width=10), '.' * 10)
        self.assertEqual(render_bar(1, width=10), '#' * 10)
        self.assertEqual(render_bar(0.5, width=10), '#' * 5 + '.' * 5)

    def test_duration_format(self):
        self.assertEqual(format_duration(9), '9с')
        self.assertEqual(format_duration(75), '1м 15с')
        self.assertEqual(format_duration(3661), '1ч 01м')

    def test_phase_weights_reach_full_run(self):
        progress = RunProgress('Customer')
        progress.start()
        self.assertLess(progress.fraction(), 0.12)
        progress.set_phase('load', total=4)
        progress.update(4, 4, 'KNA1')
        self.assertAlmostEqual(progress.fraction(), 0.12, places=4)
        progress.set_phase('check', total=10)
        progress.update(5, 10, 'MARA')
        self.assertAlmostEqual(progress.fraction(), 0.12 + 0.63 * 0.5, places=4)
        progress.complete_phase()
        progress.set_phase('save', total=2)
        progress.update(2, 2)
        self.assertAlmostEqual(progress.fraction(), 0.12 + 0.63 + 0.20, places=4)
        progress.set_phase('report', total=4)
        progress.finish()
        self.assertEqual(progress.fraction(), 1.0)


if __name__ == '__main__':
    unittest.main()
