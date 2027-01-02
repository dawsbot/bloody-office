import csv
from contextlib import redirect_stdout
import io
import unittest

from gate import CASES, ORDER, report


class GateTest(unittest.TestCase):
    def batches(self, candidate):
        return [''.join(f'{case} {candidate if side=="B" and case=="calls" else 100}\n'
                        for case in CASES for _ in range(9)) for side in ORDER]

    def check(self, batches):
        with redirect_stdout(io.StringIO()):
            return report('mac', batches, csv.writer(io.StringIO()))

    def test_threshold(self):
        self.assertEqual(self.check(self.batches(102)), [])
        self.assertEqual(self.check(self.batches(103)), ['mac/calls'])

    def test_one_noisy_pair(self):
        batches = self.batches(100)
        batches[1] = self.batches(150)[1]
        self.assertEqual(self.check(batches), [])

    def test_missing_or_invalid_results_fail(self):
        batches = self.batches(100)
        for bad in [batches[:-1], [''] + batches[1:], self.batches(0), self.batches('failed')]:
            with self.assertRaises(ValueError):
                self.check(bad)


if __name__ == '__main__':
    unittest.main()
