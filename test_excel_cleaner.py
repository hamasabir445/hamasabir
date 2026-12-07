import unittest
import pandas as pd
from excel_cleaner import clean_frame, filter_frame

class CleanerTests(unittest.TestCase):
    def setUp(self):
        self.frame = pd.DataFrame({'name': [' A ', 'A', 'B', None], 'qty': [1,1,2,3]})
    def test_trim_and_dedupe(self):
        result = clean_frame(self.frame, trim=True, deduplicate=True)
        self.assertEqual(len(result), 3)
        self.assertEqual(self.frame.iloc[0,0], ' A ')
    def test_search(self):
        self.assertEqual(len(filter_frame(self.frame, 'a')), 2)
        self.assertEqual(len(filter_frame(self.frame, '3')), 1)
        self.assertEqual(len(filter_frame(self.frame, '[')), 0)
    def test_blank_query(self):
        pd.testing.assert_frame_equal(filter_frame(self.frame, ''), self.frame)

if __name__ == '__main__': unittest.main()
