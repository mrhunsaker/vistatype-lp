import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "python"))

from vistatype_lp.large_print import PAGE_PRESETS, inches_to_hundredth_mm, validate_font_size

class LargePrintHelpersTest(unittest.TestCase):
    def test_letter_preset(self):
        self.assertEqual(PAGE_PRESETS["letter"].width_in, 8.5)
        self.assertEqual(PAGE_PRESETS["letter"].height_in, 11.0)
    def test_inches_conversion(self):
        self.assertEqual(inches_to_hundredth_mm(1), 2540)
    def test_font_size_bounds(self):
        self.assertEqual(validate_font_size(18), 18)
        for value in (11, 73, 0, -1):
            with self.assertRaises(ValueError):
                validate_font_size(value)

if __name__ == "__main__":
    unittest.main()
