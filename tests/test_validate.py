"""Unit tests for OMML fallback counting (no Word needed)."""

import unittest

from docx2mathtype.validate import count_omath_outside_fallback


class TestOmathCounting(unittest.TestCase):
    def test_body_omath_counted(self):
        xml = '<w:body><m:oMath><w:r/></m:oMath></w:body>'
        body, fallback = count_omath_outside_fallback(xml)
        self.assertEqual(body, 1)
        self.assertEqual(fallback, 0)

    def test_fallback_omath_not_counted_as_body(self):
        xml = ('<w:body><mc:Fallback><m:oMath/></mc:Fallback>'
               '<m:oMath/></w:body>')
        body, fallback = count_omath_outside_fallback(xml)
        self.assertEqual(body, 1)
        self.assertEqual(fallback, 1)


if __name__ == "__main__":
    unittest.main()
