from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from scripts import build_contract_v11_support_docs as builder


ROOT = Path(__file__).resolve().parents[1]


class ContractV11SupportDocsTests(unittest.TestCase):
    def test_sources_are_approved_and_outputs_are_stable(self) -> None:
        self.assertEqual(len(builder.DOCUMENTS), 2)
        self.assertEqual(len(builder.OUTPUTS), 4)
        for spec in builder.DOCUMENTS:
            text = spec.source.read_text(encoding="utf-8")
            builder.validate_source(spec, text)
            self.assertIn("V1.1", text.splitlines()[0])

    def test_build_all_creates_native_docx_files(self) -> None:
        original_out = builder.OUT
        with TemporaryDirectory() as tmpdir:
            builder.OUT = Path(tmpdir)
            try:
                outputs = builder.build_all(build_pdf=False)
                self.assertEqual(len(outputs), 2)
                for path in outputs:
                    self.assertEqual(path.suffix, ".docx")
                    self.assertTrue(path.exists())
                    self.assertGreater(path.stat().st_size, 25_000)
            finally:
                builder.OUT = original_out


if __name__ == "__main__":
    unittest.main()
