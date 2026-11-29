import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import nullcontext
from pathlib import Path
from unittest.mock import MagicMock, patch


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from convert_mathtype import load_targets, probe, publish
from verify_mathtype import MAIN, Equation, inventory, verify_preservation


BASE = r"$\sin^2\theta+\cos^2\theta=1$"
INLINE = r"$\eta=\frac{P_{\mathrm{out}}}{P_{\mathrm{in}}}$"
INLINE_EXTRA = r"$b^2=4$"
DISPLAY = r"\[A=\left[\begin{array}{cc}2&1\\1&3\end{array}\right]\]"
TEX_ONLY = r"$z=7$"
SCRIPT = ROOT / "scripts" / "convert_mathtype.py"


def target(id, paragraph, tex, **kwargs):
    return {"id": id, "paragraph": paragraph, "tex": tex, "kind": kwargs.pop("kind", "inline"), **kwargs}


def manifest(path, rows):
    path.write_text(json.dumps({"version": 1, "targets": rows}, ensure_ascii=False), encoding="utf-8")
    return path


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


class ContractTests(unittest.TestCase):
    def test_manifest_requires_unique_ids_and_delimiters(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "manifest.json"
            valid = target("e1", 1, INLINE)
            self.assertEqual(load_targets(manifest(p, [valid]))[0].tex, INLINE)
            for rows, text in [([valid, valid], "repeated id"),
                               ([target("e2", 1, "not delimited")], "delimited"),
                               ([target("e2", 1, INLINE, number="(1)")], "display target")]:
                with self.subTest(text=text), self.assertRaisesRegex(ValueError, text):
                    load_targets(manifest(p, rows))

    def test_native_hash_must_be_preserved_at_non_target_position(self):
        existing = Equation(MAIN, 1, "old", 25, 100)
        new = Equation(MAIN, 2, "new", 25, 100)
        before = {MAIN: [existing]}
        self.assertIn("e2", verify_preservation(before, {MAIN: [existing, new]}, [existing, "e2"]))
        with self.assertRaisesRegex(ValueError, "data changed"):
            verify_preservation(before, {MAIN: [new, existing]}, [existing, "e2"])

    def test_probe_fails_when_macro_unavailable(self):
        app, doc = MagicMock(), MagicMock()
        app.Run.side_effect = RuntimeError("macro unavailable")
        with patch("convert_mathtype.temporary_doc", return_value=nullcontext(doc)):
            with self.assertRaisesRegex(RuntimeError, "could not run MTCommand_TeXToggle"):
                probe(app)

    def test_failed_worker_does_not_publish_or_change_input(self):
        import argparse

        with tempfile.TemporaryDirectory() as d:
            base = Path(d)
            source, output = base / "source.docx", base / "result.docx"
            source.write_bytes(b"test source")
            args = argparse.Namespace(input=source, output=output, timeout=1,
                                      manifest=manifest(base / "targets.json", [target("e1", 1, INLINE)]))
            with patch("convert_mathtype.reject_internet_mark"), patch(
                "convert_mathtype.run_worker", side_effect=RuntimeError("worker timed out")
            ):
                with self.assertRaisesRegex(RuntimeError, "timed out"):
                    publish(args)
            self.assertEqual(source.read_bytes(), b"test source")
            self.assertFalse(output.exists())


@unittest.skipUnless(sys.platform == "win32" and os.getenv("MATHTYPE_WINDOWS_TESTS") == "1",
                     "opt-in: Windows desktop Word, MathType, and python-docx required")
class DesktopTests(unittest.TestCase):
    def invoke(self, source, targets, output, *, success=True):
        args = [sys.executable, "-B", str(SCRIPT), "convert", "--input", str(source),
                "--manifest", str(targets), "--output", str(output), "--timeout", "35"]
        p = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", timeout=50)
        if success:
            self.assertEqual(p.returncode, 0, p.stderr)
            return json.loads(p.stdout)
        self.assertNotEqual(p.returncode, 0)
        self.assertFalse(output.exists())
        return p.stderr

    def test_mixed_document_word_reopen_roundtrip_and_untouched_tex(self):
        from docx import Document

        with tempfile.TemporaryDirectory(dir=os.getenv("MATHTYPE_TEST_ROOT")) as d:
            base = Path(d)
            source, prior, output = (base / name for name in ("source.docx", "baseline.docx", "output.docx"))
            targets = base / "targets.json"
            doc = Document()
            doc.add_paragraph("MathType: existing, inline and display")
            doc.add_paragraph(f"Existing {BASE}; new {INLINE} and {INLINE_EXTRA} remain in the sentence.")
            doc.add_paragraph(DISPLAY)
            doc.add_paragraph(f"Explicitly unselected TeX stays literal: {TEX_ONLY}.")
            doc.save(source)
            original_file = digest(source)
            first = self.invoke(source, manifest(targets, [target("existing", 2, BASE)]), prior)
            self.assertEqual(first["read_back"], ["existing"])
            saved_prior = digest(prior)
            result = self.invoke(prior, manifest(targets, [target("inline", 2, INLINE),
                                 target("inline-extra", 2, INLINE_EXTRA),
                                 target("matrix", 3, DISPLAY, kind="display", number="(1)")]), output)
            self.assertEqual(result["read_back"], ["inline", "inline-extra", "matrix"])
            self.assertEqual(result["preserved_body_objects"], 1)
            self.assertEqual([result["converted"][i]["ordinal"] for i in ("inline", "inline-extra", "matrix")], [2, 3, 4])
            self.assertEqual(len(inventory(output)[MAIN]), 4)
            self.assertEqual(inventory(output)[MAIN][0].native_sha256, inventory(prior)[MAIN][0].native_sha256)
            self.assertIn(TEX_ONLY, Document(output).paragraphs[-1].text)
            self.assertIn("(1)", Document(output).paragraphs[2].text)
            self.assertEqual((digest(source), digest(prior)), (original_file, saved_prior))
            failure = self.invoke(prior, manifest(targets, [target("missing", 2, r"$not_present$")]),
                                  base / "invalid.docx", success=False)
            self.assertIn("missing: expected exactly one literal match", failure)


if __name__ == "__main__":
    unittest.main()
