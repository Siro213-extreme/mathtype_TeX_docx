# Word desktop OLE workflow

## Environment

- Windows desktop Word and the MathType desktop Word add-in. Tested on 64-bit Word 2024 (`16.0.17932`) with MathType `7.8`.
- Python 3.10+ with `scripts/requirements.txt`. Install dependencies only with permission, in an environment the user has authorized. The offline verifier needs only `olefile`.
- Use a trusted local `.docx`, not a macro-enabled document, a downloaded file still marked as coming from the internet, or a protected/revision-marked document. Do not change Word Trust Center settings, the registry, or installation paths to pass preflight.

## Commands

From the skill folder, using your Python environment:

```powershell
python scripts/convert_mathtype.py preflight
python scripts/convert_mathtype.py convert --input draft.docx --manifest targets.json --output final.docx
python scripts/verify_mathtype.py final.docx --expect 3
```

Use a new output filename. The converter works on a staged copy and publishes only after the output passes checks. It checks that non-target MathType `Equation Native` data and existing Word field codes survive, validates the embedded `Equation.DSMT4` and preview, then reopens the saved candidate and reads each target back with MathType on an unsaved copy. `--expect` counts all supported MathType objects in the saved package, including preserved ones, not just targets. Review an actual Word render: text round-trip and preview presence do not confirm that a complex formula looks correct.

## Manifest

Identify each intended span in the **staged input**, using a 1-based Word body paragraph number (including blank paragraphs), a unique ID, and the exact literal TeX with delimiters. Use JSON escaping for backslashes. Example:

```json
{
  "version": 1,
  "targets": [
    {"id":"ratio", "paragraph":2, "kind":"inline", "tex":"$\\eta=\\frac{P_{out}}{P_{in}}$"},
    {"id":"matrix", "paragraph":4, "kind":"display", "tex":"\\[A=\\left[\\begin{array}{cc}2&1\\\\1&3\\end{array}\\right]\\]", "number":"(1)"}
  ]
}
```

- Inline math uses `$...$` inside prose. Display math uses `\[...\]` in its own paragraph. The source span must be unique in its paragraph, without line breaks, and at most 255 UTF-16 units. Distinct targets may share an inline paragraph.
- The optional `number` adds a static right-aligned label to a standalone display formula. It does not create or renumber Word fields or cross-references. A display paragraph that already contains a number or a field is not a conversion target for this version.
- Conversion targets are ordinary body paragraphs. Tables, headers/footers, text boxes and other stories are not targets; automatic conversion of existing Word-native equations is not part of this runner. To replace an existing OLE formula, first stage the requested replacement as TeX in a document copy with a deliberate Word edit limited to that object; do not pass an OLE object to the converter as if it were text.
- For explicit TeX delivery, use [TeX rules](conversion_rules.md) without running these commands.

## Failure handling

- A failing preflight indicates that the normal plug-in command did not run successfully in this Word session. If ordinary Word commands also fail with VBA error 53 (`MathPage.WLL`), check the MathType add-in and its matching library with the user. Do not call private `SetMTTeXData`, bypass plug-in initialization, or reinstall anything automatically.
- The worker has a bounded timeout. If it is blocked by a Word dialog, the caller reports failure without publishing an output. If the dialog remains, dismiss it in Word before retrying; do not terminate unrelated Word sessions.
- For an unrecognized span, unexpected change, or failed round-trip, resolve the reported target or scope issue before retrying. Never call a substitute format a successful MathType delivery.
