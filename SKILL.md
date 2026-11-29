---
name: mathtype_TeX_docx
description: "Create or edit Word (.docx) formulas as editable MathType OLE objects, preserve existing MathType objects, or keep MathType-ready TeX text when requested. Use for MathType requirements, not generic Word equation requests."
---

# MathType for Word

## Select the deliverable

- **MathType OLE**: default when the user asks for MathType equations or directly invokes this skill for a new Word document without specifying a format. Deliver embedded, editable `Equation.DSMT4` objects.
- **TeX text**: when the user asks to keep TeX or convert it later. Use `$...$` for inline math and `\[...\]` for standalone math; see [TeX rules](references/conversion_rules.md).
- **Existing documents**: follow the explicit request first. Otherwise retain the format at the edited location and preserve all out-of-scope formulas. Do not normalize the entire document.
- **Native Word equations**: use the Word workflow for explicit OMML requests; do not convert them to MathType.

Use the available Word document workflow (such as the `docx` skill) for composition, styles, surrounding edits, and visual review.

## MathType OLE workflow

1. Read [OLE workflow](references/ole_workflow.md) for the environment, commands, manifest and troubleshooting. Run the desktop preflight before assuming you can produce OLE.
2. Stage MathType-compatible TeX only at the locations the user wants converted and make the manifest. Preserve the original file and include every target. Keep numbering and explanations outside the TeX.
3. Run `scripts/convert_mathtype.py`. It uses the initialized MathType `MTCommand_TeXToggle` command on the exact TeX spans. Do not select the whole document for the two-way toggle or call private plug-in functions.
4. Deliver only after the script reports each intended target as converted and read back from the saved file. Review the rendered content, baseline, sizing and numbering, especially matrices and multi-line equations. Word-native math, pictures and literal TeX do not satisfy an OLE request.

If OLE conversion is blocked, report the specific missing capability or failed target. Offer to continue on a supported desktop or deliver TeX only with the user's agreement. See [examples](references/examples.md) for mode selection.
