---
name: mathtype_TeX_docx
description: "Use this skill when editing or creating .docx files that should contain MathType-ready TeX for later conversion. Use it for Word documents where formulas must remain as TeX text, especially inline $...$ and display \\[...\\] forms, and when the user wants Codex to write or preserve equations in a format that MathType can convert directly. This skill depends on the docx skill for all Word file creation, editing, inspection, and packaging."
---

# MathType TeX DOCX

## Scope

Use this skill only for Word documents that need TeX-formatted formulas intended for MathType conversion.

Always use the `docx` skill first for any .docx read, edit, or create task. This skill only controls how mathematical content is written inside the document.

See `references/conversion_rules.md` for the core TeX conversion rules and `references/examples.md` for generic patterns.

## Core workflow

1. Read the document structure with `docx`.
2. Keep formulas as TeX text inside the .docx, not as native Word equations unless the user explicitly asks for that.
3. Write inline formulas as `$...$`.
4. Write display formulas as `\[...\]`.
5. Preserve surrounding prose, numbering, and paragraph style from the source document.
6. Keep formula explanations immediately after the formula block when the document already uses that pattern.

## Writing rules

- Use plain TeX syntax that MathType can recognize.
- Do not wrap inline formulas in `\(...\)` by default.
- Do not add extra delimiters around an already complete TeX expression.
- Keep display formulas on their own lines.
- Keep variable explanations as normal prose, not as part of the formula itself.
- Do not rewrite formulas into prose if the user wants TeX preserved.

## Preferred TeX forms

- Inline: `$...$`
- Display: `\[...]`

## When editing existing documents

- Replace any inline `\(...\)` with `$...$` unless the user requests a different convention.
- Keep display equations as `\[` and `\]`.
- Avoid introducing extra blank paragraphs around formulas unless the document style already uses them.
- Preserve fonts, spacing, and section order from the existing Word file.

## Conversion hints

- If a formula is meant to be converted by MathType, keep it as literal TeX text in the Word document.
- If a paragraph mixes prose and math, isolate only the mathematical spans with TeX delimiters.
- Do not convert TeX into image, MathML, or native equation objects unless the user explicitly asks for that.

## When to be strict

Use the most constrained approach when:

- the user wants a Word document prepared for MathType conversion;
- the document already contains many formulas;
- the document is a patent disclosure, paper draft, or technical report where formula consistency matters.

If the user asks for native Word equations instead of TeX, follow that request explicitly and do not preserve TeX by default.
