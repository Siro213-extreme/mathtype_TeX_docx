# Conversion Rules

Use these rules when preparing `.docx` content for MathType conversion.

## Inline math

Wrap inline expressions with `$...$`.

Example:

`The variable $x_t$ changes over time.`

## Display math

Write standalone equations with `\[` and `\]`.

Example:

```
\[
f(x)=a x+b
\]
```

## Mixed text

Keep prose outside the TeX delimiters and keep math spans as short as possible.

## Editing rule

If the source already uses `\(...\)`, convert it to `$...$` unless the user requests a different style.
