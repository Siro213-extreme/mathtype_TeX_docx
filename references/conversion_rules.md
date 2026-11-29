# Conversion Rules

Use these rules for the TeX staging input of the OLE workflow or when the user explicitly requests literal, conversion-ready TeX as the final output.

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

Use `$...$` when preparing a targeted inline span for the OLE converter. In TeX text mode, preserve the existing delimiters unless the user asks for normalization. Leave all out-of-scope text and formulas alone.
