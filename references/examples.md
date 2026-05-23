# Examples

These examples are generic and not tied to any specific document domain.

## Inline math

Use inline TeX for short expressions inside a sentence:

`The value of $x_t$ changes over time.`

## Display math

Use display TeX for standalone equations:

```
\[
y = a x + b
\]
```

## Mixed prose and math

Keep prose outside the delimiters:

`The coefficient $a$ controls the slope, while $b$ is the intercept.`

## Existing TeX

If the source already contains `\(...\)`, convert it to `$...$` unless the user asks for a different style.
