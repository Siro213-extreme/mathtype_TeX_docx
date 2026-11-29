# Examples

## Editable MathType (OLE)

> Deliver a Word note with an editable MathType formula, and add a numbered matrix.

Stage the inline formula `$x_t=\frac{a}{b}$` inside a sentence. Stage the matrix `\[A=\left[\begin{array}{cc}2&1\\1&3\end{array}\right]\]` on a standalone paragraph. Choose both spans in the [manifest](ole_workflow.md#manifest). Use `number: "(1)"` for a static right-hand display number. Verify the saved objects and render the result before delivery.

## Mixed document

> Add a MathType formula to paragraph 4. Leave the other equations unchanged.

Stage and list only the new target. Existing OLE, other literal TeX, and Word equations are outside scope. Even when the document mixes formats, never run the two-way toggle on the entire document.

## Literal TeX

> Keep the equations as TeX so I can convert them in MathType later.

Write `$a x+b$` inside prose or `\[y=a x+b\]` on its own paragraph. Do not invoke Word COM or the OLE conversion script. Report the formulas as literal TeX.

## Native Word equations

> Use Word's built-in equation editor.

Use the normal Word equation workflow. Do not switch to MathType or TeX as the delivered format.
