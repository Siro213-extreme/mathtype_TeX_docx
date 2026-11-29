# MathType for Word · `mathtype_TeX_docx`

## 中文

这是一个面向 Codex 的 Word 公式技能。要求 MathType 时，默认交付可在桌面版 Word 中用 MathType 编辑的嵌入式公式；明确要求保留 TeX 时，交付待转换的文本。已有文档只处理指定公式，保留其他公式的原有格式。

- **MathType OLE**：`用 $mathtype_TeX_docx 把这两条公式写成可双击编辑的 MathType 对象。`
- **保留 TeX**：`用 $mathtype_TeX_docx 写入公式，保留 TeX 文本，我稍后手动转换。`

自动转换需要 Windows 桌面版 Word、MathType 桌面 Word 插件和 Python 3.10+。本机实测：64 位 Word 2024（`16.0.17932`）与 MathType 7.8。首版支持正文的行内公式和独立公式，可加静态右侧编号；不自动处理现有自动编号字段里的公式或交叉引用。仅需要 TeX 时不必运行 Word 自动化。

命令、公式清单和排障方式见 [OLE 工作流程](references/ole_workflow.md)。如需一直沿用旧版的默认纯 TeX 行为，使用 [v1.0.0](https://github.com/Siro213-extreme/mathtype_TeX_docx/releases/tag/v1.0.0)。

## English

This Codex skill produces editable MathType OLE equations in Word (`.docx`) when MathType is requested, or literal conversion-ready TeX when requested. For an existing document, it edits only the requested targets and preserves the format of other equations.

- **MathType OLE:** `Use $mathtype_TeX_docx to deliver these equations as editable MathType objects.`
- **Literal TeX:** `Use $mathtype_TeX_docx to leave the equations as TeX for manual conversion.`

OLE conversion requires Windows desktop Word, the MathType desktop Word add-in, and Python 3.10+. Tested with 64-bit Word 2024 (`16.0.17932`) and MathType 7.8. The runner supports inline and standalone equations in ordinary body paragraphs and optional static right-hand numbering. Conversion of an already numbered display field or cross-reference is out of scope. Literal TeX needs no Word automation.

See the [OLE workflow](references/ole_workflow.md) for commands, the target manifest and troubleshooting. Use [v1.0.0](https://github.com/Siro213-extreme/mathtype_TeX_docx/releases/tag/v1.0.0) to retain the original TeX-only default.

## Developer checks

```powershell
python -m pip install -r scripts/requirements.txt
python -m unittest discover -s tests -v

# Opt-in desktop regression test; requires configured Word and MathType.
python -m pip install python-docx
$env:MATHTYPE_WINDOWS_TESTS = '1'
python -m unittest discover -s tests -v
```

Before releasing, also review the rendered mixed-formula output and test editing an embedded formula in MathType, saving, and reopening the edited file in desktop Word. The automated read-back does not exercise the interactive editor save cycle.
