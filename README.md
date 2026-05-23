# mathtype_TeX_docx

## 中文
这是一个面向 Codex 的技能仓库，用于在编辑 Word（.docx）文档时，按照 MathType 可识别的 TeX 形式书写公式。

### 作用
- 统一 Word 中公式的 TeX 写法
- 方便后续用 MathType 转换为正式公式
- 配合 `docx` skill 完成 Word 文档编辑

### 依赖
- 本仓库依赖 `docx` skill
- `mathtype_TeX_docx` 只负责公式 TeX 规范，不替代 `docx` skill

### 目录说明
- `SKILL.md`：技能主说明
- `agents/`：技能配置
- `references/`：公式写法规则与示例
- `assets/`：预留资源目录

### 使用说明
1. 在编辑 `.docx` 时，按本仓库的规则书写公式 TeX
2. 保持公式格式适合 MathType 转换
3. 如需生成或修改 Word 文档，结合 `docx` skill 使用

## English
This is a Codex skill repository for writing MathType-compatible TeX formulas inside Word (.docx) documents.

### Purpose
- Standardize TeX notation in Word formulas
- Make formulas ready for MathType conversion
- Work together with the `docx` skill for Word document editing

### Dependency
- This repository depends on the `docx` skill
- `mathtype_TeX_docx` only defines TeX formatting rules for formulas

### Structure
- `SKILL.md`: main skill instructions
- `agents/`: skill configuration
- `references/`: conversion rules and examples
- `assets/`: reserved asset folder

### Usage
1. When editing `.docx`, write formulas according to this repository's TeX rules
2. Keep formulas suitable for MathType conversion
3. Use together with the `docx` skill when creating or editing Word files
