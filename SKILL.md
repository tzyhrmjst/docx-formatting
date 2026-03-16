---
name: docx-formatting
description: Normalize and restructure DOCX documents to a specified government-style layout (margins, header/footer, line spacing, fonts, heading levels, character spacing). Use when a .docx must be reformatted to a strict template, including automatic heading-level detection and reflow.
---

# Docx Formatting

## Overview

Apply the “recommended layout” spec for official documents, including page setup, fixed line spacing, font families by level, and structural re-ranking of headings.

## Workflow

### 1) Collect inputs
- Source `.docx` path(s)
- Output path (write a new file; do not overwrite unless user asks)
- **Single file** or **batch folder**
- Optional template `.docx` (for page setup) — if provided, apply its section settings

If any of these are missing, ask before proceeding.

### 2) Load the formatting spec
Read **references/format-spec.md** for the target layout and type hierarchy.

### 3) Detect structure
Determine paragraph roles in this order:
1. Explicit Word styles (Title / Heading 1 / Heading 2)
2. Numbering patterns (e.g., “一、”, “（一）”, “1.”)
3. Visual hints (centered/short line)

If detection is ambiguous, ask the user to confirm or provide a sample.

### 4) Apply formatting (scripted)
Use `scripts/format_docx.py` to apply:
- Page setup (margins + header/footer), optionally from template
- Line spacing (fixed)
- Fonts per level
- Character spacing (0.5 pt expanded)
- Reflow headings and body to match the spec

**Single file:**
```
python scripts/format_docx.py --input INPUT.docx --output OUTPUT.docx --template TEMPLATE.docx
```

**Batch folder:**
```
python scripts/format_docx.py --batch /path/to/folder --template TEMPLATE.docx
```

### 5) Save and report
- Save to the output path
- Report what was changed and any ambiguous cases

## Guardrails
- Do **not** edit OpenClaw config or system settings.
- Do **not** install fonts; use fonts already installed or ask the user to install them.
- If required fonts are missing, stop and request the fonts.

## References
- `references/format-spec.md` — official layout specification (margins, line spacing, fonts)
- `references/structure-heuristics.md` — heading detection heuristics and examples
