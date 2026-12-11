# Codebase inventory

Baseline source: seven user-provided VBA Editor screenshots, 2026-12-11.

| Component | Procedures visible in screenshots | Status |
|---|---|---|
| ThisWorkbook | Workbook_Open, Workbook_AddinInstall, Workbook_AddinUninstall, Workbook_BeforeClose | Transcribed |
| Module1 | SetHotKey, NextHighlight, HighlightText, ClearHighlight, AddHighlight, ResetHighlight | Transcribed |
| modToolsMenu | ShowTools, CheckRow | Transcribed |
| Sheet1 | Listed in project explorer | Code not shown |
| AutoSave | V2/V3 discussed | Source not supplied |
| Clipboard History | Previously proposed | Source not supplied |
| ADO/OpenXML | Previously discussed | Source not supplied |

## Behavior captured
- ShowTools builds a temporary QuickTools command bar with a Check Row - Missing Text button.
- CheckRow reads a single contiguous selection using Value2, limits it to one million cells, searches case-insensitively, batches row addresses, and applies direct yellow fill to rows missing text.
- HighlightText searches worksheet values in blocks of approximately 50,000 cells, normalizes search strings with StrConv using LCID 1041, and adds tagged yellow conditional formatting in batches.
- NextHighlight identifies the tagged formatting rules, navigates in row-major order, wraps to the first result and restores the horizontal scroll position.
- ResetHighlight removes only conditional-format rules identified by HL_TAG. It does not clear CheckRow's direct cell fill.
- ThisWorkbook registers shortcuts on open/install and releases them on uninstall/close.

## Verification
The source was visually transcribed, not exported from Excel. Logic has not intentionally been changed. Module1 is assigned based on the standard-module names visible in the project tree and the remaining screenshot sequence. The document-module source is a code-pane snapshot rather than an importable replacement for Excel's built-in ThisWorkbook object.

Not runtime-tested or compiled in Excel. Actual project references, native export metadata, and unshown components remain unverified. The backslash integer-division operator shown as a yen glyph in the Japanese VBE is transcribed as ASCII backslash.
