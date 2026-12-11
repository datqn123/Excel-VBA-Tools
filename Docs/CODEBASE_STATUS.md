# Codebase inventory

Baseline source: seven user-provided VBA Editor screenshots, 2026-12-11.

| Component | Procedures visible in screenshots | Status |
|---|---|---|
| ThisWorkbook | Workbook_Open, Workbook_AddinInstall, Workbook_AddinUninstall, Workbook_BeforeClose | Transcribed |
| Module1 | SetHotKey, NextHighlight, HighlightText, ClearHighlight, AddHighlight, ResetHighlight | Transcribed |
| modToolsMenu | ShowTools, CheckRow, PaintRows, CheckBorder | CheckRow reset verified; CheckBorder pending remote test |
| Sheet1 | Listed in project explorer | Code not shown |
| AutoSave | V2/V3 discussed | Source not supplied |
| Clipboard History | Previously proposed | Source not supplied |
| ADO/OpenXML | Previously discussed | Source not supplied |

## Behavior captured
- ShowTools builds a temporary QuickTools command bar with a Check Row - Missing Text button.
- CheckRow reads a single contiguous selection using Value2, limits it to one million cells, searches case-insensitively, batches row addresses, and now applies yellow conditional formatting using ROW_TAG (=731903=731903) to rows missing text. It clears its previous tagged rules on the same sheet before scanning.
- HighlightText searches worksheet values in blocks of approximately 50,000 cells, normalizes search strings with StrConv using LCID 1041, and adds tagged yellow conditional formatting in batches.
- NextHighlight identifies the tagged formatting rules, navigates in row-major order, wraps to the first result and restores the horizontal scroll position.
- CheckBorder scans a contiguous selection of at most 50,000 physical cells. Checks four direct outer border line styles, stopping and flagging at the first missing or mixed (Null) edge; ignores gridlines, diagonal borders, and conditional-format-only borders. Includes empty cells; evaluates fully selected merged areas once, and skips partially selected merges. Uses the shared AddHighlight batching helper with a distinct BORDER_TAG (=731904=731904) and vbRed. Clears prior border highlights on the same sheet.
- ResetHighlight removes conditional-format rules identified by HL_TAG, ROW_TAG and BORDER_TAG on the active worksheet. HighlightText still clears only HL_TAG, and NextHighlight still navigates only HL_TAG hits. Original direct cell fills are not modified by the new CheckRow. Previously overwritten direct fills from the old version cannot be recovered by this reset.
- ThisWorkbook registers shortcuts on open/install and releases them on uninstall/close.

## Verification
CheckBorder is committed, not yet applied or verified on the remote Excel computer. The shared AddHighlight helper retains the original defaults for text search. No performance benchmark is available; reading borders is per-cell Excel object model work, not bulk Value2 array processing.
The baseline source was visually transcribed, not exported from Excel. The user confirmed on 2026-12-11 that CheckRow reset works after correcting the ClearHighlight comparison to use the tag parameter. Module1 is assigned based on the standard-module names visible in the project tree and the remaining screenshot sequence. The document-module source is a code-pane snapshot rather than an importable replacement for Excel's built-in ThisWorkbook object.

ChatGPT has not compiled or run the project in Excel; full regression testing and performance benchmarks remain unverified. Actual project references, native export metadata, and unshown components remain unverified. The backslash integer-division operator shown as a yen glyph in the Japanese VBE is transcribed as ASCII backslash.
