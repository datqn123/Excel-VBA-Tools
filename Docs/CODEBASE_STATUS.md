# Codebase inventory

Baseline source: seven user-provided VBA Editor screenshots, 2026-12-11.

| Component | Procedures visible in screenshots | Status |
|---|---|---|
| ThisWorkbook | Workbook_Open, Workbook_AddinInstall, Workbook_AddinUninstall, Workbook_BeforeClose | Transcribed |
| Module1 | SetHotKey, NextHighlight, HighlightText, ClearHighlight, AddHighlight, ResetHighlight | Transcribed |
| modToolsMenu | ShowTools, CheckRow, PaintRows, FilterByText, RestoreFilteredRows | CheckRow reset and active-column Filter by Text user-confirmed; description-block extension pending remote verification |
| Sheet1 | Listed in project explorer | Code not shown |
| AutoSave | V2/V3 discussed | Source not supplied |
| Clipboard History | Previously proposed | Source not supplied |
| ADO/OpenXML | Previously discussed | Source not supplied |

## Behavior captured
- ShowTools builds a temporary QuickTools command bar with a Check Row - Missing Text button.
- CheckRow reads a single contiguous selection using Value2, limits it to one million cells, searches case-insensitively, batches row addresses, and now applies yellow conditional formatting using ROW_TAG (=731903=731903) to rows missing text. It clears its previous tagged rules on the same sheet before scanning.
- HighlightText searches worksheet values in blocks of approximately 50,000 cells, normalizes search strings with StrConv using LCID 1041, and adds tagged yellow conditional formatting in batches.
- NextHighlight identifies the tagged formatting rules, navigates in row-major order, wraps to the first result and restores the horizontal scroll position.
- ResetHighlight removes conditional-format rules identified by HL_TAG and ROW_TAG on the active worksheet. HighlightText still clears only HL_TAG, and NextHighlight still navigates only HL_TAG hits. Original direct cell fills are not modified by the new CheckRow. Previously overwritten direct fills from the old version cannot be recovered by this reset.
- FilterByText uses a literal case-sensitive Value2 search in the column containing ActiveCell, spanning the active worksheet's UsedRange rows. No range selection is required; other columns cannot create a match. The immediately adjacent right-hand column supplies the description boundary. After reading the two columns, a backward pass marks each visible literal match and its preceding contiguous nonblank description rows in the in-memory search array. Blank includes empty/formula-empty/ordinary-space-only values; description errors count as nonblank. A blank at the matching row does not prevent the match from starting a block. Previously hidden rows are not unhidden or allowed to start a new block. At XFD the original row-only behavior remains. The existing inner column loop processes exactly one marked search column; the reported count includes visible description rows. A single non-hidden worksheet column is used solely to enumerate visible row areas. The existing 2-50,000-row and 1,000,000-cell guards remain; with one column the row limit is the effective limit. Batches consecutive nonmatching rows into short addresses and hides only previously visible nonmatches if at least one visible match exists. No automatic header exemption; rows outside UsedRange remain untouched. Formatted but empty cells may inflate UsedRange. Each batch is retained as a Range in a session-only collection. RestoreFilteredRows restores only tracked batches on the requested sheet. Prior tool rows on that sheet are restored before a new scan. Existing filters and originally hidden rows are not deliberately changed; do not sort, apply other filters, or change manual row hiding while active. Reset before saving/closing or VBA reset; saved hidden state and lost tracking require manual recovery. Protected sheets rejected. Vertically merged cells are evaluated by raw stored values, not as a single group.
- ThisWorkbook registers shortcuts on open/install and releases them on uninstall/close.

## Verification
User reported the active-column Filter by Text version worked on 2026-12-14. The backward description-block extension is committed but has not been compiled, benchmarked, or tested in remote Excel. Its Ctrl+Alt+R restoration call precedes the existing highlight cleanup.

The baseline source was visually transcribed, not exported from Excel. The user confirmed on 2026-12-11 that CheckRow reset works after correcting the ClearHighlight comparison to use the tag parameter. Module1 is assigned based on the standard-module names visible in the project tree and the remaining screenshot sequence. The document-module source is a code-pane snapshot rather than an importable replacement for Excel's built-in ThisWorkbook object.

ChatGPT has not compiled or run the project in Excel; full regression testing and performance benchmarks remain unverified. Actual project references, native export metadata, and unshown components remain unverified. The backslash integer-division operator shown as a yen glyph in the Japanese VBE is transcribed as ASCII backslash.
