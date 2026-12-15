# Excel VBA Tools

Source snapshot and documentation for the `Tools.xlam` Excel VBA add-in.

## Baseline: 2026-12-11

Three modules were transcribed from seven screenshots of the VBA Editor. The visible procedure bodies are preserved without intentional logic changes. Formatting and standard ASCII VBA punctuation are normalized where necessary. These are code-pane snapshots, not native VBE exports; VBA module attributes, project references and unshown components are not captured. No Excel compilation or runtime test was performed by ChatGPT.

| Source | Purpose |
|---|---|
| [ThisWorkbook.cls](VBA/ThisWorkbook.cls) | Add-in lifecycle and shortcut cleanup |
| [Module1.bas](VBA/Module1.bas) | Search highlighting, navigation, reset and shortcut setup |
| [modToolsMenu.bas](VBA/modToolsMenu.bas) | Tools popup, missing-text row checker, and literal-text row filter |
| [frmFilter.code.txt](VBA/frmFilter.code.txt) | Retained legacy modeless filter UserForm code pane; no longer opened by Filter by Text. See [setup guide](Docs/FILTER_FORM_SETUP.md). |
| [modNavigator.bas](VBA/modNavigator.bas) | Quick Navigator shortcuts, save, toggle and cleanup |
| [frmNav.code.txt](VBA/frmNav.code.txt) | Modeless bookmark form code; see [manual setup](Docs/NAVIGATOR_SETUP.md) |

## Current change (2026-12-11)

CheckRow now applies tagged conditional formatting instead of overwriting cell fills. Ctrl+Alt+R removes both search and CheckRow highlights, revealing original formatting. CheckRow clears its previous row highlights before a new scan; search navigation remains limited to search hits. User confirmed the CheckRow reset works on the remote Excel computer on 2026-12-11. Other regression tests and performance benchmarks are not documented.

## Filter by Text (2026-12-11)

Select a cell containing the desired text or symbol and invoke Ctrl+Alt+M -> Filter by Text. The launcher reads ActiveCell.Value2 once and passes its full string value and Range to ApplyTextFilter, with no input popup. Errors, empty cells, formula-empty values and ordinary-space-only strings are ignored without changing the existing filter. Matching remains case-sensitive substring matching; surrounding spaces in nonblank input are preserved. A multi-cell selection uses only ActiveCell. The worker completes without a result-count popup, including when zero rows match. Validation and error messages remain. The old UserForm code and close/uninstall cleanup are retained for compatibility with the existing add-in, but the menu no longer opens the form. The user confirmed the previous popup focus/dismissal fix worked on 2026-12-14 (6393f63). Direct-cell invocation awaits remote verification. Clicking D10, for example, searches column D using the value of D10. Other columns are ignored; no range selection or fixed column is required. For every previously visible matching row, keep the block from immediately below the nearest completely empty worksheet row above through the matching row, inclusive. No expansion below the match. A blank boundary is defined by CountA of the whole physical row equaling zero: formatting alone does not count, but constants, errors, spaces, and formulas (even returning an empty string) do. All columns, including hidden ones, affect the boundary, but only the active column can create a match. If no empty row is found above, the block extends to the start of the scanned UsedRange row span. Previously hidden rows are not unhidden, and a pre-hidden match does not start a block. CountA is evaluated only while walking an active block, and the single-column match array is marked in memory rather than written back. The count includes all visible rows kept. Matches use Value2 and case-sensitive InStr, not wildcard matching. No header is automatically exempt. Only UsedRange rows are considered; rows outside it are untouched. UsedRange may include cells formatted but containing no data. Limit: 2-50,000 rows and 1,000,000 cells; protected sheets are rejected. Only previously visible nonmatching rows are hidden; zero visible matches leaves the sheet unfiltered by this tool after restoring any earlier tool filter. Ctrl+Alt+R restores rows hidden by this tool on the active sheet and also clears existing tool highlights. Re-running the tool first restores its previous rows on that sheet. Existing manually hidden/filtered rows are left alone provided other filters/hiding/sorting are not changed while the tool is active. Tracking is in memory only; reset before saving or closing, and do not reset the VBA project while filtered. A saved hidden state cannot be recovered selectively after tracking is lost. User reported the active-column filter worked on 2026-12-14, but the adjacent-column description extension did not produce the desired result. On 2026-12-14, the user confirmed the full-row blank boundary replacement worked on the remote Excel computer (commit 653543f). This confirms the requested block-filter behavior, not a full regression test or performance benchmark.

## Filter cross-highlight (2026-12-14)

On a successful Filter by Text run, yellow conditional formatting marks the target column over its UsedRange row span and, for each actual visible matching cell, that row from column A through the target column inclusive. Description-only rows in retained blocks are not highlighted horizontally. Blank rows outside the used row span are not formatted, to avoid adding whole-column formatting overhead. Actual matches are collected before the in-memory block expansion rewrites the search array. Horizontal addresses are batched using the existing PaintRows helper; the column uses one rule. FILTER_TAG (=731905=731905) is separate from search and CheckRow tags. RestoreFilteredRows clears the filter tag on the original sheet even if no rows were hidden; re-filtering, Ctrl+Alt+R and error cleanup remove it. The original direct fills (including Quick Fill) and existing conditional-format rules are not deleted. Tagged first-priority yellow rules can temporarily obscure other formatting. No-match runs leave no filter highlight. Reset before saving or closing. The user confirmed cross-highlight worked in remote Excel on 2026-12-14 (6545233); comprehensive regression and performance tests remain undocumented.

## Follow the active cell after filter/reset (2026-12-14)

Filter by Text retains its target Range and captures the current horizontal scroll position before changing row visibility. Ctrl+Alt+R captures the active cell and horizontal scroll position at the time of reset (not the original filter cell). After each normal completion, FollowCell uses Application.Goto with Scroll=True to bring the saved cell into view, then restores ScrollColumn. The cell is selected again; an earlier multi-cell selection is not preserved. Off-sheet legacy calls and hidden target rows skip navigation. Frozen/split panes may limit the exact scroll position. Navigation errors are ignored so they do not roll back filtering. No timer, additional scans, or changes to the row-hiding or highlight logic. Remote verification pending.

## Quick Fill (2026-12-14)

Select cells and press Ctrl+Alt+A (yellow, #FFFF00), S (red, #FF0000), D (green, #00B050), or F (orange, #FFA500). If the former number-key shortcuts were registered, run the old ClearFillKeys before editing or restart Excel after migration. The VBA macro sets solid direct fill on each selected area, overwriting its existing direct fill. It does not change cell values or borders; existing conditional formatting may obscure the new fill. Hidden rows/cells included in the selection are also affected. Ctrl+Alt+R removes tool highlights, not Quick Fill colors. The change is saved with the workbook; VBA edits may clear Excel's Undo history. Run SetHotKey once after editing or reopen the add-in. New bindings are released on add-in uninstall/close. No background loop, per-cell scan, or additional form; large selections can still take time and add formatting overhead. New shortcuts are application-wide and can override other bindings. Committed; remote verification pending.

## Quick Navigator (2026-12-15)

Save the active cell's location and up to 150 characters of its Value2 with Ctrl+Alt+Z. Ctrl+Alt+X or Ctrl+Alt+M then 3 toggles a floating modeless list; click an entry to jump to the stored cell in its already-open workbook, Delete with list focus removes the selected entry, and Clear All clears every bookmark. Bookmarks are distinct by workbook FullName, sheet name and A1 address; newest first, refresh duplicates, cap 50 per sheet and 500 overall. The compact panel displays value preview and A1 address only (workbook/sheet identifiers are retained in hidden columns). All sheets' entries share the list without continuous selection tracking; duplicate-looking entries from different sheets/files may be visually ambiguous. The same-sheet jump retains current horizontal scroll; a different-sheet jump restores the saved position. Does not unhide targets or open files. Closing the form with X hides it, while unloading the add-in/VBA reset/Excel exit discards the session list. Addresses can become stale after structural edits or renames; closed-file entries stay until removed. No workbook writes, clipboard interception, timer, or new worksheet scans. Create frmNav manually as described in [Navigator setup](Docs/NAVIGATOR_SETUP.md); no form binary is supplied. The user showed two Japanese bookmarks successfully listed in the original form. Compact layout and remaining acceptance tests await remote verification.

## Shortcuts
- Ctrl+Alt+Q: highlight text
- Ctrl+Alt+W: next highlighted cell
- Ctrl+Alt+R: reset search/CheckRow/filter highlights and restore Filter by Text rows on the active worksheet
- Ctrl+Alt+M: show tools menu
- Ctrl+Alt+A/S/D/F: direct yellow/red/green/orange fill
- Ctrl+Alt+Z: save a Quick Navigator bookmark
- Ctrl+Alt+X: toggle Quick Navigator

See [shortcut registry](Docs/SHORTCUTS.md), [codebase status](Docs/CODEBASE_STATUS.md), [sync workflow](Docs/SYNC_WORKFLOW.md) and [change log](CHANGELOG.md).

AutoSave, Clipboard History, and ADO/OpenXML experiments are not included in the captured source.

Only upload company code to a personal repository when permitted. Remove credentials, customer data and sensitive paths before syncing.

QuickTools menu keyboard access: press Ctrl+Alt+M, release modifiers, then 1 for Check Row, 2 for Filter by Text, or 3 for Quick Navigator. Captions use ampersand access keys; actual numeric accelerator behavior is pending remote verification. Mouse selection remains available.
