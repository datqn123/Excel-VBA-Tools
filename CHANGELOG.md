# Change log

## 2026-12-15 — Quick Navigator Compact
- User showed the original Navigator successfully listing two Japanese values; remaining runtime checks are not confirmed.
- Display value and cell address only; keep four hidden metadata columns and all navigation logic unchanged. Similar entries from different sheets/files may be visually ambiguous.
- Document smaller form/list/button dimensions and larger Japanese-compatible font with column widths sized to avoid the horizontal scrollbar. Designer changes must be applied manually; compact layout not yet verified in Excel.

## 2026-12-15 — Quick Navigator V1
- Add a floating modeless frmNav with a single six-column ListBox (two visible, four hidden), Clear All, click-to-jump, Delete, and hide-on-X behavior. Store session-only location and value preview; duplicate refresh, newest-first, cap 50 per sheet/500 overall. Display all saved locations with workbook/sheet labels instead of tracking worksheet selection continuously.
- Add modNavigator: Ctrl+Alt+Z save, Ctrl+Alt+X toggle, menu 3 toggle; release the new keys and unload the form on add-in close/uninstall. Existing tools and hotkeys preserved.
- Resolve bookmarks only in already-open workbooks; preserve horizontal scroll on same-sheet jumps and restore saved scroll across sheets. Hidden targets report a message. No clipboard interception, background scans, file persistence, or worksheet edits. Static addresses may become stale.
- Add manual form setup and acceptance checklist. Code-pane snapshot only, no .frm/.frx export or compiled add-in; remote verification pending.

## 2026-12-14 — Follow the active cell after filter and reset
- Capture the target cell and horizontal scroll position before hiding rows; capture the current active cell and scroll position before Ctrl+Alt+R restores rows.
- On normal completion, use the shared FollowCell helper (Application.Goto with Scroll=True, then restore ScrollColumn). Off-sheet calls and hidden target rows skip navigation; errors during navigation do not roll back filter state.
- Existing block filtering, highlights, reset and hotkeys are unchanged. The cell is reselected rather than preserving a multi-cell selection; freeze/split panes may constrain scrolling. Remote Excel verification pending.

## 2026-12-14 — Silent filter completion
- Remove the visible-rows-kept result MsgBox from ApplyTextFilter. Successful and zero-match completion no longer require dismissing a popup; preserve validation and error messages.
- Keep filtering, highlighting, reset behavior, menu and internal match count unchanged. Remote verification pending.

## 2026-12-14 — Numeric menu accelerators
- Prefix the two existing QuickTools captions with &1 and &2 for keyboard menu access. Intended workflow: Ctrl+Alt+M, release modifiers, press 1 for CheckRow or 2 for FilterByText. No new global bindings or algorithm changes. Actual accelerator behavior in remote Excel pending verification.

## 2026-12-14 — Filter directly using the active cell value
- User confirmed the filter cross-highlight works in remote Excel (6545233).
- Replace only FilterByText with direct ActiveCell.Value2 capture and call ApplyTextFilter. Skip errors and empty/ordinary-space-only values, preserving any current filter on such input. Use the full untrimmed string value for the existing case-sensitive substring match.
- Retain the verified block and cross-highlight worker, reset, menu, result message and legacy form/lifecycle code. No new hotkeys or form edits required.
- Direct-cell invocation committed; remote compile/runtime verification pending.

## 2026-12-14 — Filter cross-highlight
- Add temporary yellow conditional formatting to the filter column over the used row span and horizontally from column A through the target column on each actual visible matching row. No horizontal highlight for description-only rows. Preserve the verified block-selection algorithm.
- Batch horizontal addresses before marking the in-memory array; reuse PaintRows with an optional FILTER_TAG. Existing ROW_TAG default is unchanged.
- Clear FILTER_TAG inside RestoreFilteredRows before any early exit; Ctrl+Alt+R, re-filtering, and error rollback remove the temporary rules. No-match runs leave no filter highlight. Preserve direct fills and unrelated CF rules.
- Restrict vertical formatting to the used row span rather than all 1,048,576 rows to limit formatting overhead. Remote Excel verification pending.

## 2026-12-14 — Change Quick Fill hotkeys to A/S/D/F
- Replace the numeric bindings with Ctrl+Alt+A (yellow), S (red), D (green), F (orange), in the original color order as requested.
- Update ClearFillKeys to release the new shortcuts; no change to the fill worker or other tools. If the previous numeric bindings were registered, run the old ClearFillKeys before editing or restart Excel after migration.
- Remote verification pending.

## 2026-12-14 — Quick Fill color shortcuts
- User confirmed the preceding popup focus/dismissal fix works in remote Excel (6393f63).
- Register Ctrl+Alt+1/2/3/4 for yellow, red, green and orange direct solid fills. One shared QuickFill helper applies formatting per selected area without cell-by-cell loops; no popup or background processing.
- Preserve all existing shortcuts, filter and highlight code. Ctrl+Alt+R does not remove intentional direct fills. VBA execution can clear Undo history, and existing conditional formatting may visually override a direct fill.
- Release the four new shortcut bindings on uninstall/close via ClearFillKeys.
- New Quick Fill feature committed; compile, remote testing and performance benchmarks pending.

## 2026-12-14 — Focus and dismiss the modeless filter dialog
- User reported the textbox did not receive initial focus and the popup did not close after filtering. Call txtKey.SetFocus after the modeless Show; document designer tab order and enabled controls.
- Explicitly hide the form before the existing Unload Me and ApplyTextFilter calls. Nonempty input closes before processing; empty input leaves the form open.
- Filter worker and captured target unchanged. Remote acceptance tests pending.

## 2026-12-14 — Modeless filter input
- Replace the modal Filter by Text InputBox with a compact modeless UserForm (frmFilter). Capture ActiveCell when opening; copy from other cells/sheets without retargeting the filter. Submit via cmdFilter_Click; the worker uses the captured Range.
- Preserve the user-confirmed block algorithm and Ctrl+Alt+R restoration. Close/uninstall unloads the form. No Windows APIs or clipboard libraries.
- Add form code-pane source and manual designer instructions; no native .frm/.frx export is supplied. Create the form before compiling the module changes.
- Remote compilation and copy/paste/target-capture acceptance tests pending.

## 2026-12-14 — Confirm block filtering
- User reported the whole-row blank boundary version (653543f) works in remote Excel.
- Record this version as the user-confirmed baseline for further changes. Documentation only; no VBA changes. Full regression, reset-specific testing for this version, and performance benchmarks remain undocumented.

## 2026-12-14 — Use completely empty rows as block boundaries
- User reported the adjacent-description-column rule still did not show the correct block. Replace it with a backward scan from each visible matching row to the nearest completely empty worksheet row, exclusive; keep through the match inclusive, never extend below it.
- Check Application.CountA on the entire physical row only while a block is active. A row containing a formula returning an empty string, whitespace, error, or any other stored value is nonblank; formatting alone is ignored. Other columns affect the boundary but cannot create a match. No empty boundary means extend to the first scanned row.
- Remove the adjacent description array; retain the single active-column Value2 array, existing range guards, row batching, no-match safeguard, and Ctrl+Alt+R restoration. Previously hidden rows stay hidden.
- New behavior committed; Excel runtime and performance unverified.

## 2026-12-14 — Keep descriptions above matching rows
- User confirmed the active-column filter worked and requested keeping descriptions above or beside the matching symbol, stopping at a blank row in the description column.
- Read the adjacent right-hand column in bulk and make a single bottom-up pass through the two arrays. Mark contiguous nonblank preceding description rows for each visible match in the in-memory search array; no cell values are written.
- Stop at a blank description value (including formula-empty and ordinary-space-only strings); a blank on the symbol row itself still permits the block above. Description errors are nonblank. Other columns are not checked for blankness. At the last column keep row-only matching.
- Preserve previously hidden rows, the no-visible-match safeguard, and Ctrl+Alt+R tracking. Report the number of visible rows kept, including descriptions.
- New extension committed; remote compile, runtime verification, and performance benchmark pending.

## 2026-12-11 — Filter by Text uses the active cell's column
- User clarified that only the column currently pointed to should be searched. Replaced the source range with Intersect(ws.UsedRange.EntireRow, ws.Columns(ActiveCell.Column)). Other columns are ignored; no fixed column or range selection is needed.
- One VBA line changed. Existing row batching, matching rules, range guards, and Ctrl+Alt+R restoration are retained. Read array contains only one column, reducing memory and search work on wide worksheets.
- User reported the previous version searched all columns; corrected version is committed and awaits remote verification. Restore hidden rows before editing VBA.

## 2026-12-11 — Filter by Text across the active worksheet
- Removed the single-column selection requirement. Reads the active sheet's UsedRange and keeps a row when any cell value contains the literal search text, stopping the row scan at the first match.
- Enumerates visible rows using one non-hidden worksheet column, avoiding duplicate row processing when data columns are hidden. All UsedRange columns are searched, including hidden columns.
- Retained row limit of 50,000 and added a 1,000,000-cell guard for bulk reads; formatted empty cells may inflate UsedRange. Rows outside UsedRange remain unchanged, and headers are not automatically exempt.
- Existing menu, Ctrl+Alt+R restore, tracking, and zero-match safeguards unchanged. Remote verification pending.

## 2026-12-11 — Add Filter by Text
- Added Filter by Text menu action, a literal case-sensitive search of one contiguous column range, hiding visible nonmatching rows only when there is at least one visible match.
- Bulk Value2, visible-area snapshot, consecutive row runs, address batching, and session-only per-worksheet restoration through Ctrl+Alt+R. Re-running restores earlier tool hides on the sheet first. No changes to AutoFilter criteria or existing highlights.
- Whole-column selections restricted to UsedRange; accepts 2-50,000 rows and rejects protected sheets. Includes blanks as nonmatches and searches raw cell values, not displayed formatting; vertically merged cells are not grouped.
- Reset before saving/closing/VBA reset and avoid sorting or changing other filters/row visibility while tool active. No persistent tracking is written to workbooks.
- Status: committed; remote compilation, runtime verification and performance benchmark pending.

## 2026-12-11 — Remove Check Border
- Removed CheckBorder menu item, procedure, tag and reset registration at user request.
- Restored Module1 and modToolsMenu exactly to commit 657de8c, preserving the user-confirmed CheckRow reset and existing text search.
- Restored active feature documentation; retained the historical Check Border entries and commits for reference.
- If CheckBorder was applied on the remote computer, clear its tagged red highlights before removing the code. Remote rollback is not yet confirmed.

## 2026-12-11 — Flag any missing border
- CheckBorder now highlights cells missing at least one of four outer borders, rather than only cells missing all four. Mixed edge styles are flagged conservatively for inspection.
- Exit the edge loop at the first missing or mixed edge and change the final condition accordingly; update the count message to Missing border.
- Existing range limit, merge handling, batching, and reset behavior unchanged. Remote verification pending.

## 2026-12-11 — Add Check Border tool
- Added CheckBorder to Ctrl+Alt+M. Highlights cells whose four direct outer edges have no border in red, including empty cells; gridlines and diagonal/conditional-format-only borders are excluded from detection. Fully selected merged areas are checked once, partial merges skipped.
- Reuses AddHighlight with optional tag and color; text search defaults unchanged. Batches up to 256 results and caps the selected range at 50,000 physical cells to limit work on a weak PC.
- Added BORDER_TAG and Ctrl+Alt+R cleanup; rerunning CheckBorder clears previous border results only.
- Status: committed; remote compile, runtime verification and performance benchmark pending.

## 2026-12-11 — Restore original fills after CheckRow
- Replaced the two direct yellow-fill operations with a PaintRows conditional-formatting helper.
- Added a distinct ROW_TAG, generalized ClearHighlight, and extended ResetHighlight to remove both tags.
- Clear previous row highlights before running CheckRow again, leaving text-search highlights and navigation independent.
- Preserved scan logic, shortcut bindings, selection limit, and existing address batching.
- Old direct-fill changes cannot be reconstructed by the new reset. Conditional formatting can add overhead for heavily fragmented results; benchmark not performed.
- Status: user confirmed CheckRow reset works on 2026-12-11, after changing the comparison in ClearHighlight from HL_TAG to tag (already correct in commit 84e249b). Full regression testing remains undocumented.

## 2026-12-11 — Screenshot baseline
- Transcribed ThisWorkbook, Module1, and modToolsMenu from seven VBA Editor screenshots (12 visible procedures).
- Preserved original visible logic; no feature changes or fixes.
- Corrected shortcut inventory to Q/W/R/M with Ctrl+Alt.
- Recorded screenshot provenance, unshown components, and verification limits.
- Not yet compiled or runtime-tested by ChatGPT.

## 2026-12-10 — Initial documentation
- Created historical codebase inventory from earlier conversations.
- Documented proposed tools and shortcut mappings.
- No production VBA source was uploaded at that time.
