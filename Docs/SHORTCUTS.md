# VBA shortcut registry

Source: `SetHotKey` and `ThisWorkbook` screenshots, 2026-12-11. These bindings are present in the captured source; runtime registration has not been independently tested.

| Shortcut | OnKey | Procedure | Module |
|---|---|---|---|
| Ctrl+Alt+Q | ^%q | HighlightText | Module1 |
| Ctrl+Alt+W | ^%w | NextHighlight | Module1 |
| Ctrl+Alt+R | ^%r | ResetHighlight | Module1 |
| Ctrl+Alt+M | ^%m | ShowTools | modToolsMenu |
| Ctrl+Alt+A | ^%a | FillYellow | Module1 |
| Ctrl+Alt+S | ^%s | FillRed | Module1 |
| Ctrl+Alt+D | ^%d | FillGreen | Module1 |
| Ctrl+Alt+F | ^%f | FillOrange | Module1 |
| Ctrl+Alt+Z | ^%z | NavSave | modNavigator |
| Ctrl+Alt+X | ^%x | NavToggle | modNavigator |

CheckRow and Filter by Text are available from Ctrl+Alt+M (ShowTools). Filter by Text now takes the full Value2 of ActiveCell and immediately searches its column across the UsedRange row span, with no input popup. Empty/error/ordinary-space-only values are ignored; the result-count popup is suppressed. Validation and error messages remain. The legacy frmFilter is retained but is no longer opened by the menu. Direct-cell invocation awaits remote verification; the previous popup focus/dismissal fix was user-confirmed on 2026-12-14. It keeps each visible matching row and preceding rows up to but excluding the nearest completely empty physical worksheet row (CountA = 0). Only the active column is searched for the symbol. Ctrl+Alt+R calls RestoreFilteredRows on the active worksheet, which now also clears the independent yellow filter cross-highlight. Re-filtering also removes prior filter highlights. Filter completion and Ctrl+Alt+R bring their respective saved active cells into view while restoring the prior horizontal scroll position (remote verification pending). User confirmed the active-column filter worked; the whole-row blank block extension was user-confirmed on 2026-12-14 (reset-specific testing for this version is not documented); reset before saving/closing because its hidden-row tracking exists only in VBA memory.

After the 2026-12-11 formatting fix, Ctrl+Alt+R is intended to remove both CheckRow and text-search highlights on the active sheet. Ctrl+Alt+W still navigates text-search hits only. New CheckRow runs clear previous CheckRow highlights without deleting text-search highlights. User confirmed the CheckRow reset works on 2026-12-11; other shortcut regression tests have not been independently verified.

All ten shortcut bindings are released by Workbook_AddinUninstall and Workbook_BeforeClose (ClearFillKeys releases the four Quick Fill bindings and ClearNavKeys releases the two Navigator bindings and unloads frmNav). The four color shortcuts use A/S/D/F and await remote testing. If the former numeric bindings were activated, run the old ClearFillKeys before migration or restart Excel afterward to clear the previous bindings. They set direct solid fill in all selected areas and are not reversed by Ctrl+Alt+R.

QuickTools menu keyboard access: press Ctrl+Alt+M, release modifiers, then 1 for Check Row, 2 for Filter by Text, or 3 for Quick Navigator. Captions use ampersand access keys; actual numeric accelerator behavior is pending remote verification. Mouse selection remains available.

Quick Navigator: use Ctrl+Alt+Z with the worksheet focused to save the active cell, Ctrl+Alt+X or menu 3 to show/hide, click an entry to jump, Delete with list focus to remove the bookmark, and Clear All to clear the session list. Closing the panel with X hides it. See Docs/NAVIGATOR_SETUP.md. Remote verification pending.
