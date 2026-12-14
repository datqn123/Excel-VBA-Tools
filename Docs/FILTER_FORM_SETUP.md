# Modeless Filter by Text dialog (legacy)

As of the direct-cell invocation change, the Filter by Text menu uses ActiveCell.Value2 immediately rather than opening this form. These instructions document the retained legacy form; no new form changes are required for the direct-cell feature. Keep the existing form and lifecycle cleanup in the current add-in.

The UserForm designer binary (.frx) is not available in this code-pane snapshot repository. Create the form manually in the existing Tools.xlam project before applying the module changes. No additional references, Windows APIs, or clipboard APIs are needed.

1. Reset active tool filters before editing VBA (Ctrl+Alt+R on each affected sheet).
2. In the VBE select the Tools.xlam project, Insert > UserForm. Set (Name) to frmFilter and ShowModal to False.
3. Add one TextBox, (Name) txtKey, and one CommandButton, (Name) cmdFilter, Caption Filter, Default True. Keep the text box single-line. Set txtKey.TabIndex to 0, TabStop to True, Enabled to True, and cmdFilter.TabIndex to 1. The launcher explicitly calls txtKey.SetFocus after showing the form. Make the form compact enough to see the worksheet; the exact layout is discretionary.
4. In the form's code pane enter VBA/frmFilter.code.txt. This file contains source code only; it is not an importable .frm export.
5. Apply the modToolsMenu.bas and ThisWorkbook.cls changes. FilterByText opens the form modelessly and captures the active cell; ApplyTextFilter uses that original cell's worksheet and column. The form caption identifies the original workbook/sheet/cell. Reopening the menu action explicitly resets the target and text. The X button cancels without applying a filter. On a nonempty submission the click handler hides and unloads the form before calling ApplyTextFilter.
6. Debug > Compile VBAProject; save the add-in.

## Remote acceptance tests

- Open the popup and type immediately without clicking the text box. Submit valid text and verify the popup disappears before the result message. Empty submissions leave it open. If focus is not obtained in the local Excel environment, verify the form designer tab order and controls' enabled/visible properties.

- Select a cell in D and open Ctrl+Alt+M > Filter by Text. While the form remains open, click a cell in E, Ctrl+C, click txtKey, Ctrl+V, then click Filter (or Enter when the default button is active). Verify column D is filtered, not E; the established whole-row blank block behavior is unchanged.
- Repeat while copying from another sheet/workbook. The filter still applies to the original worksheet, without automatically switching the active sheet; return to it to see results. Close the dialog before closing the original workbook or deleting the original sheet.
- Close the dialog with X: no new filter is applied. Reopening starts a new target.
- Test Ctrl+Alt+R on the original worksheet, pre-existing hidden rows, no-match behavior, and add-in close/uninstall while the form is open.
- Test text pasted from the Excel grid (one cell) and from the formula bar. The form is single-line; copy the desired symbol or text, not a multi-cell/multiline range.

On 2026-12-14 the user confirmed the initial-focus and dismissal fix worked (6393f63). The full acceptance checklist and independent compilation are not documented. Existing block-filter algorithm and hidden-row tracking are unchanged.
