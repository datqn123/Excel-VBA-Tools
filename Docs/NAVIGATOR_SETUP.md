# Quick Navigator setup

Quick Navigator V1 is a modeless bookmark list, not a clipboard hook or a block-detection scanner. It uses explicit Ctrl+Alt+Z saves and Ctrl+Alt+X / QuickTools menu 3 show-hide. Reset any active tool filters on each affected sheet before changing the VBA project.

## Create the designer

In the existing Tools.xlam project, Insert > UserForm. Set (Name) = frmNav, Caption = Navigator, ShowModal = False, Width = 215 and Height = 245 (points; adjust to fit the remote screen). Add these controls:

| Control | (Name) | Properties |
|---|---|---|
| ListBox | lstNav | ColumnCount = 6; ColumnWidths = 135 pt;45 pt;0 pt;0 pt;0 pt;0 pt (six widths, semicolon separated); Left = 6; Top = 6; Width = 198; Height = 190; Font = Meiryo 11 (or an installed Japanese-compatible font); IntegralHeight = False; MultiSelect = 0 (single); RowSource and ControlSource empty |
| CommandButton | cmdClear | Caption = Clear All; Left = 146; Top = 202; Width = 58; Height = 20 |

Make the ListBox nearly the width and height of the form and place the button below it. Drag the modeless form to the right of the worksheet when using it. It floats, rather than docking like the native Excel Clipboard pane. The two displayed columns are a value preview (up to 150 characters, clipped by the visible column width) and A1 cell address only, so long workbook names do not take horizontal space. Full workbook and sheet identifiers remain in the hidden columns. All sheets' entries remain in one list; identical value/address pairs from different sheets or workbooks may look alike. The four hidden columns store workbook FullName, worksheet name, relative A1 address, and horizontal scroll position. There is no external file, clipboard capture, or designer binary (.frx) in this repository.

Enter VBA/frmNav.code.txt into the form code pane. For the longer event signatures, use the VBE object and procedure dropdowns to create lstNav MouseUp, lstNav KeyDown, cmdClear Click, and UserForm QueryClose, then type only their bodies. Do not duplicate the event headers. Insert a standard module named modNavigator, and enter VBA/modNavigator.bas. Apply the small additions in Module1.SetHotKey, modToolsMenu.ShowTools, and both ThisWorkbook cleanup events. Compile VBAProject, save Tools.xlam, and run SetHotKey (F5 within the procedure) once to register the new keys. The installed form must exist before compilation. No new libraries beyond the normal UserForm support, APIs, timers or application-wide selection events are required.

## Behavior and limits

- Save captures the active cell (merged area top-left when merged), its Value2 preview, workbook/sheet/address, and ScrollColumn. Blank, ordinary-space-only and error values are ignored; formulas contribute their calculated values. The compact list shows all saved locations across sheets and workbooks using value/address only, rather than switching its contents automatically as the active sheet changes.
- Duplicate workbook FullName/sheet/address refreshes and moves to the top. The cap is 50 per sheet and 500 overall; when a cap is exceeded, remove the oldest applicable entry. A new valid save opens the form if hidden. Ctrl+Alt+X and menu 3 toggle it. Closing with X hides it without clearing items. Delete with list focus removes the selected bookmark, not any worksheet cells. Clear All clears all bookmarks without confirmation.
- A left mouse-up on a list item jumps to the stored address in an already-open workbook. On the same sheet keep the current horizontal scroll column; when switching sheets restore the stored scroll column. Frozen/split panes can constrain positioning. If the target is outside the horizontal viewport it may be selected but not visible horizontally. Hidden row or column targets report an error; no filter is removed or hidden rows changed. A missing or closed workbook/sheet reports a message instead of opening a file. Excel shortcuts work when the worksheet has focus; if the form has focus, click back into the worksheet to use them.
- Locations are address snapshots rather than live range references, so after inserting/deleting rows, sorting, or renaming/saving as another name, they can be stale. Closing a source workbook leaves its entries in the list until manually deleted/cleared or evicted. Reopening a file at the same FullName permits navigation to that stored address. Verify the target after structural edits; clear stale entries. Closing Excel, add-in unload, and VBA project reset lose session bookmarks. No source values are written or synced to GitHub by the feature.
- Lifecycle cleanup unloads frmNav and releases Ctrl+Alt+Z/X. The shortcuts are application-wide overrides when registered. No existing filter or color behavior was changed.

## Acceptance checks (remote Excel)

1. Save a Japanese text cell with Ctrl+Alt+Z, then another cell far down the same sheet. Click the first item and verify that the worksheet scrolls to the correct cell. Click the same item again after scrolling away. Verify horizontal position is retained.
2. Save the same cell again and verify one entry, newest first. Save an empty/error cell and verify no entry.
3. Save in two sheets and two workbooks with the same address; verify entries are distinct and each opens the correct already-open location. Test 51 entries in one sheet if practical.
4. Use Ctrl+Alt+X, X, and menu 3 to hide and show; verify entries persist. Test Delete with list focus and Clear All; confirm worksheet values are unchanged.
5. Filter out a saved row or manually hide a saved column and click the entry; confirm it does not change row/column visibility. Close a source workbook and click its entry; expect an unavailable message. Check existing filter/reset/color shortcuts.
6. Save and close the add-in or exit Excel; the new shortcuts are released and bookmarks are session-only.

The user showed a working Navigator list containing two saved Japanese values. Jumping, cleanup and other acceptance checks were not explicitly confirmed. The compact layout changes are committed as source and manual designer instructions; apply properties in the remote VBE. This is code-pane source, not a compiled .xlam or importable .frm export. Excel compilation, actual modeless form focus, menu accelerator behavior, and runtime tests remain pending on the user's remote machine.
