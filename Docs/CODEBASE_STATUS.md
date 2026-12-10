# Codebase inventory and confidence

Source: previous ChatGPT discussions, 2026-12-10. Historical descriptions are not proof of deployed source.

| Component | Known from conversation | Source fidelity |
|---|---|---|
| Tools.xlam | Excel add-in used across workbooks | Confirmed project name |
| ThisWorkbook | Workbook_Open, Workbook_AddinInstall, Workbook_AddinUninstall, Workbook_BeforeClose; SetHotKey registration/cleanup | Procedure names known, exact body unverified |
| modToolsMenu | ShowTools popup menu and CheckRow | Procedure names and intent known, exact final body unverified |
| Module1 | Module exists; fast highlight macros were discussed | Exact current contents unverified |
| AutoSave | Multiple revisions including recovery after hours of operation | Current installed version unknown |
| Clipboard History | CHStart, CHCopy, CHPaste, CHStop proposed | Not confirmed deployed |
| OpenXML/ADO | Data extraction and red-font experiments discussed | Not confirmed deployed |

## Behavioral notes
- `CheckRow` was designed to scan a selected range and highlight rows **not containing** user-supplied text. Performance considerations: bulk `.Value2`, `InStr`, batching contiguous row ranges, restore `ScreenUpdating` on failure.
- `ShowTools` was designed around `Application.CommandBars` popup and a `CheckRow` button.
- Highlight search was discussed with merged cells, Japanese normalization, navigation, and restoring original fill colors (conditional formatting approach).
- AutoSave design concerns: `Application.OnTime` reliability, stale scheduling flags, event state, CPU/RAM use with 10-12 open workbooks.

## Explicitly unverified
- Actual contents of `Module1`.
- Final shortcut registrations and conflicts.
- Final versions of highlight, AutoSave, and Clipboard History.
- Exact compiled, working code of any module.

Do not fabricate production `.bas` or `.cls` files from these summaries. Add source files only after checking complete screenshots or exports.
