# VBA shortcut registry

Source: `SetHotKey` and `ThisWorkbook` screenshots, 2026-12-11. These bindings are present in the captured source; runtime registration has not been independently tested.

| Shortcut | OnKey | Procedure | Module |
|---|---|---|---|
| Ctrl+Alt+Q | ^%q | HighlightText | Module1 |
| Ctrl+Alt+W | ^%w | NextHighlight | Module1 |
| Ctrl+Alt+R | ^%r | ResetHighlight | Module1 |
| Ctrl+Alt+M | ^%m | ShowTools | modToolsMenu |

CheckRow is available from the ShowTools menu, not via a dedicated shortcut in the captured source.

All four shortcut bindings are released by Workbook_AddinUninstall and Workbook_BeforeClose.
