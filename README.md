# Excel VBA Tools

Source snapshot and documentation for the `Tools.xlam` Excel VBA add-in.

## Baseline: 2026-12-11

Three modules were transcribed from seven screenshots of the VBA Editor. The visible procedure bodies are preserved without intentional logic changes. Formatting and standard ASCII VBA punctuation are normalized where necessary. These are code-pane snapshots, not native VBE exports; VBA module attributes, project references and unshown components are not captured. No Excel compilation or runtime test was performed by ChatGPT.

| Source | Purpose |
|---|---|
| [ThisWorkbook.cls](VBA/ThisWorkbook.cls) | Add-in lifecycle and shortcut cleanup |
| [Module1.bas](VBA/Module1.bas) | Search highlighting, navigation, reset and shortcut setup |
| [modToolsMenu.bas](VBA/modToolsMenu.bas) | Tools popup, missing-text row checker, and literal-text row filter |

## Current change (2026-12-11)

CheckRow now applies tagged conditional formatting instead of overwriting cell fills. Ctrl+Alt+R removes both search and CheckRow highlights, revealing original formatting. CheckRow clears its previous row highlights before a new scan; search navigation remains limited to search hits. User confirmed the CheckRow reset works on the remote Excel computer on 2026-12-11. Other regression tests and performance benchmarks are not documented.

## Filter by Text (2026-12-11)

No selection is required. Ctrl+Alt+M -> Filter by Text -> enter literal text/symbol(s). The tool searches only the column containing ActiveCell over the active worksheet's UsedRange row span. Clicking D10, for example, searches column D. Other columns are ignored; no range selection or fixed column is required. A visible row is kept if its stored value in that column matches. Matches use Value2 and case-sensitive InStr, not wildcard matching. No header is automatically exempt. Only UsedRange rows are considered; rows outside it are untouched. UsedRange may include cells formatted but containing no data. Limit: 2-50,000 rows and 1,000,000 cells; protected sheets are rejected. Only previously visible nonmatching rows are hidden; zero visible matches leaves the sheet unfiltered by this tool after restoring any earlier tool filter. Ctrl+Alt+R restores rows hidden by this tool on the active sheet and also clears existing tool highlights. Re-running the tool first restores its previous rows on that sheet. Existing manually hidden/filtered rows are left alone provided other filters/hiding/sorting are not changed while the tool is active. Tracking is in memory only; reset before saving or closing, and do not reset the VBA project while filtered. A saved hidden state cannot be recovered selectively after tracking is lost. Committed, remote verification pending.

## Shortcuts
- Ctrl+Alt+Q: highlight text
- Ctrl+Alt+W: next highlighted cell
- Ctrl+Alt+R: reset search/CheckRow highlights and restore Filter by Text rows on the active worksheet
- Ctrl+Alt+M: show tools menu

See [shortcut registry](Docs/SHORTCUTS.md), [codebase status](Docs/CODEBASE_STATUS.md), [sync workflow](Docs/SYNC_WORKFLOW.md) and [change log](CHANGELOG.md).

AutoSave, Clipboard History, and ADO/OpenXML experiments are not included in the captured source.

Only upload company code to a personal repository when permitted. Remove credentials, customer data and sensitive paths before syncing.
