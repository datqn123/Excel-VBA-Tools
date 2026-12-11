# Excel VBA Tools

Source snapshot and documentation for the `Tools.xlam` Excel VBA add-in.

## Baseline: 2026-12-11

Three modules were transcribed from seven screenshots of the VBA Editor. The visible procedure bodies are preserved without intentional logic changes. Formatting and standard ASCII VBA punctuation are normalized where necessary. These are code-pane snapshots, not native VBE exports; VBA module attributes, project references and unshown components are not captured. No Excel compilation or runtime test was performed by ChatGPT.

| Source | Purpose |
|---|---|
| [ThisWorkbook.cls](VBA/ThisWorkbook.cls) | Add-in lifecycle and shortcut cleanup |
| [Module1.bas](VBA/Module1.bas) | Search highlighting, navigation, reset and shortcut setup |
| [modToolsMenu.bas](VBA/modToolsMenu.bas) | Tools popup, missing-text row checker, and border checker |

## Current change (2026-12-11)

CheckRow now applies tagged conditional formatting instead of overwriting cell fills. Ctrl+Alt+R removes both search and CheckRow highlights, revealing original formatting. CheckRow clears its previous row highlights before a new scan; search navigation remains limited to search hits. User confirmed the CheckRow reset works on the remote Excel computer on 2026-12-11. Other regression tests and performance benchmarks are not documented.

## Check Border (2026-12-11)

Select a contiguous range (up to 50,000 physical cells), open Ctrl+Alt+M and choose Check Border. Cells missing at least one of the four direct outside borders are highlighted red using tagged conditional formatting. Mixed edge styles (Null), which can occur in merged areas, are conservatively flagged for inspection. Empty cells are included; gridlines, diagonal lines and borders supplied only by conditional formatting are not counted. A fully selected merged area is checked once using its outer edges, and partially selected merged areas are skipped. Run again to replace earlier border results on the same sheet. Ctrl+Alt+R clears all three tool highlights. Committed; remote testing pending.

## Shortcuts
- Ctrl+Alt+Q: highlight text
- Ctrl+Alt+W: next highlighted cell
- Ctrl+Alt+R: reset search, CheckRow, and Check Border highlights on the active worksheet
- Ctrl+Alt+M: show tools menu

See [shortcut registry](Docs/SHORTCUTS.md), [codebase status](Docs/CODEBASE_STATUS.md), [sync workflow](Docs/SYNC_WORKFLOW.md) and [change log](CHANGELOG.md).

AutoSave, Clipboard History, and ADO/OpenXML experiments are not included in the captured source.

Only upload company code to a personal repository when permitted. Remove credentials, customer data and sensitive paths before syncing.
