# Excel VBA Tools

Documentation and eventual source for the `Tools.xlam` Excel VBA add-in.

**Important:** Historical reconstruction from previous ChatGPT conversations, not a verified export of the currently running add-in. Do not overwrite working VBA from this repository until checked against actual VBA Editor code.

## Known project structure
- `ThisWorkbook`: lifecycle events and shortcut registration/cleanup.
- `modToolsMenu`: `ShowTools` and `CheckRow`.
- `Module1`: exists; exact current contents unknown.

## Discussed utilities
- Fast Highlight search, navigation and reset.
- Tools popup menu (Ctrl+Alt+M discussed).
- `CheckRow` highlights selected rows missing a specified text.
- Long-running AutoSave recovery (V2/V3 discussed; deployed version unknown).
- Clipboard history (proposed; not confirmed installed).
- ADO/OpenXML data extraction experiments (not confirmed part of add-in).

See `Docs/CODEBASE_STATUS.md`, `Docs/SHORTCUTS.md`, `Docs/SYNC_WORKFLOW.md` and `CHANGELOG.md`.

Only upload company code to a personal repository when permitted. Remove credentials, customer data and sensitive paths.
