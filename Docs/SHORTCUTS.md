# VBA shortcut registry (historical)

These are discussed/proposed bindings, **not a verified list of currently active shortcuts**.

| Shortcut | Feature | Status |
|---|---|---|
| Ctrl+Alt+M | ShowTools popup | Discussed and registered in earlier ThisWorkbook example |
| Ctrl+Alt+Q | Fast Highlight search | Discussed later |
| Ctrl+Alt+R | Restore/reset highlight | Proposed |
| Ctrl+Alt+Space | Next highlight | Proposed, not confirmed |

Earlier next-navigation shortcuts were revised several times. Verify `Application.OnKey` calls in the running `Tools.xlam` before marking any binding as active.
