# Change log

## 2026-12-11 — Restore original fills after CheckRow
- Replaced the two direct yellow-fill operations with a PaintRows conditional-formatting helper.
- Added a distinct ROW_TAG, generalized ClearHighlight, and extended ResetHighlight to remove both tags.
- Clear previous row highlights before running CheckRow again, leaving text-search highlights and navigation independent.
- Preserved scan logic, shortcut bindings, selection limit, and existing address batching.
- Old direct-fill changes cannot be reconstructed by the new reset. Conditional formatting can add overhead for heavily fragmented results; benchmark not performed.
- Status: committed; user-side compile and runtime verification pending.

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
