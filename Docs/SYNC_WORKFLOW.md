# Sync workflow

1. User shares screenshots of the actual VBA Editor, showing module name and complete procedures.
2. Transcribe line by line, marking uncertain characters instead of guessing.
3. Compare with previous GitHub source and identify minimal patch.
4. User verifies against the remote computer and confirms compilation/behavior.
5. Commit verified `.bas` / `.cls` files to `VBA/` with change notes.

Because the remote company computer does not support convenient copy/paste, prefer short incremental VBA patches for the user to type manually.

Do not treat historical assistant suggestions as proof of actual installed code. Do not upload customer/company secrets.
