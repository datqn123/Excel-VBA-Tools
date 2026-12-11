# Sync workflow

1. Read the latest GitHub files before proposing changes.
2. Keep the screenshot baseline unchanged unless a specific change is requested. For new screenshots, transcribe the visible source and flag uncertain details.
3. Present the exact module, procedure, insertion anchor, old and new code, and the minimal manually typed patch.
4. Commit agreed changes to GitHub, with a clear description and a diff link. Prefer one commit per change.
5. User applies the patch on the remote Excel computer and confirms compilation and behavior. Record the verification status separately.

## Status terms
- Baseline: transcribed from supplied screenshots, no intentional logic changes.
- Draft: proposed, not yet committed.
- Committed: saved on GitHub; remote add-in may not match.
- Verified: user confirms the corresponding code on the remote machine compiles and works.

GitHub does not automatically update the remote Tools.xlam file. Prioritize short incremental patches, low memory/CPU use, and preserve working code. Do not upload customer/company secrets.
