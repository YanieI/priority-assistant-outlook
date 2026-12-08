# Changelog · Priority Assistant Outlook Web Add-in

All notable engineering milestones from the first working add-in (`v0.1.0`) to the final course release (`v0.7.1`).

---

## `v0.7.1` — Verifiable API Key Status & Clear Error Classification (2026-11-27)
- Added `POST /api/model/keycheck` (**Check Key / 检查密钥**) querying `/models` with zero text generation to verify key validity cheaply.
- Added safe non-secret key metadata (`last4`, `length`, 10-char SHA-256 `fingerprint`, `savedAt`) while keeping raw API keys strictly server-side.
- Added clear error classification (`MODEL_GATEWAY_TIMEOUT`, `MODEL_NOT_FOUND`, `MODEL_UNAUTHORIZED`, `MODEL_RATE_LIMIT`) distinguishing gateway `500/502/504` and missing-`/v1` `404` from rejected keys.
- Verified with **259 passing automated tests** and manifest `0.7.1.0`.

## `v0.7.0` — Free-Text Identities & Verbatim-Checked AI Inference (2026-11-27)
- Replaced fixed role dropdowns/checkboxes with free-text identity input tags (`<input id="roles">`) supporting commas, semicolons, and Enter confirmation plus per-role task goals.
- Added `POST /api/identity/suggest` sampling up to 16 emails with **dual server + client verbatim quote verification** (unverified claims discarded) and transparent local-rule fallback.
- Added per-suggestion feedback (**Adopt / Inaccurate / Rewrite as…**) persisted locally, fed into future inferences, and individually undoable.
- Preserved unsaved identity draft text across UI refreshes with explicit boundary validation (max 20 roles, 100 chars each).

## `v0.6.3` — Multi-Pane IndexedDB Isolation & Conflict Detection (2026-11-27)
- Upgraded local workspace persistence to IndexedDB with per-account isolation and revision conflict detection across multiple open Outlook panes.
- Added automatic local re-check for legacy extracted tasks (e.g., *"no reply needed, please submit report"*).

## `v0.6.0` – `v0.6.2` — Native Outlook Original Locating & Summary Formatting (2026-11-26)
- Implemented **Locate Original in Outlook (`在 Outlook 定位原件`)** via Graph Immutable ID → EWS ID translation, avoiding duplicate windows when the message is already open in the reading pane.
- Added one-click **Copy Quote (`复制依据原句`)**, manual Outlook link binding for legacy imports, and structured multi-batch summary formatting.

## `v0.5.0` – `v0.5.1` — Role-Scoped Action Splitting & Ownership Filters (2026-11-26)
- Added role-aware action extraction separating one email into independent obligations with **Mine / Pending Confirmation / Other Roles** filtering in To-Do.
- Added per-email feedback rules with scope & expiry preview (`预演反馈规则`) and sample role-analysis verification inside Connection Settings.

## `v0.4.0` — Background Auto-Start & Encrypted Remember-Login (2026-11-26)
- Added `scripts/start-background.ps1` and `scripts/set-autostart.ps1` for CurrentUser Windows startup without administrator privileges.
- Added optional `MAIL_REMEMBER_LOGIN=true` using Windows DPAPI (`CurrentUser`) encrypted refresh tokens in `mail-session.mjs`.

## `v0.3.0` – `v0.3.2` — Full Inbox Delta Sync, Historical Import & Handoff Tooling (2026-11-12 – 2026-11-25)
- Added Microsoft Graph Inbox **delta sync** (no 500-email cap on All History, 60-second visible-pane polling, 429 retry handling, conversation-aware LLM batching).
- Added `.eml` / `.mbox` local historical import with date filtering and content deduplication.
- Added explicit SHA-1 verified `trust-outlook-certificate.ps1`, read-only `diagnose-outlook.ps1`, and allowlist `package-release.py`.

## `v0.1.0` – `v0.2.0` — Initial Zero-Dependency Outlook Web Add-in (2026-11-12)
- Built the core 4-tab Outlook task pane (`Overview`, `Categories`, `To-Do`, `Preferences`), Office.js `ReadItem` integration, local HTTPS Node.js 22 server, `.ics` calendar export, and isolated `/?mode=demo` sandbox.
