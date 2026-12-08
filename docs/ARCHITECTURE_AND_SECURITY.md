# System Architecture, Data Flow & Security Model

**系统架构、数据流与安全隐私边界说明（`v0.7.1`）**

---

## 1. High-Level Architecture

```mermaid
flowchart TB
    subgraph Outlook["Outlook on the Web (Browser)"]
        Host["Outlook Reading Pane\n(Office.js ReadItem)"]
        Pane["Priority Assistant Task Pane\n(public/*.js + IndexedDB v2)"]
        Host <-->|"Current message & EWS open"| Pane
    end

    subgraph LocalGateway["Local HTTPS Gateway — 127.0.0.1:3210 (Node.js 22, 0 npm deps)"]
        Server["server.mjs\nTLS (CurrentUser CA) · Validation · Verbatim Filter"]
        Session["mail-session.mjs\nWindows DPAPI (CurrentUser)"]
        Codex["codex-bridge.mjs\nOptional --sandbox read-only"]
        Env[".env (Local Only)\nAPI Key · Client ID · TLS Paths"]
        Server <--> Session
        Server <--> Env
        Server -.->|"Optional local provider"| Codex
    end

    subgraph External["External Services (Explicit User Consent Only)"]
        Graph["Microsoft Graph API\nRead-only: User.Read, Mail.Read, offline_access"]
        LLM["OpenAI-Compatible Chat Completions\n/v1/models & /v1/chat/completions"]
    end

    Pane <-->|"HTTPS on loopback 127.0.0.1"| Server
    Server <-->|"Device Code OAuth + 60s Delta Sync"| Graph
    Server <-->|"Only after user clicks Send & Analyze"| LLM
```

---

## 2. Core Modules

| File | Responsibility |
| --- | --- |
| `server.mjs` | Loopback-only HTTPS/HTTP server, static asset serving, Microsoft Graph Device Code & delta paging proxy, conversation-aware LLM batching with adaptive split on timeout/truncation, `/api/model/keycheck`, and server-side verbatim quote verification. |
| `mail-session.mjs` | Optional encrypted refresh-token persistence using Windows **DPAPI (`CurrentUser`)** stored in `.local/mail-session.dpapi`. |
| `codex-bridge.mjs` | Optional local CLI bridge spawning Codex in strict `--sandbox read-only` with shell, browser, hooks, web search, and file tools disabled, treating quoted emails strictly as untrusted data. |
| `manifest.xml` | Outlook Add-in manifest (`v0.7.1.0`) requesting minimal `ReadItem` permission with `SupportsPinning=true`. |
| `public/app.js` | Main task-pane state controller, 4-tab views, consent dialogs, correction & rule preview modals, and undo/redo orchestration. |
| `public/identity.js` | Free-text role parser (up to 20 roles / 100 chars each), local keyword fallback, recruitment exclusion, feedback chain resolution, and client-side verbatim quote verifier. |
| `public/storage.js` | Multi-pane IndexedDB workspace isolation (`priority-assistant-workspaces`) with revision conflict detection (`v0.6.3`) and legacy `localStorage` migration. |
| `public/live.js` & `public/core.js` | Deterministic local deadline/urgency extraction, time-zone date math, rule precedence (`Single-Email Override > Category/Feedback Rule > Current Focus`), and task state management. |
| `public/mail-import.js` | Client-side `.eml` and `.mbox` parser (up to 50 MiB/file, content deduplication, 20,000-char body truncation notice, no attachments). |
| `public/office.js` | Office.js `ReadItem` wrapper and Graph Immutable ID → EWS ID conversion for native Outlook original opening. |
| `public/calendar.js` | RFC 5545 `.ics` calendar file generator (opt-in export, never silent calendar writes). |

---

## 3. Privacy & Security Guarantees

1. **Loopback-Only Attack Surface:** `server.mjs` binds strictly to `127.0.0.1` and uses **zero third-party npm packages**, eliminating npm supply-chain risk.
2. **Explicit Pre-Send Consent Gate:** Background 60-second inbox sync **never** invokes an LLM. Email text is transmitted to a model only after the user reviews the exact scope, count, and target URL and clicks **发送并分析**.
3. **Zero Secret Echo to Browser (`v0.7.1`):**
   - `MODEL_API_KEY` stays in local `.env` and is never serialized into frontend JS, `manifest.xml`, or `/api/status` responses.
   - `/api/status` returns only safe metadata (`set`, `length`, `last4`, 10-char SHA-256 `fingerprint`, `savedAt`).
   - `POST /api/model/keycheck` queries `/models` without text generation and classifies `401/403`, `404`, `429`, and `5xx` cleanly so upstream timeouts are never misreported as invalid keys.
4. **Read-Only Email Scope:** Neither Office.js (`ReadItem`) nor Microsoft Graph (`Mail.Read`) can send, modify, move, or delete messages in Outlook.
5. **Dual Verbatim Anti-Hallucination Check (`v0.7.0`):** Identity suggestions returned by `POST /api/identity/suggest` must cite an exact substring present in the sampled email; both `server.mjs` and `public/identity.js` independently drop unverified candidates.
6. **CurrentUser Certificate & Token Isolation:** Dev CA trust (`trust-outlook-certificate.ps1`) requires manual SHA-1 thumbprint confirmation and writes only to Windows `CurrentUser\Root`. Remember-login tokens are encrypted via Windows DPAPI `CurrentUser` and deleted immediately on disconnect.

---

## 4. Automated Test Coverage (`259 / 259` Passing)

Run `npm test` (`node --test tests/*.test.mjs`) to execute all 14 suites (~6 seconds, zero network calls):

- `tests/server.test.mjs` — Graph pagination (>500 emails), 7-day & custom date filtering, 429 retry-after, delta add/update/remove, expired sync cursor recovery, adaptive model batching (>10 batches), verbatim verification, non-echoed key fingerprints, and `MODEL_UNAUTHORIZED` / `MODEL_NOT_FOUND` / `MODEL_GATEWAY_TIMEOUT` / `MODEL_RATE_LIMIT` error classification.
- `tests/app-context.test.mjs` — End-to-end UI rendering, multi-pane conflict handling, unsaved draft preservation across refreshes, and keycheck UI states.
- `tests/identity.test.mjs` — Free-text role parsing, verbatim local evidence, recruitment exclusion, feedback chains & undo, capacity limits, and candidate filtering.
- `tests/core.test.mjs`, `tests/live.test.mjs`, `tests/design-workflow.test.mjs`, `tests/role-analysis.test.mjs` — Rule precedence, urgency/date math, multi-action email splitting, and undo/redo workflows.
- `tests/mail-import.test.mjs`, `tests/mail-range.test.mjs`, `tests/mail-session.test.mjs`, `tests/office.test.mjs`, `tests/storage.test.mjs`, `tests/calendar.test.mjs`, `tests/summary-format.test.mjs` — `.eml`/`.mbox` import, DPAPI session lifecycle, Office.js mocks, IndexedDB storage, `.ics` export, and summary rendering.
