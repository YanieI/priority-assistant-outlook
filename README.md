# Priority Assistant · Outlook Web Add-in (`v0.7.1`)

> **AI suggests. Humans verify and decide.**  
> Verifiable, user-controlled Human–AI collaboration for university email — built as a zero-dependency local HTTPS Outlook Web Add-in.

[![Version](https://img.shields.io/badge/version-0.7.1-1d56b8.svg)](docs/CHANGELOG.md)
[![Node.js](https://img.shields.io/badge/node-%3E%3D22.0.0-1e7a5d.svg)](https://nodejs.org/)
[![Dependencies](https://img.shields.io/badge/npm%20dependencies-0-217a60.svg)](package.json)
[![Tests](https://img.shields.io/badge/automated%20tests-259%20passing-1e7a5d.svg)](tests/)
[![License: MIT](https://img.shields.io/badge/license-MIT-526680.svg)](LICENSE)

**Language:** **English** | [简体中文 (README.zh-CN.md)](README.zh-CN.md)  
**Docs:** [Project Overview](docs/PROJECT_OVERVIEW.md) · [Installation & Setup Guide](docs/INSTALLATION_GUIDE.md) · [User Guide & UI Glossary](docs/USER_GUIDE.md) · [Architecture & Security](docs/ARCHITECTURE_AND_SECURITY.md) · [Changelog](docs/CHANGELOG.md)

---

## 1. Context of Use

University students, research assistants, teaching assistants, and faculty juggle overlapping **coursework, research, career, and campus event** responsibilities inside one high-volume inbox. A single broadcast email often mixes actions that belong to different roles (for example, *"Only one member per group submits the ZIP"* or a lab-safety notice that does not apply to every recipient).

**Priority Assistant** embeds directly beside the Outlook Web reading pane so users can:
- **Recognize** which actions actually belong to them (`Mine` / `Pending Confirmation` / `Other Roles`) instead of treating every message as a monolithic alert.
- **Verify** every priority label and extracted deadline against **verbatim source quotes**, explicit scan-coverage boundaries, and one-click deep links back to the original email in Outlook.
- **Control** personalization safely: corrections default strictly to **this email only**, persistent rules require a **pre-save scope & expiry preview**, user identities are **free-text + verbatim-verified**, and **Recent Changes** preserves 20-step Undo/Redo across sessions.

---

## 2. Visual Preview

### Interactive Three-Pane Demo Workspace (`/?mode=demo`)
![Desktop Demo Workspace](docs/screenshots/00-desktop-demo-preview.jpg)

### Live Outlook Web Add-in (`v0.7.1`)
| AI Daily Overview & Coverage | Explicit Consent Gate | Verbatim Source Evidence |
| :---: | :---: | :---: |
| ![Overview](docs/screenshots/01-overview-ai-summary.png) | ![Consent Gate](docs/screenshots/02-explicit-consent-gate.png) | ![Evidence](docs/screenshots/03-verbatim-evidence.png) |

| Action Ownership Separation | Free-Text Identities (`v0.7.0`) | Local-First Correction & Undo |
| :---: | :---: | :---: |
| ![To-Do Ownership](docs/screenshots/04-todo-ownership.png) | ![Free-Text Roles](docs/screenshots/05-freetext-roles.png) | ![Correction](docs/screenshots/06-local-first-correction.png) |

---

## 3. Target Device & Platform Requirements

| Mode | Supported Platform | Requirements | Use Case |
| --- | --- | --- | --- |
| **Quick Reviewer Demo Mode** (`/?mode=demo`) | Windows, macOS, or Linux desktop browser (Chrome / Edge / Safari / Firefox) | **Node.js 22+** only (`0` npm packages) | Fast 10-second evaluation of full UI, workflows, verification, corrections, and undo — **no Outlook account, TLS cert, or API key required**. |
| **Full Outlook Web Add-in Mode** | **Windows 10/11 Desktop** + **Outlook on the Web** (`outlook.cloud.microsoft/mail/`) in Edge or Chrome | **Node.js 22+** and **PowerShell 7.6 LTS** (`pwsh`) | Sideloading `manifest.xml` inside live Outlook Web (`ReadItem`), optional Microsoft Graph inbox sync (read-only `Mail.Read`), `.eml`/`.mbox` import, and LLM analysis. |

> **Note:** Priority Assistant runs strictly on `127.0.0.1:3210` using only Node.js built-in modules (`node:https`, `node:http`, `node:crypto`, etc.). There is **no `npm install` step**.

---

## 4. Access & Setup

### Option A — 10-Second Interactive Demo (Recommended for Reviewers)

Test the complete interface and interaction design immediately without touching certificates or Outlook accounts:

```bash
# 1. Clone or unzip this repository and enter the directory
cd priority-assistant

# 2. Start the local server (zero npm dependencies!)
node server.mjs

# 3. Open the interactive demo workspace in your browser:
#    http://127.0.0.1:3210/?mode=demo
```

- Demo mode uses isolated browser storage (`/?mode=demo`) and fixed sample university emails so you can test **Overview → Evidence → Categories → To-Do (List & Timeline) → Local-First Correction → Rule Scope Preview → Recent Changes Undo/Redo** end to end.
- You can also open `http://127.0.0.1:3210/` (live mode) and import local `.eml` or `.mbox` files under **Overview → Email Source & Import (`邮件来源与导入`)** without connecting Microsoft Graph or an LLM API.

---

### Option B — Full Outlook Web Add-in Setup (Windows)

For full sideloading inside [Outlook on the Web](https://outlook.cloud.microsoft/mail/):

1. **Prerequisites:** Install [Node.js 22+ LTS](https://nodejs.org/) and [PowerShell 7.6 LTS](https://learn.microsoft.com/en-us/powershell/scripting/install/install-powershell-on-windows). Verify `node --version` and `pwsh --version`.
2. **Generate Local HTTPS Certificate & `.env`:**
   Double-click `setup-outlook.cmd` (or run `pwsh -NoProfile -File scripts/prepare-outlook.ps1`).
   - Creates local dev certificates in `certs/` and initializes `.env` from `.env.example`.
   - *Does not auto-trust certificates or modify Outlook.*
3. **Explicitly Trust the Local Development CA (CurrentUser Store Only):**
   ```powershell
   pwsh -NoProfile -File scripts/trust-outlook-certificate.ps1
   ```
   Review the displayed certificate name (`Priority Assistant Local Development CA`) and paste the matching SHA-1 thumbprint to confirm trust for the **current Windows user only**.
4. **Start the Local HTTPS Service & Run Diagnostics:**
   - Double-click `start.cmd` (keep the window open while using the add-in; or use `scripts/start-background.ps1` / `scripts/set-autostart.ps1`).
   - Open `https://127.0.0.1:3210/` in your browser and verify there are **no certificate warnings**.
   - Run read-only diagnostics:
     ```powershell
     pwsh -NoProfile -File scripts/diagnose-outlook.ps1
     ```
5. **Sideload `manifest.xml` into Outlook Web:**
   - Sign in to [Outlook Web](https://outlook.cloud.microsoft/mail/), then open `https://aka.ms/olksideload`.
   - Go to **My add-ins → Custom Addins → Add a custom add-in → Add from file**, and select `manifest.xml` from this repository.
   - Open any email in Outlook Web, click **Apps (`应用`)** in the message action bar, and select **优先助手 (Priority Assistant)**.

For Microsoft Graph full-inbox sync (`Mail.Read` Device Code flow), OpenAI-compatible LLM API setup, certificate renewal, and troubleshooting, see **[docs/INSTALLATION_GUIDE.md](docs/INSTALLATION_GUIDE.md)**.

---

## 5. Operating Instructions

The interface uses concise Chinese labels matched to CUHK-Shenzhen bilingual campus email workflows. Key navigation and controls are mapped below (see **[docs/USER_GUIDE.md](docs/USER_GUIDE.md)** for the full walkthrough & glossary):

1. **Overview (`概览`)**
   - Displays the latest summary (`本次汇总`), explicit scan window (`检查范围`), today's confirmed actions (`今天要处理`), and highlighted focus emails (`重点邮件`).
   - Click **Refresh Summary (`刷新汇总`)** to trigger AI analysis — an **explicit consent modal** always shows the exact email count, target endpoint, and model before sending anything.
   - Four urgency badges always pair **color + text**: Red (`现在看` Act Now), Amber (`需安排` Plan Soon), Green (`暂无迫近` Clear Today), Gray (`待确认` Needs Confirmation / Gap).
2. **Evidence & Source Verification (`判断依据` / `在 Outlook 定位原件`)**
   - Click **判断依据** (*Why Important*) on any email card to inspect the reasoning, **verbatim source quote**, and split action ownership.
   - Click **在 Outlook 定位原件** to open the original email natively (with Graph→EWS ID translation), **复制依据原句** to copy the exact sentence (`Ctrl+F` inside Outlook), or **查看本地副本** to inspect highlighted text inside the pane.
3. **Categories (`分类`)**
   - Filter emails by action status (`需行动` / `待确认` / `有截止` / `全部`), action type (`回复` / `提交` / `参加` / `确认` / `报名`), topic tag, received date, or keyword search, plus batch correction (`批量纠正`).
4. **To-Do (`待办`)**
   - Switch between **List (`清单`)** and **Timeline (`时间线`)**, filter by task state (`待处理` / `已完成` / `已忽略` / `全部`) and **Action Ownership (`行动归属`)** (`与我有关` Mine / `归属待确认` Pending Confirmation / `其他角色参考` Other Roles). Export confirmed items as `.ics` calendar files.
5. **Preferences (`偏好`) & Safe Corrections (`纠正这封邮件`)**
   - **Free-text Identities (`身份背景`):** Type your exact roles (comma/Enter separated) with per-role task goals. Optional **Infer Identity (`从邮件推断身份`)** checks up to 16 sampled emails and **drops any AI suggestion whose verbatim quote fails dual server + browser verification**.
   - **Local-First Corrections:** Clicking **纠正这封邮件** defaults to **Save This Email Only (`仅保存本封`)**. Only by opening **Preview Rule (`保存本封并预演规则`)** can you set topic/sender/action conditions and an optional expiry date (`有效至`), previewing affected emails before saving.
   - **Undo / Redo (`最近修改`):** Tracks up to 20 recent changes in IndexedDB so any edit can be reversed without wiping newly synced mail.

---

## 6. Architecture, Privacy & Automated Tests

- **Loopback-Only Local Gateway:** `server.mjs` listens exclusively on `127.0.0.1:3210` with zero third-party npm packages.
- **Strict Secret Isolation:** API keys remain server-side in `.env` and are **never returned to the browser** (v0.7.1 shows only last-4 chars + 10-char SHA-256 fingerprint and provides a zero-generation `/models` **Check Key** endpoint).
- **Read-Only Email Permissions:** Office.js uses `ReadItem`; Microsoft Graph uses delegated `User.Read`, `Mail.Read`, and `offline_access` (Device Code public client flow — no client secret, no send/delete/move permissions). Optional `MAIL_REMEMBER_LOGIN=true` encrypts refresh tokens via Windows **DPAPI (`CurrentUser`)**.
- **Transparent Fallback:** Without a configured LLM, the add-in never fakes AI analysis; it degrades gracefully to clearly labeled local rules (`本地规则`).

### Run Automated Verification Locally

```bash
# Run all 259 automated unit, integration, and server tests (~6 seconds)
npm test

# Validate manifest.xml resources, permissions, and icon references
npm run check:manifest

# Run Windows HTTPS & Outlook readiness diagnostics (PowerShell 7)
npm run check:outlook
```

---

## 7. Repository Layout

```text
priority-assistant/
├── README.md                        # English project overview, setup & operating guide
├── README.zh-CN.md                  # 简体中文完整说明
├── LICENSE                          # MIT License
├── .env.example                     # Safe configuration template (no secrets)
├── .gitignore                       # Blocks .env, certs/, .local/, keys & logs
├── manifest.xml                     # Outlook Web Add-in manifest (v0.7.1.0)
├── package.json                     # Node.js >=22 scripts (zero npm dependencies)
├── server.mjs                       # Local HTTPS/HTTP server, Graph & LLM proxy, verifier
├── mail-session.mjs                 # Windows DPAPI CurrentUser encrypted token store
├── codex-bridge.mjs                 # Optional read-only sandboxed local Codex CLI bridge
├── setup-outlook.cmd                # Windows local HTTPS certificate bootstrapper
├── start.cmd                        # Windows service launcher
├── public/                          # Task pane UI (HTML, CSS, vanilla ES modules, icons)
├── scripts/                         # Setup, cert trust, diagnostics, autostart, packager
├── tests/                           # 14 test files — 259 automated tests
├── verification/v0.7.1/             # Latest release verification log
└── docs/
    ├── PROJECT_OVERVIEW.md          # HCI research, design evolution & engineering highlights
    ├── INSTALLATION_GUIDE.md        # Full setup, Outlook sideload, Graph & API guide
    ├── USER_GUIDE.md                # Operating manual & Chinese-to-English UI glossary
    ├── ARCHITECTURE_AND_SECURITY.md # System architecture, data flow & security model
    ├── CHANGELOG.md                 # Version history (v0.1.0 → v0.7.1)
    ├── HANDOFF_CN.txt               # Detailed Chinese handoff notes
    └── screenshots/                 # Sanitized UI screenshots
```

---

## 8. Team (CSC5056 Graduate Team 4)

Listed in alphabetical order:
- **Gong Bowen** (`226040582`)
- **Gu Yifan** (`226040173`)
- **Li Caiming** (`226040455`)
- **Li Yanhan** (`226040179`)
- **Ren Guanlin** (`226040264`)

Course: **CSC5056 Human–Computer Interaction** · The Chinese University of Hong Kong, Shenzhen (CUHK-Shenzhen), 2026.
