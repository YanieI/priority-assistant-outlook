# Installation, Outlook Sideloading & Configuration Guide

**安装、Outlook 网页版侧载与接口配置指南（Windows + Outlook on the Web）**

---

## 1. Prerequisites / 环境要求

| Mode | Required Software | Notes |
| --- | --- | --- |
| **Demo Mode (`/?mode=demo`)** | **Node.js 22+ LTS** ([Download](https://nodejs.org/en/download)) | Works on Windows, macOS, and Linux. Zero npm packages — **no `npm install`**. |
| **Full Outlook Web Add-in** | **Node.js 22+ LTS** + **PowerShell 7.6 LTS** ([Install Guide](https://learn.microsoft.com/en-us/powershell/scripting/install/install-powershell-on-windows)) | Windows built-in PowerShell 5.1 (and early 7.0/7.1) lacks the certificate APIs needed by `prepare-outlook.ps1`. |

Verify in a fresh terminal:
```powershell
node --version   # Expect v22.x or newer
pwsh --version   # Expect 7.6.x or newer (for Outlook HTTPS setup)
```

---

## 2. Step-by-Step Windows Installation for Outlook Web

> **Important:** Extract the entire repository to a permanent folder (e.g., `C:\Tools\priority-assistant`). Do **not** run `.cmd` scripts directly from a compressed ZIP preview window.

### Step 1 · Generate Local HTTPS Certificates & `.env`
Double-click `setup-outlook.cmd` (or run `pwsh -NoProfile -File scripts/prepare-outlook.ps1`).
- Generates a 90-day local development CA and `127.0.0.1` TLS certificate inside `certs/`.
- Creates `.env` from `.env.example` (preserving any existing model/Graph configuration).
- Does **not** automatically trust any certificate or alter your Outlook account.

### Step 2 · Explicitly Trust the Local CA (Current User Only)
Inspect `certs/certificate-info.json` and `scripts/trust-outlook-certificate.ps1`, then run:
```powershell
pwsh -NoProfile -File scripts/trust-outlook-certificate.ps1
```
- The script displays the certificate name (`Priority Assistant Local Development CA`), expiry date, and SHA-1 thumbprint.
- Paste the exact matching SHA-1 thumbprint to confirm adding this public CA certificate to the Windows **CurrentUser** Trusted Root store only (never LocalMachine).

### Step 3 · Start the Local Service & Verify HTTPS
- Double-click `start.cmd` (keep the console open while using the add-in).
- Visit `https://127.0.0.1:3210/` in Edge or Chrome and confirm **no certificate error appears** (never bypass browser warnings).
- Run read-only diagnostics:
  ```powershell
  pwsh -NoProfile -File scripts/diagnose-outlook.ps1
  ```

### Step 4 · Sideload `manifest.xml` in Outlook Web
1. Sign in to [Outlook on the Web](https://outlook.cloud.microsoft/mail/) in the same browser.
2. Open the Microsoft sideload page: `https://aka.ms/olksideload`.
3. Navigate to **My add-ins (`我的加载项`) → Custom Addins (`自定义加载项`) → Add a custom add-in → Add from file (`从文件添加`)**.
4. Select `manifest.xml` from this repository folder (upload the `.xml` file, **not** a `.zip`), review the `ReadItem` permission, and confirm.
5. Return to [Outlook Web](https://outlook.cloud.microsoft/mail/), open any message, click **Apps (`应用`)** in the message action bar, and select **优先助手 (Priority Assistant)**.

> If the "Custom Addins" tab is hidden or rejected, your organization's Exchange administrator may restrict user sideloading.

### Optional · Background Launch & Windows Login Auto-Start
```powershell
# Launch immediately in the background (logs written to .local/)
pwsh -NoProfile -File scripts/start-background.ps1

# Enable auto-start on Windows login (CurrentUser shortcut, no admin required)
pwsh -NoProfile -File scripts/set-autostart.ps1

# Disable auto-start
pwsh -NoProfile -File scripts/set-autostart.ps1 -Disable
```

---

## 3. Configuring an LLM API Provider (Optional)

Priority Assistant works offline with local rules (`本地规则`) when no model is configured. To enable AI summarization, action splitting, and identity inference:

1. Click **Connection & API Settings (`连接设置`)** in the top-right header (or edit `.env` and restart `start.cmd`).
2. Enter any **OpenAI-compatible Chat Completions** endpoint:
   ```dotenv
   MODEL_BASE_URL=https://your-model-provider.example/v1
   MODEL_NAME=your-model-name
   MODEL_API_KEY=your-api-key
   ```
   - `server.mjs` appends `/chat/completions` automatically when not already present.
   - Keys are saved only to local `.env` and are **never sent back to the browser**. After saving, the input box intentionally stays empty; status displays only the last 4 characters, key length, and 10-char SHA-256 fingerprint.
3. Verify safely in order:
   - **Check Key (`检查密钥`)**: Calls `/models` only (zero text generation, near-zero cost) to verify key acceptance and separate `401/403` (rejected key) from `404` (missing `/v1` or unsupported `/models`) and `502/504` (provider/gateway timeout).
   - **Test Saved Endpoint (`测试已保存接口`)**: Sends a single short test message.
   - **Verify Role Analysis with Sample Email (`用示例邮件验证角色分析`)**: Checks structured action splitting without touching real emails.

*(Optional local Codex bridge: if you run Codex CLI locally, `.env.example` documents `MODEL_PROVIDER=codex` and `CODEX_BRIDGE_EXECUTABLE`; Priority Assistant invokes it in `--sandbox read-only` with all shell/file/web tools disabled.)*

---

## 4. Connecting Full Inbox Sync via Microsoft Graph (Optional)

Reading the active email uses Office.js (`ReadItem`) and requires **no Entra app**. To scan/sync your entire Outlook Inbox across 7 days, custom dates, or full history (60-second delta polling):

1. Open [Microsoft Entra Admin Center](https://entra.microsoft.com/) → **Identity → Applications → App registrations → New registration**.
   - Choose the account type matching your target mailbox (single-tenant university directory, multi-tenant, or personal Microsoft accounts).
   - Copy the **Application (client) ID** and **Directory (tenant) ID**.
2. Under **Authentication → Advanced settings**, set **Allow public client flows (`允许公共客户端流`)** to **Yes** and save. *(Device Code flow requires NO client secret and NO redirect URI.)*
3. Under **API permissions → Add a permission → Microsoft Graph → Delegated permissions**, add:
   - `User.Read` (identify active account)
   - `Mail.Read` (read-only inbox body access — no send/delete/move rights)
   - `offline_access` (token refresh & optional encrypted remember-login)
4. In the add-in's **Connection Settings (`连接设置`)**, enter your **Client ID** and **Tenant ID** (`common` / `organizations` / tenant GUID) and save.
5. Click **Connect Mailbox (`连接邮箱`)**, enter the displayed Device Code on Microsoft's sign-in page, and approve access.
6. *(Optional)* Set `MAIL_REMEMBER_LOGIN=true` in `.env` to persist refresh credentials encrypted via **Windows DPAPI (`CurrentUser`)** in `.local/mail-session.dpapi`.

---

## 5. 90-Day Certificate Renewal & Clean Uninstall

### Renewing the 90-Day Dev Certificate
Development certificates expire after 90 days (re-running `setup-outlook.cmd` within 7 days of expiry warns rather than silently overwriting):
1. Stop `start.cmd` and record the old `thumbprint` from `certs/certificate-info.json`.
2. Open `certmgr.msc` → **Trusted Root Certification Authorities → Certificates**, match the **exact thumbprint**, and delete only that `Priority Assistant Local Development CA` entry.
3. Rename `certs/` to a dated backup (never distribute it), run `setup-outlook.cmd`, trust the **new** thumbprint via `scripts/trust-outlook-certificate.ps1`, and restart `start.cmd`.

### Complete Uninstall
1. Remove **优先助手** inside Outlook → **My add-ins**.
2. Stop the local service (and run `scripts/set-autostart.ps1 -Disable` if enabled).
3. Remove the single matching thumbprint entry from `certmgr.msc` (CurrentUser store).
4. Delete the extracted project directory (including `.env`, `certs/`, and `.local/`).

---

## 6. Quick Troubleshooting

| Symptom | Likely Cause | Fix |
| --- | --- | --- |
| `EADDRINUSE` on port 3210 | Another instance is already running | Close the existing `start.cmd` window or check background Node processes. |
| Browser shows certificate warning | CA certificate not yet trusted in CurrentUser store | Run `pwsh -NoProfile -File scripts/trust-outlook-certificate.ps1` and restart the browser. |
| `HTTP 404` on AI analysis | `MODEL_BASE_URL` missing `/v1` or wrong model name | Check Base URL ends with `/v1` (e.g., `https://api.example.com/v1`) and verify model ID. |
| `HTTP 502` / `504` on AI analysis | Upstream LLM provider or proxy gateway timeout | Not a broken API key — run **Check Key (`检查密钥`)** or reduce the date range in Overview. |
| Outlook add-in doesn't appear | Sideload blocked by org policy or page needs refresh | Refresh Outlook Web; test `https://127.0.0.1:3210/?mode=demo` to isolate local service vs. tenant policy. |
