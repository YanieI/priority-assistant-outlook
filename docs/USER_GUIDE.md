# User Guide & Bilingual UI Reference

**使用手册与中英文界面对照表**

Priority Assistant's interface is written in concise Chinese to match daily bilingual campus email workflows at CUHK-Shenzhen. This guide walks through every core workflow and maps every Chinese UI label to English for international users and reviewers.

---

## 1. Four-Tab Workspace Overview

| Tab (UI) | English Name | Primary Purpose |
| --- | --- | --- |
| **概览** | **Overview** | Daily AI/local summary, explicit scan coverage, today's confirmed actions, and focus emails |
| **分类** | **Categories** | Multi-faceted filtering (action state, action type, topic, received date, search) & batch correction |
| **待办** | **To-Do** | Persistent task list & hourly timeline, ownership filtering (`Mine` / `Pending Confirmation` / `Other Roles`), `.ics` export |
| **偏好** | **Preferences** | Free-text user identities + per-role goals, AI identity inference with verbatim verification, current focus, learned rules |

Top utility bar:
- **最近修改** (*Recent Changes*): Opens persistent 20-step Undo/Redo history.
- **帮助与快捷键** (*Help & Shortcuts*): Keyboard navigation and operational tips.
- **连接设置** (*Connection & API Settings*): Manage LLM API, `/models` keycheck, sample verification, and Microsoft Graph login.

---

## 2. Four-Color + Text Status Semantics

Color **never** carries meaning alone; every badge pairs a color dot with explicit Chinese text:

| Color | Chinese Label | English Meaning | Design Guardrail |
| :---: | --- | --- | --- |
| 🔴 Red | `现在看` / `紧急` | **Act Now** — confirmed action due today or overdue | Stays visible even if part of the mailbox was not scanned |
| 🟡 Amber | `需安排` | **Plan Soon** — clear deadline within the next 3 days | Importance (`★ 重点`) and urgency remain independent |
| 🟢 Green | `暂无迫近` / `暂无明确待办` | **Clear Today** — checked; no approaching action | Never implies the email is unimportant |
| ⚪ Gray | `待确认` / `日期待确认` | **Needs Confirmation** — ambiguous date, unclear role, or scan gap | Prevents false reassurance when dates or roles are vague |

---

## 3. Core End-to-End Workflows

### Workflow 1 · Getting an Overview & Understanding Coverage
1. Open **概览 (Overview)**.
2. Expand **邮件来源与导入 (Email Source & Import)** to choose your input:
   - **Outlook Current Email (`读取当前邮件`)** via Office.js inside Outlook Web;
   - **Connected Inbox (`读取收件箱`)** via Microsoft Graph (`最近 7 天`, `自选日期`, or `全部历史`);
   - **Import Historical Files (`导入历史邮件`)** for local `.eml` / `.mbox` files (up to 50 MiB each, auto-deduplicated).
3. Click **刷新汇总 (Refresh Summary)**. If an LLM is configured, review the **Consent Modal (`将当前邮件交给模型分析`)** showing exact email count, target URL, and model name, then click **发送并分析 (Send & Analyze)** or **取消 (Cancel)**.
4. Check the **检查范围 (Scan Coverage)** card to verify which dates were checked, how many emails reused cached analyses, and whether any interval remains unanalyzed.

### Workflow 2 · Verifying Evidence & Locating the Original Email
1. Click **判断依据 (Why Important / Evidence)** on any email card.
2. Inspect:
   - **重点判断来源**: Reasoning tied to your declared roles/focus;
   - **原文依据**: Highlighted verbatim quote from the source email;
   - **这封邮件的行动分工**: Individual actions split by role ownership.
3. Jump back to the original email:
   - Click **在 Outlook 核查原件 / 在 Outlook 定位原件** to open the real message in Outlook (automatically converts Graph Immutable IDs to EWS IDs inside Outlook).
   - Because Office.js does not support scrolling/highlighting inside received emails, click **复制依据原句 (Copy Quote)** and press `Ctrl+F` in Outlook, or click **查看本地副本 (View Local Copy)** to view highlighted evidence inside the add-in.

### Workflow 3 · Managing Tasks & Ownership Separation
1. Open **待办 (To-Do)**.
2. Toggle between **清单 (List)** and **时间线 (Timeline)** independently from status filters (**待处理 / 已完成 / 已忽略 / 全部**).
3. Use **行动归属 (Action Ownership)** to inspect:
   - **与我有关 (Mine)**: Confirmed personal obligations;
   - **归属待确认 (Pending Confirmation)**: Shared notices whose applicability depends on you (e.g., optional signup or *"one member per group"*); click **与我有关 (Claim as Mine)**, **标记完成 (Mark Complete)**, or **忽略事项 (Ignore)**;
   - **其他角色参考 (Other Roles)**: Actions clearly assigned to someone else.
4. Click **导出 .ics** to export confirmed tasks into your calendar app (explicit user import — never writes silently to Outlook Calendar).

### Workflow 4 · Local-First Corrections, Scoped Rule Preview & Undo
1. Click **纠正这封邮件 (Correct This Email)** on any email card.
2. Adjust personal focus, topic category, participation status, or individual split actions.
3. Choose the safe default **仅保存本封 (Save This Email Only)** — no other email or future rule is altered.
4. To generalize intentionally, click **保存本封并预演规则 (Save & Preview Rule)**:
   - Define topic keywords, required action, body condition, participant status, sender scope, recommendation, and optional **有效至 (Expiry Date)**;
   - Click **预演影响 (Preview Impact)** to inspect exact affected messages before saving.
5. Reverse any mistake anytime via **最近修改 (Recent Changes) → 撤销上次 (Undo)** or **重做 (Redo)**. Undo restores your edit without deleting newly synced emails.

### Workflow 5 · Free-Text Identities & Verbatim-Checked AI Inference (`v0.7.0`)
1. Open **偏好 (Preferences) → 身份背景 (Identity Background)**.
2. Type your real roles freely (e.g., `DDA5001 课程学生, AI 方向研究生`), separated by commas or Enter, and write role-specific task goals.
3. Click **从邮件推断身份 (Infer Identity from Emails)** to sample up to 16 emails:
   - Every candidate role must include a verbatim quote verified by **both server and browser**; ungrounded claims are discarded.
   - Recruitment/admissions notices are excluded from becoming user identities.
   - Use **采用 (Adopt)**, **不准确 (Inaccurate)**, or **改写成… (Rewrite as…)**; all feedback is stored locally, sent with future inferences, and individually undoable.

---

## 4. Quick Chinese → English UI Glossary

| Chinese UI Text | English Equivalent |
| --- | --- |
| `概览` / `分类` / `待办` / `偏好` | Overview / Categories / To-Do / Preferences |
| `刷新汇总` / `发送并分析` | Refresh Summary / Send & Analyze |
| `检查范围` / `可复用分析` | Scan Coverage / Reusable Cached Analysis |
| `判断依据` / `原文依据` | Why Important (Evidence) / Verbatim Quote |
| `在 Outlook 定位原件` / `复制依据原句` | Locate Original in Outlook / Copy Verbatim Quote |
| `纠正这封邮件` / `仅保存本封` | Correct This Email / Save This Email Only |
| `保存本封并预演规则` / `预演反馈规则` | Save & Preview Rule / Rule Impact Preview |
| `行动归属` (`与我有关` / `归属待确认` / `其他角色参考`) | Action Ownership (Mine / Pending Confirmation / Other Roles) |
| `身份背景` / `从邮件推断身份` | Identity Background / Infer Identity from Emails |
| `最近修改` (`撤销上次` / `重做`) | Recent Changes (Undo Last / Redo) |
| `连接设置` / `检查密钥` / `测试已保存接口` | Connection Settings / Check Key (`/models`) / Test Saved Endpoint |
| `本地规则` / `模型建议 · 请核查` | Local Rule Fallback / AI Suggestion · Please Verify |
