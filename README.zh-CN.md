# 优先助手（Priority Assistant）· Outlook 网页版加载项 (`v0.7.1`)

> **AI 提出建议，人类核查并做决定。**  
> 面向高校师生多角色邮件场景的可核查、用户可控人机协作 Outlook 网页版加载项（零第三方 npm 依赖，纯 Node.js 22 本地 HTTPS 网关）。

**语言：** [English (README.md)](README.md) | **简体中文**  
**文档导航：** [项目介绍与设计演进](docs/PROJECT_OVERVIEW.md) · [安装与配置指南](docs/INSTALLATION_GUIDE.md) · [使用手册与中英对照](docs/USER_GUIDE.md) · [系统架构与安全设计](docs/ARCHITECTURE_AND_SECURITY.md) · [版本演进记录](docs/CHANGELOG.md) · [交接原稿说明](docs/HANDOFF_CN.txt)

---

## 1. 项目简介与使用场景

高校学生、科研助理与教职人员常在同一邮箱内同时处理**课程作业、科研组会、求职实习与校园活动**。一封群发邮件往往包含面向不同角色的多项任务（例如“每组只需一名成员提交 ZIP”，或仅适用于实验室安全员的备案通知），仅靠通用 AI 摘要容易混淆**责任归属**、隐藏**日期来源**，并让用户担心纠错一次会影响后续重要邮件。

**优先助手**直接嵌入 [Outlook 网页版](https://outlook.cloud.microsoft/mail/) 的阅读侧栏，围绕三项核心原则设计：
1. **识别个人行动（Recognize）**：按用户自由输入的真实身份拆解邮件分工，将待办区分为「与我有关 / 归属待确认 / 其他角色参考」。
2. **先核查再决策（Verify）**：所有重要度与期限判断均附带**原文逐字依据**、明确扫描覆盖范围与四色+文字语义标记，支持一键「在 Outlook 定位原件」「复制依据原句」与「查看本地副本」。
3. **局部优先且可撤销（Control）**：发送模型分析前弹出**明示授权窗口**；纠错默认「仅保存本封」，只有主动进入「预演反馈规则」才可设定作用范围与有效期；「最近修改」保留最近 20 步撤销/重做且不抹去新同步的邮件。

---

## 2. 界面预览

### 独立三栏交互体验模式（`/?mode=demo`，免配置即可试用）
![三栏体验预览](docs/screenshots/00-desktop-demo-preview.jpg)

### Outlook 网页版真实运行界面（`v0.7.1`）
| 模型汇总与扫描覆盖 | 发送前明示授权弹窗 | 逐字原文依据与分工 |
| :---: | :---: | :---: |
| ![概览](docs/screenshots/01-overview-ai-summary.png) | ![授权弹窗](docs/screenshots/02-explicit-consent-gate.png) | ![原文依据](docs/screenshots/03-verbatim-evidence.png) |

| 待办行动归属筛选 | 自由输入身份（`v0.7.0`） | 单封优先纠错与规则预演 |
| :---: | :---: | :---: |
| ![待办归属](docs/screenshots/04-todo-ownership.png) | ![身份输入](docs/screenshots/05-freetext-roles.png) | ![单封纠错](docs/screenshots/06-local-first-correction.png) |

---

## 3. 快速上手（两种方式）

### 方式 A：10 秒本地交互体验（无需证书、无需 Outlook 账号、无需 API Key）

适合评审老师、TA 或开发者在 Windows / macOS / Linux 上快速验证全部交互流程：

```bash
node server.mjs
# 浏览器打开交互演示模式：
# http://127.0.0.1:3210/?mode=demo
```

- 演示模式使用独立本地存储与 6 封固定示例邮件，不会污染真实邮箱工作区。
- 也可直接访问 `http://127.0.0.1:3210/`，在「概览 → 邮件来源与导入」中导入本地 `.eml` 或 `.mbox` 历史邮件进行本地分类和核查。

### 方式 B：Windows 正式安装到 Outlook 网页版

运行环境要求：**Node.js 22+** 与 **PowerShell 7.6 LTS**（`pwsh`，Windows 自带 PowerShell 5.1 不支持所需证书 API）。本项目无第三方 npm 依赖，**无需 `npm install`**。

1. **生成本机 HTTPS 证书与 `.env`**：双击运行 `setup-outlook.cmd`（在 `certs/` 生成开发证书，不自动修改系统信任或 Outlook 账号）。
2. **显式信任本机开发根证书（仅当前 Windows 用户）**：
   ```powershell
   pwsh -NoProfile -File scripts/trust-outlook-certificate.ps1
   ```
   核对证书名称 `Priority Assistant Local Development CA` 与 SHA-1 指纹并粘贴确认。
3. **启动服务并运行只读诊断**：
   - 双击 `start.cmd` 保持本机服务运行（后台自启见 [安装与配置指南](docs/INSTALLATION_GUIDE.md)）。
   - 浏览器访问 `https://127.0.0.1:3210/` 确认无证书报错。
   - 执行诊断：`pwsh -NoProfile -File scripts/diagnose-outlook.ps1`。
4. **在 Outlook 网页版侧载加载项清单**：
   - 登录 [Outlook 网页版](https://outlook.cloud.microsoft/mail/) 后打开 `https://aka.ms/olksideload`。
   - 依次点击 **我的加载项 → 自定义加载项 → 添加自定义加载项 → 从文件添加**，选择项目根目录下的 `manifest.xml`。
   - 回到 Outlook 打开任意一封邮件，在邮件操作栏「应用 / Apps」中选择 **优先助手** 即可使用。

> 详细的 Microsoft Graph 整箱读取（设备码登录 + 60 秒增量同步）、OpenAI 兼容 Chat Completions 模型接口配置、90 天开发证书续期与完全卸载步骤，请查阅 **[docs/INSTALLATION_GUIDE.md](docs/INSTALLATION_GUIDE.md)**。

---

## 4. 核心功能与技术亮点（`v0.7.1`）

- **三种邮件来源**：Outlook 当前邮件（Office.js `ReadItem`）、Microsoft Graph 收件箱批量与 60 秒增量同步（只读 `Mail.Read` + Windows DPAPI 加密记住登录）、本地 `.eml`/`.mbox` 批量导入（按内容去重，单文件上限 50 MiB）。
- **自由输入身份 + 双端逐字防幻觉校验（`v0.7.0`）**：不再局限于预设选项，直接输入真实角色与任务需求；点击「从邮件推断身份」抽取样本后，**服务端与浏览器双重校验每条建议的逐字引句**，原文不存在的候选直接丢弃；支持「采用 / 不准确 / 改写成…」反馈并逐条撤销。
- **密钥状态透明与故障归类（`v0.7.1`）**：API Key 仅存本机服务端、永不回传前端，页面仅显示末 4 位与 SHA-256 指纹；新增「检查密钥」仅请求 `/models` 零生成核验，并准确区分 `401/403`（密钥被拒）、`404`（Base URL 缺 `/v1` 或模型不存在）与 `502/504`（网关超时）。
- **多窗格隔离与冲突检测（`v0.6.3`）**：同一浏览器多开 Outlook 窗格时使用 IndexedDB 按账号隔离并在并发编辑冲突时给出提示。
- **259 项自动化测试**：运行 `npm test` 约 6 秒覆盖分页同步、增量更新、限流重试、逐字校验、多窗格冲突与错误处理。

---

## 5. 安全与分发提醒

- **切勿**将 `.env`、`certs/`、`.local/`（含 `mail-session.dpapi` 续期凭据与日志）或真实邮箱截图提交到公开仓库；本项目 `.gitignore` 已默认屏蔽上述路径。
- 本机服务仅监听回环地址 `127.0.0.1:3210`，不向外部开放端口，且不请求发送、删除或移动邮件的写入权限。

---

## 6. 团队成员（CSC5056 Graduate Team 4）

按姓名字母顺序排列：
- **Gong Bowen**（226040582）
- **Gu Yifan**（226040173）
- **Li Caiming**（226040455）
- **Li Yanhan**（226040179）
- **Ren Guanlin**（226040264）

香港中文大学（深圳）CSC5056 Human–Computer Interaction 课程最终项目（2026）。
