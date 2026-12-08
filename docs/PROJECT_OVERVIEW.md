# Project Overview · Priority Assistant (优先助手)

> **Course:** CSC5056 Human–Computer Interaction — Graduate Topic 4 (*Designing Human–AI Collaboration for Email*)  
> **Team:** Graduate Team 4 (Gong Bowen, Gu Yifan, Li Caiming, Li Yanhan, Ren Guanlin) · CUHK-Shenzhen

---

## 1. Problem Statement & Motivation

University students, research assistants, and teaching assistants process high-volume bilingual mailboxes that mix **coursework, research coordination, career recruiting, and campus announcements**. Reading a message does not guarantee recognizing the personal obligation buried inside it:

- **Mixed Roles in Shared Broadcasts:** One course announcement (*"Only one member per group submits the ZIP"*) or one campus-wide safety filing (*"2027 Lab Gas Filing Notice"*) means completely different duties for different recipients.
- **Hidden Evidence & Ambiguous Deadlines:** Generic AI summaries blend received timestamps, vague wording (*"soon"*, *"TBD"*), and hard deadlines into confident prose without showing the supporting sentence.
- **Fear of Silent Global Rules:** Users hesitate to correct AI mistakes when they cannot tell whether an edit affects only one email or silently reshapes future filtering.

---

## 2. Human-Centered Design Process

### Phase 1 · Needfinding & Synthesis (Assignment 1)
- Conducted **12 semi-structured interviews** across professional engineers/PMs (6) and university roles (6).
- Unpacked observations into **42 affinity cards**, consolidated into **6 thematic clusters**, **6 evidence-based insights**, and **2 core Points of View (POVs)**.
- Shifted the design focus from *"generic email overload"* to **verifiable human agency**:
  1. **Recognize:** Separate personal obligations from topical interest and FYI broadcasts.
  2. **Verify:** Anchor dates, priorities, and scan coverage to verbatim source evidence.
  3. **Control:** Keep corrections local by default, preview any learned rule before committing, and preserve persistent undo.

### Phase 2 · Concept Exploration, Prototyping & Evaluation (Assignment 2)
- **Divergent Ideation:** Compared *Concept 1 (Inline Explanation & Quick Correction)* vs. *Concept 2 (Role & Action Model)*. Selected **Concept 2** to represent independent role-scoped duties per email while integrating Concept 1's explanations and scope previews.
- **Modular Paper Prototype & Think-Aloud Testing:** Built a 6-sheet modular Outlook frame with swappable panels and ran Think-Aloud sessions with **2 graduate students** (an RA and a job-seeker) across simple, moderate, and complex flows. Testing proved that *relevance ≠ obligation*, *finding a time ≠ planning a day* (driving the hourly Timeline beside List), and *users must predict control effects before clicking*.
- **Mid-Fi 4-State Semantics:** Defined four color + text states so color never stands alone:
  - **Red (`现在看` / Act Now):** Confirmed action due today or overdue.
  - **Amber (`需安排` / Plan Soon):** Clear action due within 3 days.
  - **Green (`暂无迫近` / Clear Today):** Checked with no approaching action (never means unimportant).
  - **Gray (`待确认` / Needs Confirmation):** Uncertain role, missing date, or unread scan gap (prevents false reassurance).
- **5-Member Heuristic Evaluation & H11 Audit:** Independently logged **77 raw records**, merged into **29 candidates**, and retained **26 issues** (5 Severity-4, 10 Severity-3, 10 Severity-2, 1 Severity-1), plus an **H11 accessibility contrast check** (fixing 12px metadata contrast from `3.45:1` to `≥ 4.5:1`).
- **V1.9 High-Fidelity Refinement:** Made *This email only* the safe correction default, exposed save-time rule impact previews, and added persistent **Recent Changes** (20 steps, Undo/Redo).

---

## 3. From Prototype (`V1.9`) to Real Outlook Web Add-in (`v0.7.1`)

Implementing a real working Outlook Web Add-in required bridging four major gaps between a simulated Figma prototype and live email infrastructure:

| Dimension | V1.9 Prototype (Figma) | Real Outlook Add-in (`v0.7.1`) |
| --- | --- | --- |
| **Email Ingestion** | 6 static mock emails | Real Outlook `Office.js ReadItem` + Microsoft Graph read-only `Mail.Read` (60s delta sync, DPAPI session) + local `.eml`/`.mbox` batch import |
| **User Identity** | Fixed role checkboxes | **Free-text identity tags** + per-role task goals + optional AI identity inference with **dual server & client verbatim quote verification** (`v0.7.0`) |
| **Source Verification** | Simulated in-email DOM highlight | Adapted to Office.js read-only constraints via **Graph→EWS native open-original**, one-click **Copy Quote**, and highlighted local copy viewer |
| **AI & Reliability** | Simulated local rules | Zero-dependency Node.js 22 local HTTPS gateway, explicit pre-send consent modal, OpenAI-compatible Chat Completions / sandboxed `codex-local`, transparent local fallback, `/models` keycheck (`v0.7.1`), and **259 passing automated tests** |

---

## 4. Reflections, Current Limitations & Future Work

### Key Implementation Lessons
1. **Platform Constraints Reshape Verification:** Because Office.js exposes read-only message metadata/body without DOM highlight or scroll APIs in Outlook's reading pane, pairing native Outlook deep-links with one-click quote copy and a highlighted local viewer proved far more reliable than fragile DOM hacks.
2. **Refusing to Guess Builds Trust:** On generic campus broadcasts (*"Dear Students"*), our strict verbatim verifier intentionally declined to fabricate identity suggestions rather than hallucinate.
3. **Transparency Costs Latency & Cognitive Load:** Caching reusable per-email analyses, preserving instant local-first edits, and using progressive disclosure keep daily scanning calm.

### Long-Term Scaling Directions
Over months of sustained use, saved preference rules and inbox history grow—introducing latency and retrieval challenges. Our planned next iterations focus on two targeted upgrades:
1. **Scoped Preference Rule Retrieval:** Assign every rule a stable ID, owner, covered email scope, and expiry timestamp; on each incoming email, filter strictly to that user's active latest rules and retrieve only the top matching rules.
2. **Thread-Aware Multi-Month Recall:** Keep recent replies ready in fast cache, split older threads by topic with dates and original email links, combine lexical + semantic search, and check follow-up replies for rescheduled times so users can always open the source and verify directly.
3. **Hosted Multi-User Deployment & Longitudinal Field Study:** Transition from single-user local HTTPS (`127.0.0.1`) to hosted multi-user OAuth/HTTPS with opt-in calendar write, evaluated via a multi-week diary study on live university mailboxes.
