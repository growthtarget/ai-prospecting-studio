# Outreach Sequence Skill — Persona Mapper & Reply Handoff Playbook

**Owner:** Growth Target  
**Applies To:** Persona Mapper (`PersonaMapper.js`), Email Dispatch (`EmailSender.js`), and Deliverability Sync (`EmailEventsDeliverability.js`)  
**Scope:** B2B First-Touch Drafting, Multi-Step Follow-Up Draft Rules, and Reply Evaluation

---

## 1. Core Guardrails (Non-Negotiable Rules)

1. **Draft-Only Policy (All Emails Drafted — Never Auto-Sent):**
   * **Email 1, Email 2, and Email 3** are **always** created as drafts (`Drafts Only`) for human review and manual sending—never auto-sent.
   * No follow-up draft (Email 2 or Email 3) may be created until the prior email has been sent manually, confirmed as `Sent` by Deliverability Sync (`EmailEvents`), and its `Next Follow-Up Due` date has arrived with no reply, opt-out, or bounce.
2. **Evidence-Grounded Truth Only:**
   * Cite only verified facts from `Company Intelligence` (`Business Triggers`, `Company Opportunity`, `Evidence URLs`, `Company Score Rationale`), `Research Evidence`, and `Persona Leads` (`Signal`, `Evidence URL`).
   * **Never** copy missing sentinels (`Not found`, `Unknown`, `N/A`), unverified guesses, or template placeholders (`[Company]`, `[Name]`) into outreach copy.
   * When no usable company-specific evidence exists, **never** invent a company trigger—switch cleanly to the **Generic Campaign Email** path (Section 2B).
3. **Neutral Reply Handling (No Premature "Sales Qualified" Tag):**
   * Prospect replies vary widely (curiosity, questions, referrals, out-of-office, soft declines, opt-outs).
   * Never automatically mark a reply as `"Sales Qualified"`. Evaluate the reply against Section 5 first, stop or pause the sequence appropriately, and hand over to the human user with the exact reply context so the user assesses interest and books an appointment.
4. **Compliance & Respectful Outreach:**
   * Include or preserve the client-scoped CASL / CAN-SPAM / GDPR identification and opt-out footer (`EmailDispatchers.js`).
   * Honor active suppression rules (`Lists & Settings`) and the 90-day email verification TTL before every draft or follow-up.

---

## 2. Email 1 Rules (Evidence-Grounded vs. Generic Campaign Email)

Before writing Email 1, check whether **usable company-specific evidence** exists for the target account and persona:
* **Usable evidence exists** if at least one of these is present and grounded (not `'Not found'`, `'Unknown'`, or `'N/A'`):
  * Company-specific `Business Triggers` or `Research Evidence` snippets tied to a verified URL, OR
  * A verified persona-level `Signal` backed by an `Evidence URL` / `LinkedIn URL`.
* **No usable evidence exists** if company triggers, research snippets, and persona signals are all missing/`'Not found'`/`'Unknown'`.

### Path A — When Usable Company-Specific Evidence Exists
* **Subject (3–6 words):** Plain, specific, lowercase/sentence-case subject referencing the real company context or role priority (no spammy punctuation, no `"Re:"` fake threads).
* **Opening Hook (1–2 sentences):** Mention the specific verified trigger, announcement, hiring signal, or operational disclosure from the cited evidence—naturally, without robotic `"I saw on your website URL..."` phrasing.
* **Value Bridge (1–2 sentences):** Connect that verified context to the campaign's `Manual Business Needs & Triggers` and `Campaign Focus` in terms relevant to the recipient's `Title` and `Persona Type`.
* **CTA (1 sentence):** Use the campaign's `Email CTA` (with `{{company}}` and `{{industry}}` filled) or a low-friction, role-appropriate ask (see Section 4).
* **Length:** **80–130 words** (strictly under 150 words). Plain text, 2–4 short paragraphs.

### Path B — When No Usable Company-Specific Evidence Exists (Generic Campaign Email)
* **Strict Rule:** Do **not** fabricate company-specific projects, pain points, or triggers.
* **Subject (3–6 words):** Concise, industry- or role-relevant subject drawn strictly from the campaign's `Campaign Focus` and `Manual Business Needs & Triggers`.
* **Opening (1 sentence):** Honest, peer-to-peer opener acknowledging their role (`Title`) and sector (`Industry`, only if known—otherwise omit industry) without pretending to know internal company initiatives.
* **Value Bridge (1–2 sentences):** State concisely what problem the client helps solve based strictly on `Manual Business Needs & Triggers` and `Campaign Focus`.
* **CTA (1 sentence):** Use the campaign's `Email CTA` or a soft relevance check (e.g., asking if this priority is on their team's radar this quarter).
* **Length:** **70–115 words**. Plain text, short scannable paragraphs.

---

## 3. Sequence Structure, Timing & Email Count

**Maximum Emails Per Prospect:** **3 Emails Total** (stops immediately on reply/interest, soft decline, opt-out, or bounce—never continue past Email 3 if unanswered).

| Step | Trigger & Timing | Purpose & Content Guidelines | Word Target |
| :--- | :--- | :--- | :--- |
| **Email 1 (First Touch)** | **Always Drafted (`Drafts Only`).** User reviews & sends manually from mailbox. Sync confirms `Sent`. | Path A (Evidence-Grounded) or Path B (Generic Campaign Email). Introduces core problem/value + low-friction CTA. | 70–130 words |
| **Email 2 (Follow-Up 1)** | **Drafted Only — 5 business days after Email 1 `Sent`** *(or after OOO pause date; only if no reply, decline, opt-out, or bounce)*. | Created as a draft using `Re: <Email 1 Subject>` *(subject-matched for Gmail/M365/Relay v2.4 compatibility without requiring a relay upgrade)*. Do **not** repeat Email 1 word-for-word. Shares one fresh angle tailored to `Persona Type` (risk/outcome for Economic Buyer, workflow relief for Key Decision Maker, integration/low lift for Technical Evaluator) + soft CTA. | 60–90 words |
| **Email 3 (Final Email)** | **Drafted Only — 7 business days after Email 2 `Sent`** *(or after OOO pause date; only if still no response, decline, opt-out, or bounce)*. | Polite close-the-loop draft using `Re: <Email 1 Subject>`. Acknowledges they are likely focused elsewhere, leaves a clear 1-line summary of when teams reach out, and gives an easy, respectful close. No guilt-tripping. | 45–70 words |

---

## 4. Tailoring Subject, Body & CTA by Customer Profile

Adapt tone, angle, and CTA to the prospect's profile fields (`Persona Type`, `Title`, `Industry`, `Company Size`):

### A. By Persona Type
| Persona Type | Primary Care-About | Body Framing | Recommended CTA Style |
| :--- | :--- | :--- | :--- |
| **Economic Buyer** *(VP, SVP, C-Suite, Head of Dept)* | Business risk, compliance exposure, time/cost drag, strategic visibility | Lead with business outcome and risk reduction; avoid technical implementation jargon. | **Value / Peer Example:** *"Open to seeing a brief 1-page example of how peer {{industry}} teams handle this?"* |
| **Key Decision Maker** *(Director, Senior Manager, Team Lead)* | Team bandwidth, manual spreadsheets/follow-ups, audit bottlenecks | Highlight practical workflow relief and eliminating manual coordination overhead. | **Soft Curiosity / Walkthrough:** *"Worth sharing a quick 2-minute overview tailored to {{company}}?"* |
| **Technical Evaluator** *(Manager, Architect, Systems/Data Lead)* | Data accuracy, auditability, integration effort, security | Emphasize clean data structure, workflow integration, and low lift for internal teams. | **Capability Check:** *"Happy to share how this fits alongside existing reporting tools—useful to compare notes?"* |

### B. By Company Size & Industry
* **Mid-Market (`10–250` employees):** Direct, practical, speed-and-simplicity framing; emphasize avoiding heavy overhead or extra headcount.
* **Enterprise (`250–1000+` employees):** Specific functional scope (division/team/reporting cycle); allow routing/referral CTA (*"Are you the right person overseeing this at {{company}}, or should I connect with someone else on your team?"*).
* **Known Industry (`Industry` ≠ `Not found`):** Reference the sector naturally once; if `Industry` is `'Not found'`, keep phrasing sector-neutral without guessing.

---

## 5. Response Evaluation & Stop-Workflow Instructions

When Deliverability Sync detects an incoming message from a tracked prospect, evaluate the **newly written reply text only** (ignoring quoted original copy and opt-out footers) before deciding whether to stop the sequence and notify the user:

| Reply Category | Example Signals | Sequence Action | Queue / Event Status | User Notification |
| :--- | :--- | :--- | :--- | :--- |
| **1. Direct Reply / Interest / Question** | *"Tell me more"*, *"Send the 1-pager"*, *"What does pricing look like?"*, *"Let's chat next week"* | **STOP sequence immediately** (no further follow-up drafts). | `Stopped — Replied (Action Needed)` | **Notify user via sync digest** with prospect email, campaign, and reply snippet so user assesses interest and books an appointment manually. |
| **2. Timing / Future Deferral** | *"Busy until Q3"*, *"Reach back out in September"*, *"Not a priority right now, maybe later"* | **STOP sequence immediately.** | `Stopped — Deferred` | **Notify user via sync digest** with reply snippet so user can log a manual reminder if worthwhile. |
| **3. Internal Referral** | *"I don't handle this—reach out to Sarah Smith (sarah@...)"* | **STOP sequence for this contact.** | `Stopped — Referral` | **Notify user via sync digest** with reply snippet for optional review & new outreach. |
| **4. Out-of-Office / Auto-Reply (OOO)** | *"Out of office until Jan 12"*, *"Automatic reply: on annual leave"* | **DO NOT stop permanently.** Pause next follow-up until return date (+2 business days) or standard +7d delay. | `Paused (Out of Office)` | **No escalation alert needed** (routine OOO). |
| **5. Soft Decline (No Interest)** | *"Not interested"*, *"No thanks, we already have a tool"*, *"We handle this in-house"* | **STOP sequence immediately.** Do not draft Email 2 or Email 3. | `Closed — Not Interested` | **Optional / quiet log only** (no appointment action needed). |
| **6. Opt-Out / Unsubscribe** | *"Unsubscribe"*, *"Opt out"*, *"Remove me from your list"*, *"Stop emailing me"* | **STOP sequence immediately** and auto-suppress email into `Lists & Settings` (`Suppression - Opt-Out Email`, client-scoped). | `Suppressed - Opt-Out` | Logged cleanly; zero further outreach permitted. |
| **7. Hard Bounce (SMTP 5xx)** | `550 5.1.1 User unknown`, `Recipient not found` | **STOP sequence immediately** and auto-suppress email into `Lists & Settings` (`Suppression - Email`). | `Suppressed - Hard Bounce` | Logged in `EmailEvents` & `Email Deliverability`. |

---

## 6. Runtime Integration Architecture (How Scripts Execute This Skill)

Google Apps Script cannot read local repository `.md` files at runtime, so this document is the master rulebook enforced directly across three scripts:

* **`PersonaMapper.js` (Email 1 Drafting):**
  * Embeds Sections 1, 2, and 4 inside `buildPersonaMapperPrompt_()`, `hasUsableEvidenceForEmail_()`, and `buildGenericCampaignEmail1_()`.
  * Stages every new lead at `Sequence Step = 0` / `Draft Only (Awaiting Email 1)` using Path A (cited evidence) or Path B (generic campaign email).
* **`EmailEventsDeliverability.js` (Sync, Status Tracking & Reply Evaluation):**
  * Updates `Prospect Review Queue` trailing columns **`AY:BB`** (`Sequence Step`, `Sequence Status`, `Next Follow-Up Due`, `Reply / Sequence Note`) on every sync.
  * Detects manual sends (`0 → 1 → 2 → 3`), sets `Active (Next Due)` (`+5` business days for Email 2, `+7` business days for Email 3) or `Completed (3/3 Sent)`, pauses Out-of-Office replies (`Paused (Out of Office)`, return date `+2` business days or `+7` days), classifies all replies per Section 5, auto-suppresses hard bounces/opt-outs, and sends one neutral digest email per client when action is needed.
* **`EmailSender.js` (Drafts-Only Follow-Up Execution):**
  * Runs **both** Email 1 drafts and due Email 2 / Email 3 follow-up drafts inside **`createGmailDraftsForApprovedProspects()`** (`Drafts Only` — **never auto-sends**), using `Re: <Email 1 Subject>` and `$0.00` template copy matching Sections 3 & 4 while re-checking suppressions, 90-day email verification TTL, batch lease, and CASL footers.
  * `sendApprovedOutreachEmails()` stays strictly a manual menu action requiring explicit confirmation and never touches already-sent follow-up sequence rows.