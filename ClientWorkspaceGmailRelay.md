# Client Google Workspace Gmail Relay — Setup & Upgrade Guide (v2.4)

> **Who uses which part?**
> * **Part A (Client Instructions):** Send this section to your client (or walk through it together on a 10-minute screen share). Your client keeps full ownership of their mailbox and never shares their Google password.
> * **Parts B & C (Agency Internal Checklist):** For you only inside **AI Prospecting Studio**. Never share your master Google Sheet or master Apps Script access with external clients.

---

## PART A — FOR THE CLIENT: Connect Your Google Workspace Mailbox (10 Minutes)

### Why this is safe
This small script lives inside **your own** Google account. It only lets the prospecting system create drafts, send approved campaign emails from your mailbox, and check for bounces or replies from campaign contacts—protected by a private passphrase (`RELAY_SECRET`) that you control. It never exposes your Google password or unrelated inbox threads.

### Step 1: Sign in to the Right Google Account
1. Open a **dedicated Chrome profile** or **Incognito window** (this prevents Google from mixing up personal and work Gmail accounts).
2. Sign in with the exact Google Workspace email address that will send outreach (for example: `email@clientdomain.com`).

### Step 2: Open or Create the Apps Script Project
1. Go to **[https://script.google.com](https://script.google.com)**.
2. **If setting up for the first time:** Click **New project** (top-left), click the title (`Untitled project`), and rename it to:
   `<ClientName> Gmail Relay`
3. **If upgrading an existing relay:** Open your existing `<ClientName> Gmail Relay` project.

### Step 3: Paste the Relay Code (`v2.4`)
1. Delete all existing code inside `Code.gs`.
2. Paste the complete **`ClientGmailRelay.gs` (v2.4)** code provided by your agency (make sure no plain-text instructions are pasted above the opening `/**` comment block).
3. Click **Save** (`Ctrl + S` on Windows / `Cmd + S` on Mac).

### Step 4: Set Your Private Passphrase (`RELAY_SECRET`)
1. On the left sidebar, click **Project Settings** (the gear icon ⚙️).
2. Scroll down to **Script Properties** and click **Add script property** *(if upgrading, verify your existing `RELAY_SECRET` is still there)*:
   * **Property:** `RELAY_SECRET`
   * **Value:** Create a strong random passphrase — **minimum 16 characters** (`32+` recommended), for example:
     `clientname-relay-9f8e7d6c5b4a3210-secure`
   * *(Important: Do not use placeholder text like `PASTE_...`, `Protected`, or `Configured in Script Properties` — the relay will reject placeholders.)*
3. Click **Save script properties** and copy this passphrase temporarily for Step 7.

### Step 5: Authorize Gmail Permissions
1. Return to the **Editor** (`< >` icon on the left sidebar).
2. In the top toolbar dropdown (next to **Debug**), select **`authorizeRelayPermissions`** and click **Run**.
3. When Google asks for permission:
   * Select your Workspace account (`email@clientdomain.com`).
   * If you see an *"App isn't verified"* screen (normal for your own private script), click **Advanced** → **Go to `<ClientName> Gmail Relay` (unsafe)** → **Allow**.
4. Confirm the **Execution log** at the bottom says:
   `Gmail Draft, Alias, Send & Deliverability Read permissions authorized for: email@clientdomain.com`

### Step 6: Deploy (or Publish New Version) as a Web App
* **If this is a first-time setup:**
  1. Click **Deploy** → **New deployment** (top-right).
  2. Next to **Select type**, click the gear icon ⚙️ and choose **Web app**.
  3. Fill in:
     * **Description:** `v2.4 Relay`
     * **Execute as:** **Me (`email@clientdomain.com`)** *(so drafts, sends, and bounce/reply checks run inside your mailbox)*
     * **Who has access:** **Anyone** *(required so the prospecting server can connect over HTTPS using your `RELAY_SECRET`)*
  4. Click **Deploy** and copy the **Web app URL** (starts with `https://script.google.com/macros/s/.../exec`).

* **If upgrading an existing deployment (keeps the exact same `/exec` URL):**
  1. Click **Deploy** → **Manage deployments**.
  2. Click the **Edit** (pencil icon ✏️) on your active Web app deployment.
  3. Change **Version** to **New version** and set **Description** to `v2.4 Relay`.
  4. Click **Deploy**. *(Important: simply clicking Save in the Editor does NOT update the live Web app until you publish a **New version** here!)*

*(Optional quick check: Opening the `/exec` URL in your browser should show `"ok": true, "service": "Client Gmail Relay (v2.4)"`.)*

### Step 7: Send These 2 Items Securely to Your Agency
Share only these two items securely (ideally via a password manager or encrypted message—avoid sending secrets over unencrypted email if possible):
1. **The Web app `/exec` URL** (from Step 6)
2. **The `RELAY_SECRET` passphrase** (from Step 4)

*(Note: If you want to send from an alternate alias on your Workspace account rather than your main inbox, make sure that alias is already verified under **Gmail Settings → Accounts → Send mail as**.)*

---

## PART B — AGENCY INTERNAL: Connect the Relay in AI Prospecting Studio

### 1. Ensure the Client Exists & Is Active
1. Open your master Google Sheet (**AI Prospecting Studio**) in a dedicated agency Chrome profile.
2. Open **🎯 AI Prospecting Studio → 🚀 Open Campaign Control Panel**.
3. Under **Client / Owner**, select the client (or add them via **`[ + Add New Client... ]`**). Confirm their status in **`Lists & Settings`** is **`Active`**.

### 2. Add Client-Isolated Keys in Master Script Properties
1. In your master Google Sheet, open **Extensions → Apps Script**.
2. Click **Project Settings (⚙️) → Script Properties → Edit script properties**.
3. Replace `<CLIENTNAME>` with the uppercase underscore version of the client's name from `Lists & Settings` (for example, `Acme Corp` → `CLIENT_ACME_CORP_`):

| Property | Value |
| :--- | :--- |
| `CLIENT_<CLIENTNAME>_GMAIL_RELAY_URL` | The client's Web app `/exec` URL (`https://script.google.com/macros/s/.../exec`) |
| `CLIENT_<CLIENTNAME>_GMAIL_RELAY_SECRET` | The exact same `RELAY_SECRET` passphrase set in Part A |
| `CLIENT_<CLIENTNAME>_CASL_MAILING_ADDRESS` *(Optional)* | Client's physical business mailing address for the CASL opt-out footer (if different from agency default) |

4. Click **Save script properties**.

> **Security Reminder:** Keep all `RELAY_SECRET`, `CLIENT_*`, and API keys strictly inside **Script Properties** (never plain text in Google Sheets cells), and restrict **Editor** access on your master Google Sheet strictly to trusted agency administrators (because Sheet Editors can open Apps Script and view Script Properties).

### 3. Configure the Client's Campaign & Run `$0.00` Audit
1. Return to the spreadsheet and open **🎯 AI Prospecting Studio → 🚀 Open Campaign Control Panel**.
2. Select the client under **Client / Owner**, then select (or create) their campaign.
   * Check the **`Agent Settings`** tab: `CLIENT_<CLIENTNAME>_GMAIL_RELAY_URL` should show **`Configured in Script Properties (Protected)`** *(if only one of `_URL` or `_SECRET` is set, it shows incomplete/missing)*.
3. In **Section 5 (`5. Search, B2B DB, Verifier & Sender`)**:
   * **Email Sender Provider (`Email Dispatch Channel`):** Choose **`Workspace Gmail (Drafts Only)`** *(recommended—and note that Email 1, Email 2, and Email 3 follow-up drafts always use **Drafts Only** regardless, never auto-sending)*. Leave **Email Sender Endpoint / Campaign ID** blank.
   * **Sender Email / Mailbox & Reply-To Email Address:** Enter `email@clientdomain.com` *(if using a different alias, confirm it is verified in the client's Gmail Settings; otherwise `v2.4` safely falls back to the primary mailbox during draft creation)*.
4. Click **💾 Save Campaign Settings**.
5. Click **🩺 Test Connections & Budget ($0.00 Dry-Run)** and confirm the Relay & Sender checks pass before running outreach.

---

## PART C — AGENCY INTERNAL: Test Drafts, Follow-Up Sequence & Deliverability

### 1. Test Safe Review Drafts First (Email 1 + Due Follow-Ups)
1. In **`Prospect Review Queue`** (`54` columns `A:BB`), mark 1–2 test prospect rows as **`Approved`** (using **✅ Approve Selected Prospect**).
   * Confirm `Send Status` is **`Queued`** (or `Draft Failed`), `Business Email` is verified (`valid`/`risky`/`catch-all` — not `unverified` or `invalid`), and `Email Verification Date` is within **90 days** (`EmailSender.js` pauses unverified rows with `"Verification Required"` and stale rows with `"Verification expired (>90 days) — re-verify email first"`).
2. Click **🎯 AI Prospecting Studio → 📝 Create Outreach Drafts (Safe Review)** and confirm.
3. Verify in **`Prospect Review Queue`**:
   * **Send Status:** `Draft Created in Gmail`
   * **Dispatch Mode (Col AT):** `Workspace Gmail (Drafts Only)`
   * **Thread / Message ID (Col AU):** Populated with the client Relay's `draftId`
   * **Draft Created At (Col AV):** ISO timestamp (`yyyy-mm-dd hh:mm:ss`) recorded
   * **Sequence Columns (`AY:BB`):** `Sequence Step` = `0`, `Sequence Status` = `Draft Only (Awaiting Email 1)`
   * **Send Error:** Blank/cleared
4. Have the client check `email@clientdomain.com` → **Gmail → Drafts** to verify the subject, body, Sender Display Name, Reply-To, and CASL opt-out footer look right, then send **Email 1** manually from Gmail.
5. Once **Deliverability Sync** detects Email 1 was sent manually, `AY:BB` updates to `Sequence Step = 1`, `Active (Next Due)`, and `Next Follow-Up Due` (`+5` business days). When that due date arrives (with no reply, decline, opt-out, or bounce), clicking **📝 Create Outreach Drafts (Safe Review)** creates **Email 2** (and later **Email 3**, `+7` business days after Email 2 `Sent`) as safe Gmail Drafts using `Re: <Email 1 Subject>` (`v2.4` requires no upgrade).

### 2. Optional Manual Direct Send & Duplicate-Send Protection
* If a campaign explicitly uses `Workspace Gmail (Direct Send)` via the manual **✉️ Send Approved Outreach Emails** menu button (with explicit confirmation):
  * Only **Email 1** `Queued` rows are touched (never `Sent` follow-up rows).
  * Normal sends log **`Sent`** inline in **`EmailEvents`** (outside `ScriptLock`) with the captured `Message-ID` / `draftId`, record `Sent At` (`yyyy-mm-dd hh:mm:ss`), and enforce per-client `DAILY_SEND_LIMIT` (`25`/day default) and client-scoped suppression checks.
  * **Built-in `v2.4` + `EmailSender.js` / `EmailDispatchers.js` Safety:**
    * `ClientGmailRelay.gs` strictly separates draft creation from `.send()`. Alias fallback only runs pre-send; if `.send()` throws an unexpected error, the relay returns `ambiguous: true` without retrying internally.
    * `EmailSender.js` coordinates batches with a `90s` `OUTREACH_BATCH_LEASE` and writes a pre-dispatch `OUTREACH_INFLIGHT_RESERVATION` before calling `EmailDispatchers.js` (`45s` HTTP timeout). Definite pre-send rejections mark `Draft Failed`; ambiguous errors leave `Send Status` untouched and write **`DO NOT AUTO-RETRY:`** to `Send Error`.

### 3. Verify Deliverability Sync, OOO Pauses & Reply Classification (`v2.4`)
1. Confirm **🎯 AI Prospecting Studio → ⏱️ Enable Hourly Deliverability Sync** is active *(or run **🔄 Sync Email Deliverability Events** from the menu / **⚡ Sync Events** in Control Panel Section 6 on demand)*.
2. Confirm **`EmailEvents`**, **`Prospect Review Queue` (`AY:BB`)**, and **`Email Deliverability`** track:
   * **Manual Draft Sends & Multi-Page Polling:** Drafts sent manually from the client's Gmail Drafts folder are detected via `GmailApp.getDrafts()` (no 50-draft cap), promoted to `Sent` in `Prospect Review Queue`, advance `Sequence Step` (`0 → 1 → 2 → 3`), schedule `Next Follow-Up Due` (`+5` / `+7` business days) or `Completed (3/3 Sent)`, and log `Sent` in `EmailEvents`. `EmailEventsDeliverability.js` polls the relay with a `30s` HTTP timeout and paginates `partial` / `nextCursor` responses (up to `10` pages per sync, saving a `2`-hour resume cursor if paused near the `250s` sync budget).
   * **Delivery & Bounces (`6`-Column Client-Scoped Suppression):** Messages with no bounce after `4` hours confirm as **`Delivered`**; verified SMTP bounces log as **`Hard`** or **`Soft`**. Hard bounces stop the sequence (`Suppressed - Hard Bounce`), clear `Next Follow-Up Due`, auto-suppress into `Lists & Settings` (`Suppression - Email`), and reject any unsent duplicate queue rows.
   * **Replies, Out-of-Office & Opt-Out Guard (`v2.4`):** Replies strip HTML/quoted threads, mobile signatures, and CASL footers into a clean `bodySnippet` (max `500` chars) + `inReplyTo`:
     * **Out-of-Office / Automatic Replies:** Sets `Paused (Out of Office)`, pushes `Next Follow-Up Due` out (return date `+2` business days or `+7` days fallback), and does **not** send a takeover alert.
     * **Soft Declines:** Stops cleanly (`Closed — Not Interested`); no escalation alert.
     * **Opt-Out / Unsubscribe:** Stops (`Suppressed - Opt-Out`) and auto-suppresses into `Lists & Settings` (`Suppression - Opt-Out Email`, client-scoped).
     * **Human Replies / Deferrals / Referrals:** Stops the sequence (`Stopped — Replied (Action Needed)` / `Stopped — Deferred` / `Stopped — Referral` — never `"Sales Qualified"`) and sends one neutral digest email per client so you assess interest manually.
   * **Dashboard & Count Reconciliation Check:** Open **`Email Deliverability`** (unbounded `EmailEvents` formulas), check `Client Filter` (`B3`) / `Campaign Filter` (`D3`), and confirm **`D89`** (`COUNT RECONCILIATION`) reads **`RECONCILED`**.

---

```javascript
/**
 * ============================================================================
 * CLIENT GOOGLE WORKSPACE GMAIL RELAY (STANDALONE WEB APP v2.4)
 * ============================================================================
 * Deploy this script INSIDE the client's own Google Workspace account at:
 * https://script.google.com
 *
 * CLIENT: ClientName (example.com)
 * DEFAULT OUTREACH: FirstName.LastName@example.com
 * DEFAULT REPLY-TO: FirstName.LastName@example.com
 *
 * WHAT IT DOES:
 * Supports both campaign-level dispatch modes chosen by the client:
 * - Drafts Only ("createDraft"): Stages Gmail drafts and detects manual
 *   Draft-to-Sent promotions via GmailApp.getDrafts() lookup.
 * - Direct Send ("sendEmail"): Creates the draft first (allowing deterministic
 *   pre-send alias fallback ONLY before send() is called), then sends once via
 *   draft.send() with zero automatic internal retries on ambiguous send errors.
 * - Deliverability Event Polling ("pollEvents"): Paginates manual draft
 *   promotions (no 50-draft cap), verified SMTP DSN bounces (Hard/Soft), and
 *   replies strictly from tracked campaign recipients within a bounded ~18s
 *   budget (returning `partial` + `nextCursor` if more pages remain), including
 *   a safe `bodySnippet` (new reply text only, stripped of quoted threads and
 *   CASL footers, max 500 chars) for Opt-Out Reply Guard support.
 *
 * SETUP / UPGRADE STEPS:
 * 1. Log in to the client's Google Workspace account (ideally FirstName.LastName@example.com).
 * 2. Open the standalone project at https://script.google.com
 * 3. Replace all code in Code.gs with this complete script and click Save.
 * 4. Confirm Project Settings (gear icon) > Script Properties contains:
 *      Property: RELAY_SECRET
 *      Value:    <strong random passphrase, minimum 16 characters (32+ recommended)>
 * 5. Select "authorizeRelayPermissions" in the top toolbar and click Run once
 *    if Apps Script asks to verify scopes.
 * 6. Deploy:
 *      - First-time setup: Deploy > New deployment > Web app:
 *          * Execute as: Me (the client's Google Workspace email)
 *          * Who has access: Anyone
 *      - Upgrading an existing relay (keeps the exact same /exec URL):
 *          Deploy > Manage deployments > Edit (pencil icon) > Version: New version > Deploy
 * 7. Ensure YOUR main AI Prospecting Studio Script Properties contain:
 *      - CLIENT_{CLIENT_NAME}_GMAIL_RELAY_URL    = <Web App /exec URL>
 *      - CLIENT_{CLIENT_NAME}_GMAIL_RELAY_SECRET = <Same RELAY_SECRET>
 * ============================================================================
 */

const RELAY_POLL_DEFAULT_BUDGET_MS_ = 18000; // Leaves safe margin under master's 30s HTTP timeout
const RELAY_POLL_MIN_BUDGET_MS_ = 5000;
const RELAY_POLL_MAX_BUDGET_MS_ = 22000;
const RELAY_POLL_PAGE_SIZE_ = 25;
const RELAY_REPLY_RECIPIENT_CHUNK_SIZE_ = 15;

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      service: 'Client Gmail Relay (v2.4)',
      mailbox: getRelayMailboxEmail_(),
      message: 'Web App is live. Use HTTP POST with a valid RELAY_SECRET.'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ success: false, error: 'Missing JSON request body.' });
    }

    const expectedSecret = String(
      PropertiesService.getScriptProperties().getProperty('RELAY_SECRET') || ''
    ).trim();

    if (!isValidRelaySecretValue_(expectedSecret)) {
      return jsonResponse_({
        success: false,
        error: 'RELAY_SECRET is not configured properly in client Script Properties (minimum 16 characters, non-placeholder).'
      });
    }

    const payload = JSON.parse(e.postData.contents);
    const providedSecret = String(payload.secret || '').trim();

    if (!providedSecret || providedSecret !== expectedSecret) {
      return jsonResponse_({ success: false, error: 'Unauthorized: Invalid RELAY_SECRET.' });
    }

    const action = String(payload.action || 'createDraft').trim();
    const primaryMailbox = getRelayMailboxEmail_();
    const ownInfo = getRelayOwnAddressesInfo_(primaryMailbox);

    // Deliverability Event Polling (v2.4)
    if (action === 'pollEvents') {
      return jsonResponse_(handleRelayPollEvents_(payload, primaryMailbox, ownInfo));
    }

    const to = String(payload.to || '').trim();
    const subject = String(payload.subject || '').trim();
    const body = String(payload.body || '');
    const senderName = String(payload.senderName || '').trim();
    const senderEmail = String(payload.senderEmail || payload.from || '').trim();
    const replyTo = String(payload.replyTo || senderEmail || '').trim();

    if (!to || to.indexOf('@') < 1) {
      return jsonResponse_({ success: false, error: 'Missing or invalid recipient email ("to").' });
    }
    if (!subject || !body) {
      return jsonResponse_({ success: false, error: 'Both "subject" and "body" are required.' });
    }

    const resolved = resolveRelayMailOptions_(senderName, senderEmail, replyTo, primaryMailbox, ownInfo);
    const mailOptions = resolved.mailOptions;

    if (action === 'createDraft') {
      const staged = createRelayDraftWithSafeAliasFallback_(
        to,
        subject,
        body,
        mailOptions,
        primaryMailbox,
        resolved.effectiveSenderEmail,
        resolved.aliasFallback
      );

      return jsonResponse_({
        success: true,
        action: 'createDraft',
        draftId: staged.draft.getId(),
        mailbox: primaryMailbox,
        senderEmail: staged.effectiveSenderEmail,
        replyTo: mailOptions.replyTo || primaryMailbox,
        senderName: senderName || 'Default',
        aliasFallback: staged.aliasFallback
      });
    }

    if (action === 'sendEmail') {
      // Step 1: Stage draft first. Alias fallback is ONLY permitted on deterministic
      // pre-send draft creation failures BEFORE .send() is ever invoked.
      const staged = createRelayDraftWithSafeAliasFallback_(
        to,
        subject,
        body,
        mailOptions,
        primaryMailbox,
        resolved.effectiveSenderEmail,
        resolved.aliasFallback
      );

      const draftToSend = staged.draft;
      const effectiveSenderEmail = staged.effectiveSenderEmail;
      const aliasFallback = staged.aliasFallback;
      const draftId = draftToSend ? draftToSend.getId() : '';

      // Step 2: Send once. Any exception thrown during/after .send() is ambiguous
      // because Gmail may have already dispatched the message — never retry automatically.
      let sentMsg = null;
      try {
        sentMsg = draftToSend.send();
      } catch (sendErr) {
        return jsonResponse_({
          success: false,
          ambiguous: true,
          action: 'sendEmail',
          draftId: draftId,
          mailbox: primaryMailbox,
          senderEmail: effectiveSenderEmail,
          replyTo: mailOptions.replyTo || primaryMailbox,
          senderName: senderName || 'Default',
          aliasFallback: aliasFallback,
          error: 'Ambiguous send result after calling draft.send() (no automatic retry performed): ' +
            (sendErr && sendErr.message ? sendErr.message : String(sendErr))
        });
      }

      let messageId = '';
      let threadId = '';
      let rfcMessageId = '';

      try {
        if (sentMsg) {
          messageId = sentMsg.getId() || '';
          threadId = sentMsg.getThread() ? sentMsg.getThread().getId() : '';
          rfcMessageId = sentMsg.getHeader('Message-ID') || '';
        }
      } catch (idErr) {}

      if (!rfcMessageId && messageId) {
        try {
          const fetchedMsg = GmailApp.getMessageById(messageId);
          if (fetchedMsg) {
            rfcMessageId = fetchedMsg.getHeader('Message-ID') || '';
          }
        } catch (fetchErr) {}
      }

      return jsonResponse_({
        success: true,
        action: 'sendEmail',
        draftId: draftId,
        messageId: messageId,
        threadId: threadId,
        rfcMessageId: rfcMessageId,
        mailbox: primaryMailbox,
        senderEmail: effectiveSenderEmail,
        replyTo: mailOptions.replyTo || primaryMailbox,
        senderName: senderName || 'Default',
        aliasFallback: aliasFallback
      });
    }

    return jsonResponse_({ success: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonResponse_({ success: false, error: err && err.message ? err.message : String(err) });
  }
}

function isValidRelaySecretValue_(val) {
  const s = String(val || '').trim();
  if (!s || s.length < 16) return false;
  const upper = s.toUpperCase();
  if (upper.indexOf('PASTE_') >= 0 || upper.indexOf('PASTE ') >= 0) return false;
  if (upper.indexOf('CONFIGURED IN SCRIPT PROPERTIES') >= 0) return false;
  if (upper.indexOf('(PROTECTED)') >= 0 || (upper.indexOf('PROTECTED') >= 0 && s.length < 35)) return false;
  if (upper === 'PLACEHOLDER') return false;
  return true;
}

function isRelayPreSendAliasError_(err, fromEmail) {
  const msg = String((err && err.message) ? err.message : err || '').toLowerCase();
  if (!msg) return false;
  if (/(quota|rate\s*limit|too many|service invoked too many|timed?\s*out|timeout|invalid.*recipient|recipient.*invalid)/i.test(msg)) {
    return false;
  }
  const fromLow = String(fromEmail || '').trim().toLowerCase();
  if (fromLow && msg.indexOf(fromLow) >= 0) return true;
  return /(invalid argument|\bfrom\b|\balias\b|send[- ]?as|not authorized to send|permission)/i.test(msg);
}

function createRelayDraftWithSafeAliasFallback_(to, subject, body, mailOptions, primaryMailbox, initialSenderEmail, initialAliasFallback) {
  let draft = null;
  let effectiveSenderEmail = initialSenderEmail;
  let aliasFallback = Boolean(initialAliasFallback);

  try {
    draft = GmailApp.createDraft(to, subject, body, mailOptions);
  } catch (draftErr) {
    if (mailOptions.from && isRelayPreSendAliasError_(draftErr, mailOptions.from)) {
      delete mailOptions.from;
      effectiveSenderEmail = primaryMailbox;
      aliasFallback = true;
      draft = GmailApp.createDraft(to, subject, body, mailOptions);
    } else {
      throw draftErr;
    }
  }

  return {
    draft: draft,
    effectiveSenderEmail: effectiveSenderEmail,
    aliasFallback: aliasFallback
  };
}

/**
 * Resolves mailbox & verified Send-As aliases so `mailOptions.from` never causes
 * unexpected draft or Direct Send failures on unverified aliases.
 */
function getRelayOwnAddressesInfo_(primaryMailbox) {
  const primaryLower = String(primaryMailbox || '').trim().toLowerCase();
  const ownMap = {};
  const aliasMap = {};
  let aliasesChecked = false;

  if (primaryLower && primaryLower.indexOf('@') > 0) {
    ownMap[primaryLower] = true;
  }

  try {
    const aliases = GmailApp.getAliases() || [];
    aliasesChecked = true;
    aliases.forEach(function(alias) {
      const trimmed = String(alias || '').trim();
      const lower = trimmed.toLowerCase();
      if (lower && lower.indexOf('@') > 0) {
        ownMap[lower] = true;
        aliasMap[lower] = trimmed;
      }
    });
  } catch (aliasErr) {}

  return {
    primaryLower: primaryLower,
    ownMap: ownMap,
    aliasMap: aliasMap,
    aliasesChecked: aliasesChecked
  };
}

function resolveRelayMailOptions_(senderName, senderEmail, replyTo, primaryMailbox, ownInfo) {
  const mailOptions = {};
  let effectiveSenderEmail = primaryMailbox;
  let aliasFallback = false;

  if (senderName) {
    mailOptions.name = senderName;
  }
  if (replyTo && replyTo.indexOf('@') > 0) {
    mailOptions.replyTo = replyTo;
  }

  const cleanSender = String(senderEmail || '').trim();
  const cleanSenderLower = cleanSender.toLowerCase();

  if (cleanSender && cleanSender.indexOf('@') > 0 && cleanSenderLower !== ownInfo.primaryLower) {
    if (ownInfo.aliasesChecked) {
      if (ownInfo.aliasMap[cleanSenderLower]) {
        mailOptions.from = ownInfo.aliasMap[cleanSenderLower];
        effectiveSenderEmail = ownInfo.aliasMap[cleanSenderLower];
      } else {
        // Sender email is not an active Send-As alias; safely fall back to primary mailbox
        aliasFallback = true;
        effectiveSenderEmail = primaryMailbox;
      }
    } else {
      mailOptions.from = cleanSender;
      effectiveSenderEmail = cleanSender;
    }
  }

  return {
    mailOptions: mailOptions,
    effectiveSenderEmail: effectiveSenderEmail,
    aliasFallback: aliasFallback
  };
}

function normalizeRelayPollCursor_(rawCursor) {
  const cur = (rawCursor && typeof rawCursor === 'object') ? rawCursor : {};
  const validStages = { drafts: true, bounces: true, replies: true };
  const stage = validStages[cur.stage] ? cur.stage : 'drafts';
  return {
    stage: stage,
    draftIndex: Math.max(0, parseInt(cur.draftIndex, 10) || 0),
    bounceStart: Math.max(0, parseInt(cur.bounceStart, 10) || 0),
    recipChunkIndex: Math.max(0, parseInt(cur.recipChunkIndex, 10) || 0),
    replyStart: Math.max(0, parseInt(cur.replyStart, 10) || 0)
  };
}

/**
 * Polls the client's Gmail mailbox strictly for:
 * 1. All tracked draftIds manually sent by the user (checking every tracked draft via
 *    GmailApp.getDrafts() lookup, without slicing to 50).
 * 2. Verified DSN/NDR bounce notices (paginated across all matching threads).
 * 3. Replies strictly from tracked campaign recipient addresses (paginated per chunk),
 *    returning a privacy-safe `bodySnippet` (new reply text only, stripped of quoted
 *    threads and CASL footers).
 * Enforces an internal runtime cutoff (~18s default) and returns `partial` + `nextCursor`
 * when more pages remain so master never hits its 30s HTTP timeout empty-handed.
 */
function handleRelayPollEvents_(payload, primaryMailbox, ownInfo) {
  const lookbackDays = Math.min(Math.max(parseInt(payload.lookbackDays, 10) || 7, 1), 30);
  const trackedDrafts = Array.isArray(payload.trackedDrafts) ? payload.trackedDrafts : [];
  const trackedRecipients = Array.isArray(payload.trackedRecipients) ? payload.trackedRecipients : [];

  const rawBudget = parseInt(payload.maxDurationMs, 10);
  const pollBudgetMs = isFinite(rawBudget) && rawBudget > 0
    ? Math.min(RELAY_POLL_MAX_BUDGET_MS_, Math.max(RELAY_POLL_MIN_BUDGET_MS_, rawBudget))
    : RELAY_POLL_DEFAULT_BUDGET_MS_;
  const pollDeadlineMs = Date.now() + pollBudgetMs;

  const cursor = normalizeRelayPollCursor_(payload.cursor);

  const recipientSet = {};
  trackedRecipients.forEach(function(email) {
    const clean = sanitizeRelaySearchEmail_(email);
    if (clean && clean.indexOf('@') > 0 && !ownInfo.ownMap[clean]) {
      recipientSet[clean] = true;
    }
  });

  const promotedDrafts = [];
  const bounces = [];
  const replies = [];
  const seenBounceKeys = {};

  let searchesPerformed = 0;
  let partial = false;
  let nextCursor = null;

  // 1. Check ALL tracked drafts for manual sends using GmailApp.getDrafts() lookup
  if (cursor.stage === 'drafts') {
    if (trackedDrafts.length > 0 && cursor.draftIndex < trackedDrafts.length) {
      const activeDraftIdMap = {};
      let draftLookupOk = false;

      try {
        const allDrafts = GmailApp.getDrafts() || [];
        for (let d = 0; d < allDrafts.length; d++) {
          const id = allDrafts[d].getId();
          if (id) activeDraftIdMap[id] = true;
        }
        draftLookupOk = true;
      } catch (draftListErr) {
        draftLookupOk = false;
      }

      if (draftLookupOk) {
        for (let i = cursor.draftIndex; i < trackedDrafts.length; i++) {
          const draftItem = trackedDrafts[i];
          const draftId = String((draftItem && draftItem.draftId) || '').trim();
          const recip = sanitizeRelaySearchEmail_(draftItem && draftItem.email);
          const campId = String((draftItem && draftItem.campaignId) || '').trim();
          if (!draftId || !recip || activeDraftIdMap[draftId]) continue;

          if (searchesPerformed > 0 && Date.now() >= pollDeadlineMs) {
            partial = true;
            nextCursor = {
              stage: 'drafts',
              draftIndex: i,
              bounceStart: 0,
              recipChunkIndex: 0,
              replyStart: 0
            };
            break;
          }

          let minSentMs = 0;
          const createdRaw = draftItem && (draftItem.createdAt || draftItem.draftCreatedAt);
          if (createdRaw) {
            const parsedCreated = new Date(createdRaw).getTime();
            if (!isNaN(parsedCreated)) {
              minSentMs = parsedCreated - 300000; // 5-minute clock skew allowance
            }
          }

          try {
            searchesPerformed++;
            const sentThreads = GmailApp.search('in:sent to:' + recip + ' newer_than:' + lookbackDays + 'd', 0, 5);
            const sentMsg = findMatchingSentOutboundMessage_(sentThreads, recip, ownInfo.ownMap, minSentMs);
            if (sentMsg) {
              let rfcId = '';
              let msgId = '';
              let sentDate = new Date();

              msgId = sentMsg.getId() || '';
              sentDate = sentMsg.getDate() || new Date();
              try { rfcId = sentMsg.getHeader('Message-ID') || ''; } catch (e) {}

              promotedDrafts.push({
                draftId: draftId,
                campaignId: campId,
                recipient: recip,
                messageId: rfcId || msgId || draftId,
                eventDate: sentDate.toISOString()
              });
              recipientSet[recip] = true;
            }
          } catch (sentSearchErr) {}
        }
      }
    }

    if (!partial) {
      cursor.stage = 'bounces';
      cursor.draftIndex = trackedDrafts.length;
      cursor.bounceStart = 0;
    }
  }

  // 2. Paginate verified DSN/NDR bounce notices (filtering out outbound emails in the same thread)
  if (!partial && cursor.stage === 'bounces') {
    const bounceQuery = 'from:(mailer-daemon OR postmaster) newer_than:' + lookbackDays + 'd';
    let bounceStart = cursor.bounceStart;

    while (true) {
      if (searchesPerformed > 0 && Date.now() >= pollDeadlineMs) {
        partial = true;
        nextCursor = {
          stage: 'bounces',
          draftIndex: trackedDrafts.length,
          bounceStart: bounceStart,
          recipChunkIndex: 0,
          replyStart: 0
        };
        break;
      }

      searchesPerformed++;
      const bounceThreads = GmailApp.search(bounceQuery, bounceStart, RELAY_POLL_PAGE_SIZE_) || [];

      bounceThreads.forEach(function(thread) {
        const msgs = thread.getMessages();
        msgs.forEach(function(msg) {
          try {
            if (msg.isDraft()) return;
          } catch (e) {}

          const msgFrom = extractRelayEmailAddress_(msg.getFrom());
          if (msgFrom && ownInfo.ownMap[msgFrom]) return; // Never parse our own outbound message as a bounce

          const subject = String(msg.getSubject() || '');
          const plainBody = String(msg.getPlainBody() || '');
          let raw = '';
          try { raw = msg.getRawContent() || ''; } catch (e) { raw = plainBody; }

          if (!isRelayDsnBounceMessage_(msgFrom, subject, plainBody, raw)) return;

          const parsed = parseRelaySmtpBounceDetails_(subject, plainBody, raw, ownInfo.ownMap);
          if (!parsed.recipient) return;

          const hasDiagnosticSignal = parsed.smtpCode !== 'UNKNOWN' ||
            /Final-Recipient:|X-Failed-Recipients:|Diagnostic-Code:|report-type=delivery-status/i.test(raw);
          if (!hasDiagnosticSignal) return;

          const msgId = msg.getId() || '';
          const dedupeKey = (msgId || parsed.originalMessageId || '') + '|' + parsed.recipient + '|' + parsed.smtpCode;
          if (seenBounceKeys[dedupeKey]) return;
          seenBounceKeys[dedupeKey] = true;

          bounces.push({
            messageId: msgId,
            originalMessageId: parsed.originalMessageId,
            recipient: parsed.recipient,
            smtpCode: parsed.smtpCode,
            bounceType: parsed.bounceType,
            reason: parsed.reason,
            eventDate: (msg.getDate() || new Date()).toISOString()
          });
        });
      });

      if (bounceThreads.length < RELAY_POLL_PAGE_SIZE_) {
        cursor.stage = 'replies';
        cursor.recipChunkIndex = 0;
        cursor.replyStart = 0;
        break;
      }
      bounceStart += bounceThreads.length;
    }
  }

  // 3. Paginate replies strictly matching tracked campaign recipients (sorted for deterministic chunking)
  if (!partial && cursor.stage === 'replies') {
    const recipList = Object.keys(recipientSet).sort();
    let idx = cursor.recipChunkIndex;
    let replyStart = cursor.replyStart;

    while (idx < recipList.length) {
      const chunk = recipList.slice(idx, idx + RELAY_REPLY_RECIPIENT_CHUNK_SIZE_);
      const query = 'in:anywhere newer_than:' + lookbackDays + 'd -from:mailer-daemon -from:postmaster (' +
        chunk.map(function(addr) { return 'from:' + addr; }).join(' OR ') + ')';

      while (true) {
        if (searchesPerformed > 0 && Date.now() >= pollDeadlineMs) {
          partial = true;
          nextCursor = {
            stage: 'replies',
            draftIndex: trackedDrafts.length,
            bounceStart: 0,
            recipChunkIndex: idx,
            replyStart: replyStart
          };
          break;
        }

        searchesPerformed++;
        const replyThreads = GmailApp.search(query, replyStart, RELAY_POLL_PAGE_SIZE_) || [];

        replyThreads.forEach(function(thread) {
          const msgs = thread.getMessages();
          msgs.forEach(function(msg) {
            try {
              if (msg.isDraft()) return;
            } catch (e) {}

            const sender = extractRelayEmailAddress_(msg.getFrom());
            if (!sender || ownInfo.ownMap[sender] || !recipientSet[sender]) return;

            const subj = String(msg.getSubject() || '');
            const plainBody = String(msg.getPlainBody() || '');
            if (isRelayDsnBounceMessage_(sender, subj, plainBody, '')) return;

            let rfcId = '';
            let inReplyTo = '';
            try { rfcId = msg.getHeader('Message-ID') || ''; } catch (e) {}
            try { inReplyTo = msg.getHeader('In-Reply-To') || ''; } catch (e) {}

            const cleanSubj = subj.slice(0, 120);
            const bodySnippet = extractRelayNewReplySnippet_(msg, plainBody);

            replies.push({
              messageId: rfcId || msg.getId() || '',
              inReplyTo: inReplyTo,
              recipient: sender,
              subject: cleanSubj,
              bodySnippet: bodySnippet,
              reason: 'Reply received: ' + cleanSubj,
              eventDate: (msg.getDate() || new Date()).toISOString()
            });
          });
        });

        if (replyThreads.length < RELAY_POLL_PAGE_SIZE_) {
          idx += RELAY_REPLY_RECIPIENT_CHUNK_SIZE_;
          replyStart = 0;
          break;
        }
        replyStart += replyThreads.length;
      }

      if (partial) break;
    }
  }

  return {
    success: true,
    action: 'pollEvents',
    mailbox: primaryMailbox,
    partial: partial,
    nextCursor: nextCursor,
    promotedDrafts: promotedDrafts,
    bounces: bounces,
    replies: replies
  };
}

/**
 * Extracts ONLY the prospect's newly written reply text (max 500 chars),
 * stripping HTML quote containers, reply headers, '>' quoted lines, mobile
 * signature boilerplate, and standard CASL / opt-out footers so quoted
 * original messages never leak or trigger false opt-out suppressions.
 */
function extractRelayNewReplySnippet_(msg, preloadedPlainBody) {
  let htmlBody = '';
  try {
    htmlBody = String(msg.getBody() || '');
  } catch (e) {}

  let cleaned = '';
  if (htmlBody) {
    cleaned = cleanRelayReplyText_(htmlBody);
  }
  if (!cleaned) {
    const plain = preloadedPlainBody !== undefined
      ? String(preloadedPlainBody || '')
      : String((msg && msg.getPlainBody && msg.getPlainBody()) || '');
    if (plain) {
      cleaned = cleanRelayReplyText_(plain);
    }
  }

  return cleaned ? cleaned.slice(0, 500) : '';
}

function cleanRelayReplyText_(rawReplyBody) {
  let text = String(rawReplyBody || '');
  if (!text) return '';

  // Remove HTML quote containers (Gmail / Outlook / Apple Mail) before stripping tags
  text = text
    .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<div[^>]*class\s*=\s*["']?[^"'>]*gmail_quote[^"'>]*["']?[^>]*>[\s\S]*/gi, '\n')
    .replace(/<div[^>]*id\s*=\s*["']?divRplyFwdMsg["']?[^>]*>[\s\S]*/gi, '\n')
    .replace(/<blockquote\b[\s\S]*?<\/blockquote>/gi, '\n')
    .replace(/<hr\b[^>]*>[\s\S]*(?=<b\b[^>]*>\s*From:|\bFrom:\s)/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&amp;/gi, '&')
    .replace(/\r\n?/g, '\n');

  // Remove standard CASL / B2B opt-out footer if quoted without '>' markers
  text = text.replace(
    /If this isn't relevant or you'd prefer not to receive future emails from us,?\s*simply reply\s*"?Unsubscribe"?\s*or\s*"?Opt out"?[\s\S]{0,220}?(?:promptly\.?|$)/gi,
    ''
  );

  // Truncate at standard reply / forward thread boundaries (including day-first & wrapped headers)
  const threadSplitPatterns = [
    /(?:^|\n)\s*On\s+(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun|\d{1,4}[\/.-]\d{1,2}|\d{1,2}\s+[A-Z][a-z]{2,8}|[A-Z][a-z]{2,8}\s+\d{1,2})[\s\S]{0,240}?\bwrote:\s*(?:\n|$)/i,
    /(?:^|\n)\s*-{2,}\s*Original Message\s*-{2,}/i,
    /(?:^|\n)\s*_{5,}\s*(?:\n|$)/,
    /(?:^|\n)\s*Begin forwarded message:/i,
    /(?:^|\n)\s*From:\s+[^\n]+\n\s*(?:Sent|Date):\s+/i
  ];

  for (let i = 0; i < threadSplitPatterns.length; i++) {
    const m = text.match(threadSplitPatterns[i]);
    if (m && typeof m.index === 'number') {
      text = text.slice(0, m.index);
    }
  }

  // Drop quoted lines ('>') and common mobile client footers
  const keptLines = text.split('\n').filter(function(line) {
    const trimmed = line.trim();
    if (!trimmed) return false;
    if (/^>+/.test(trimmed)) return false;
    if (/^(?:Sent from my (?:iPhone|iPad|Galaxy|Android|Pixel)|Get Outlook for (?:iOS|Android))\b/i.test(trimmed)) {
      return false;
    }
    return true;
  });

  return keptLines.join(' ').replace(/\s+/g, ' ').trim();
}

/**
 * Finds the newest non-draft outbound message sent to `recip`, ensuring that
 * prospect replies in the same thread are never mistaken for the sent message.
 */
function findMatchingSentOutboundMessage_(sentThreads, recip, ownMap, minSentMs) {
  if (!sentThreads || sentThreads.length === 0) return null;

  for (let t = 0; t < sentThreads.length; t++) {
    const msgs = sentThreads[t].getMessages() || [];
    for (let m = msgs.length - 1; m >= 0; m--) {
      const msg = msgs[m];
      try {
        if (msg.isDraft()) continue;
      } catch (e) {}

      const fromAddr = extractRelayEmailAddress_(msg.getFrom());
      if (fromAddr === recip) continue;
      if (Object.keys(ownMap).length > 0 && fromAddr && !ownMap[fromAddr]) continue;

      const toField = (String(msg.getTo() || '') + ',' + String(msg.getCc() || '')).toLowerCase();
      if (toField.indexOf(recip) < 0) continue;

      if (minSentMs > 0) {
        const msgTime = msg.getDate() ? msg.getDate().getTime() : 0;
        if (msgTime && msgTime < minSentMs) continue;
      }

      return msg;
    }
  }

  return null;
}

/**
 * Verifies a message is a genuine DSN/NDR delivery failure notice.
 */
function isRelayDsnBounceMessage_(fromAddr, subject, plainBody, rawContent) {
  const fromLow = String(fromAddr || '').toLowerCase();
  const subjLow = String(subject || '').toLowerCase();
  const rawStr = String(rawContent || '');

  const isDsnSender = /(?:mailer-daemon|postmaster|mail-daemon|bounces?@|return@)/i.test(fromLow);
  const hasDsnSubject = /(?:delivery status notification|mail delivery subsystem|undeliverable|returned mail|failure notice|delivery has failed|couldn't be delivered|could not be delivered|message not delivered|address not found|undelivered mail)/i.test(subjLow);
  const hasDsnHeaders = /(?:Final-Recipient:|X-Failed-Recipients:|report-type=delivery-status)/i.test(rawStr);

  if (isDsnSender && (hasDsnSubject || hasDsnHeaders || /5\d{2}|4\d{2}|Diagnostic-Code:/i.test(plainBody || rawStr))) {
    return true;
  }
  if (hasDsnHeaders && hasDsnSubject) {
    return true;
  }
  return false;
}

function parseRelaySmtpBounceDetails_(subject, plainBody, rawContent, ownMap) {
  const plainStr = String(plainBody || '');
  const rawStr = String(rawContent || '');
  const combined = plainStr + '\n' + rawStr;
  const selfMap = ownMap || {};

  // Isolate embedded original message section (message/rfc822 or "Original message")
  // so outer DSN headers (like the DSN's own Message-ID and To:) are not misread.
  let embeddedRfc822 = '';
  const rfcSplit = rawStr.split(/Content-Type:\s*message\/rfc822[^\r\n]*|---+\s*Original message\s*---+/i);
  if (rfcSplit && rfcSplit.length > 1) {
    embeddedRfc822 = rfcSplit.slice(1).join('\n');
  }

  // 1. Extract bounced recipient (never matching mailer-daemon, postmaster, or own addresses)
  let recipient = '';
  const recipPatterns = [
    /Final-Recipient:\s*(?:rfc822;)?\s*([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i,
    /Original-Recipient:\s*(?:rfc822;)?\s*([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i,
    /X-Failed-Recipients:\s*([^\s<>;"',\r\n]+@[^\s<>;"',\r\n]+)/i,
    /(?:delivery to the following recipient failed permanently|wasn't delivered to|undeliverable to|could not be delivered to|address not found)[:\s]+([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i
  ];

  for (let i = 0; i < recipPatterns.length; i++) {
    const m = combined.match(recipPatterns[i]);
    if (m && m[1]) {
      const candidate = m[1].trim().toLowerCase().replace(/[.,;>]+$/, '');
      if (candidate.indexOf('mailer-daemon') < 0 && candidate.indexOf('postmaster') < 0 && !selfMap[candidate]) {
        recipient = candidate;
        break;
      }
    }
  }

  if (!recipient) {
    const fallbackSearchText = (embeddedRfc822 || plainStr);
    const toMatch = fallbackSearchText.match(/^To:\s*(?:[^<\r\n]*<)?([^\s<>;"',\r\n]+@[^\s<>;"',\r\n]+)/im);
    if (toMatch && toMatch[1]) {
      const candidate = toMatch[1].trim().toLowerCase().replace(/[.,;>]+$/, '');
      if (candidate.indexOf('mailer-daemon') < 0 && candidate.indexOf('postmaster') < 0 && !selfMap[candidate]) {
        recipient = candidate;
      }
    }
  }

  // 2. Prioritize Original-Message-ID / In-Reply-To / embedded message/rfc822 Message-ID
  //    (Never grab the DSN wrapper's own top-level Message-ID header)
  let originalMessageId = '';
  const priorityIdMatch =
    combined.match(/(?:In-Reply-To|Original-Message-ID|X-Original-Message-ID):\s*(<[^>]+>)/i) ||
    (embeddedRfc822 ? embeddedRfc822.match(/^Message-ID:\s*(<[^>]+>)/im) : null) ||
    plainStr.match(/Message-ID:\s*(<[^>]+>)/i);

  if (priorityIdMatch && priorityIdMatch[1]) {
    originalMessageId = priorityIdMatch[1].trim();
  }

  // 3. Extract SMTP status code strictly from diagnostic/status sections or plainBody
  const diagnosticSection = (plainStr + '\n' + (rawStr.match(/Diagnostic-Code:[\s\S]{0,600}/i) || [''])[0]);
  let smtpCode = 'UNKNOWN';

  const smtpFullMatch =
    diagnosticSection.match(/\b([45]\d{2})[\s-]+([45]\.\d{1,3}\.\d{1,3})\b/) ||
    combined.match(/\b([45]\d{2})[\s-]+([45]\.\d{1,3}\.\d{1,3})\b/);

  if (smtpFullMatch) {
    smtpCode = smtpFullMatch[1] + ' ' + smtpFullMatch[2];
  } else {
    const statusMatch = combined.match(/^Status:\s*([45]\.\d{1,3}\.\d{1,3})/im);
    const explicitCodeMatch =
      diagnosticSection.match(/(?:Diagnostic-Code:[^\r\n]*|Remote server returned[^\r\n]*|SMTP error[^\r\n]*|The response(?:\s+from the remote server)?\s+was:[\s\S]{0,120}?)\b([45]\d{2})\b/i) ||
      plainStr.match(/\b([45][0-5]\d)\b/);

    if (explicitCodeMatch && statusMatch) {
      smtpCode = explicitCodeMatch[1] + ' ' + statusMatch[1];
    } else if (explicitCodeMatch) {
      smtpCode = explicitCodeMatch[1];
    } else if (statusMatch) {
      smtpCode = statusMatch[1];
    }
  }

  // 4. Extract reason
  let reason = '';
  const diagMatch = combined.match(/Diagnostic-Code:\s*(?:smtp;)?\s*([^\r\n]+(?:\r?\n[ \t]+[^\r\n]+)?)/i) ||
    combined.match(/Remote server returned\s*'([^']+)'/i);
  if (diagMatch && diagMatch[1]) {
    reason = diagMatch[1].replace(/\s+/g, ' ').trim();
  } else {
    reason = String(subject || '').trim() || plainStr.replace(/\s+/g, ' ').trim().slice(0, 220);
  }

  // 5. Classify Hard vs. Soft bounce
  const codeLead = smtpCode.charAt(0);
  const reasonLow = (reason + ' ' + String(subject || '')).toLowerCase();
  let bounceType = 'Soft';

  if (codeLead === '4' ||
      smtpCode.indexOf('552') === 0 ||
      smtpCode.indexOf('5.2.2') >= 0 ||
      smtpCode.indexOf('5.4.7') >= 0 ||
      reasonLow.indexOf('mailbox full') >= 0 ||
      reasonLow.indexOf('over quota') >= 0 ||
      reasonLow.indexOf('temporarily') >= 0 ||
      reasonLow.indexOf('try again') >= 0 ||
      reasonLow.indexOf('rate limit') >= 0 ||
      reasonLow.indexOf('throttl') >= 0 ||
      reasonLow.indexOf('greylist') >= 0) {
    bounceType = 'Soft';
  } else if (codeLead === '5' ||
      reasonLow.indexOf('user unknown') >= 0 ||
      reasonLow.indexOf('does not exist') >= 0 ||
      reasonLow.indexOf('recipientnotfound') >= 0 ||
      reasonLow.indexOf('bad-mailbox') >= 0 ||
      reasonLow.indexOf('no such user') >= 0 ||
      reasonLow.indexOf('domain not found') >= 0 ||
      reasonLow.indexOf('address not found') >= 0 ||
      reasonLow.indexOf('permanent') >= 0) {
    bounceType = 'Hard';
  }

  return {
    recipient: recipient,
    originalMessageId: originalMessageId,
    smtpCode: smtpCode,
    bounceType: bounceType,
    reason: reason.slice(0, 350)
  };
}

function sanitizeRelaySearchEmail_(email) {
  return String(email || '')
    .trim()
    .toLowerCase()
    .replace(/["'<>\\]/g, '');
}

function extractRelayEmailAddress_(headerStr) {
  const s = String(headerStr || '').trim();
  const angle = s.match(/<([^>]+@[^>]+)>/);
  if (angle && angle[1]) return angle[1].trim().toLowerCase();
  const plain = s.match(/([^\s<>;"']+@[^\s<>;"']+)/);
  return plain && plain[1] ? plain[1].trim().toLowerCase() : '';
}

function authorizeRelayPermissions() {
  GmailApp.getDrafts();
  GmailApp.getAliases();
  GmailApp.search('in:sent', 0, 1);
  Logger.log('Gmail Draft, Alias, Send & Deliverability Read permissions authorized for: ' + getRelayMailboxEmail_());
}

function getRelayMailboxEmail_() {
  try {
    return Session.getActiveUser().getEmail() || 'Client Workspace';
  } catch (e) {
    return 'Client Workspace';
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}