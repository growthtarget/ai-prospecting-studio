\# Client Google Workspace Gmail Relay — Setup \& Upgrade Guide (v2.4)



> \\\*\\\*Who uses which part?\\\*\\\*

> \\\* \\\*\\\*Part A (Client Instructions):\\\*\\\* Send this section to your client (or walk through it together on a 10-minute screen share). Your client keeps full ownership of their mailbox and never shares their Google password.

> \\\* \\\*\\\*Parts B \\\& C (Agency Internal Checklist):\\\*\\\* For you only inside \\\*\\\*AI Prospecting Studio\\\*\\\*. Never share your master Google Sheet or master Apps Script access with external clients.



\---



\## PART A — FOR THE CLIENT: Connect Your Google Workspace Mailbox (10 Minutes)



\### Why this is safe

This small script lives inside \*\*your own\*\* Google account. It only lets the prospecting system create drafts, send approved campaign emails from your mailbox, and check for bounces or replies from campaign contacts—protected by a private passphrase (`RELAY\\\_SECRET`) that you control. It never exposes your Google password or unrelated inbox threads.



\### Step 1: Sign in to the Right Google Account

1\. Open a \*\*dedicated Chrome profile\*\* or \*\*Incognito window\*\* (this prevents Google from mixing up personal and work Gmail accounts).

2\. Sign in with the exact Google Workspace email address that will send outreach (for example: `email@clientdomain.com`).



\### Step 2: Open or Create the Apps Script Project

1\. Go to \*\*\[https://script.google.com](https://script.google.com)\*\*.

2\. \*\*If setting up for the first time:\*\* Click \*\*New project\*\* (top-left), click the title (`Untitled project`), and rename it to:

&#x20;  `<ClientName> Gmail Relay`

3\. \*\*If upgrading an existing relay:\*\* Open your existing `<ClientName> Gmail Relay` project.



\### Step 3: Paste the Relay Code (`v2.4`)

1\. Delete all existing code inside `Code.gs`.

2\. Paste the complete \*\*`ClientGmailRelay.gs` (v2.4)\*\* code provided by your agency (make sure no plain-text instructions are pasted above the opening `/\\\*\\\*` comment block).

3\. Click \*\*Save\*\* (`Ctrl + S` on Windows / `Cmd + S` on Mac).



\### Step 4: Set Your Private Passphrase (`RELAY\\\_SECRET`)

1\. On the left sidebar, click \*\*Project Settings\*\* (the gear icon ⚙️).

2\. Scroll down to \*\*Script Properties\*\* and click \*\*Add script property\*\* \*(if upgrading, verify your existing `RELAY\\\_SECRET` is still there)\*:

&#x20;  \* \*\*Property:\*\* `RELAY\\\_SECRET`

&#x20;  \* \*\*Value:\*\* Create a strong random passphrase — \*\*minimum 16 characters\*\* (`32+` recommended), for example:

&#x20;    `clientname-relay-9f8e7d6c5b4a3210-secure`

&#x20;  \* \*(Important: Do not use placeholder text like `PASTE\\\_...`, `Protected`, or `Configured in Script Properties` — the relay will reject placeholders.)\*

3\. Click \*\*Save script properties\*\* and copy this passphrase temporarily for Step 7.



\### Step 5: Authorize Gmail Permissions

1\. Return to the \*\*Editor\*\* (`< >` icon on the left sidebar).

2\. In the top toolbar dropdown (next to \*\*Debug\*\*), select \*\*`authorizeRelayPermissions`\*\* and click \*\*Run\*\*.

3\. When Google asks for permission:

&#x20;  \* Select your Workspace account (`email@clientdomain.com`).

&#x20;  \* If you see an \*"App isn't verified"\* screen (normal for your own private script), click \*\*Advanced\*\* → \*\*Go to `<ClientName> Gmail Relay` (unsafe)\*\* → \*\*Allow\*\*.

4\. Confirm the \*\*Execution log\*\* at the bottom says:

&#x20;  `Gmail Draft, Alias, Send \\\& Deliverability Read permissions authorized for: email@clientdomain.com`



\### Step 6: Deploy (or Publish New Version) as a Web App

\* \*\*If this is a first-time setup:\*\*

&#x20; 1. Click \*\*Deploy\*\* → \*\*New deployment\*\* (top-right).

&#x20; 2. Next to \*\*Select type\*\*, click the gear icon ⚙️ and choose \*\*Web app\*\*.

&#x20; 3. Fill in:

&#x20;    \* \*\*Description:\*\* `v2.4 Relay`

&#x20;    \* \*\*Execute as:\*\* \*\*Me (`email@clientdomain.com`)\*\* \*(so drafts, sends, and bounce/reply checks run inside your mailbox)\*

&#x20;    \* \*\*Who has access:\*\* \*\*Anyone\*\* \*(required so the prospecting server can connect over HTTPS using your `RELAY\\\_SECRET`)\*

&#x20; 4. Click \*\*Deploy\*\* and copy the \*\*Web app URL\*\* (starts with `https://script.google.com/macros/s/.../exec`).



\* \*\*If upgrading an existing deployment (keeps the exact same `/exec` URL):\*\*

&#x20; 1. Click \*\*Deploy\*\* → \*\*Manage deployments\*\*.

&#x20; 2. Click the \*\*Edit\*\* (pencil icon ✏️) on your active Web app deployment.

&#x20; 3. Change \*\*Version\*\* to \*\*New version\*\* and set \*\*Description\*\* to `v2.4 Relay`.

&#x20; 4. Click \*\*Deploy\*\*. \*(Important: simply clicking Save in the Editor does NOT update the live Web app until you publish a \*\*New version\*\* here!)\*



\*(Optional quick check: Opening the `/exec` URL in your browser should show `"ok": true, "service": "Client Gmail Relay (v2.4)"`.)\*



\### Step 7: Send These 2 Items Securely to Your Agency

Share only these two items securely (ideally via a password manager or encrypted message—avoid sending secrets over unencrypted email if possible):

1\. \*\*The Web app `/exec` URL\*\* (from Step 6)

2\. \*\*The `RELAY\\\_SECRET` passphrase\*\* (from Step 4)



\*(Note: If you want to send from an alternate alias on your Workspace account rather than your main inbox, make sure that alias is already verified under \*\*Gmail Settings → Accounts → Send mail as\*\*.)\*



\---



\## PART B — AGENCY INTERNAL: Connect the Relay in AI Prospecting Studio



\### 1. Ensure the Client Exists \& Is Active

1\. Open your master Google Sheet (\*\*AI Prospecting Studio\*\*) in a dedicated agency Chrome profile.

2\. Open \*\*🎯 AI Prospecting Studio → 🚀 Open Campaign Control Panel\*\*.

3\. Under \*\*Client / Owner\*\*, select the client (or add them via \*\*`\\\[ + Add New Client... ]`\*\*). Confirm their status in \*\*`Lists \\\& Settings`\*\* is \*\*`Active`\*\*.



\### 2. Add Client-Isolated Keys in Master Script Properties

1\. In your master Google Sheet, open \*\*Extensions → Apps Script\*\*.

2\. Click \*\*Project Settings (⚙️) → Script Properties → Edit script properties\*\*.

3\. Replace `<CLIENTNAME>` with the uppercase underscore version of the client's name from `Lists \\\& Settings` (for example, `Pilot Acme` → `CLIENT\\\_PILOT\\\_ACME\\\_`):



| Property | Value |

| :--- | :--- |

| `CLIENT\\\_<CLIENTNAME>\\\_GMAIL\\\_RELAY\\\_URL` | The client's Web app `/exec` URL (`https://script.google.com/macros/s/.../exec`) |

| `CLIENT\\\_<CLIENTNAME>\\\_GMAIL\\\_RELAY\\\_SECRET` | The exact same `RELAY\\\_SECRET` passphrase set in Part A |

| `CLIENT\\\_<CLIENTNAME>\\\_CASL\\\_MAILING\\\_ADDRESS` \*(Optional)\* | Client's physical business mailing address for the CASL opt-out footer (if different from agency default) |



4\. Click \*\*Save script properties\*\*.



> \\\*\\\*Security Reminder:\\\*\\\* Keep all `RELAY\\\_SECRET`, `CLIENT\\\_\\\*`, and API keys strictly inside \\\*\\\*Script Properties\\\*\\\* (never plain text in Google Sheets cells), and restrict \\\*\\\*Editor\\\*\\\* access on your master Google Sheet strictly to trusted agency administrators (because Sheet Editors can open Apps Script and view Script Properties).



\### 3. Configure the Client's Campaign \& Run `$0.00` Audit

1\. Return to the spreadsheet and open \*\*🎯 AI Prospecting Studio → 🚀 Open Campaign Control Panel\*\*.

2\. Select the client under \*\*Client / Owner\*\*, then select (or create) their campaign.

&#x20;  \* Check the \*\*`Agent Settings`\*\* tab: `CLIENT\\\_<CLIENTNAME>\\\_GMAIL\\\_RELAY\\\_URL` should show \*\*`Configured in Script Properties (Protected)`\*\* \*(if only one of `\\\_URL` or `\\\_SECRET` is set, it shows incomplete/missing)\*.

3\. In \*\*Section 5 (Search, B2B DB, Verifier \& Sender)\*\*:

&#x20;  \* \*\*Email Dispatch Channel:\*\* Choose \*\*`Workspace Gmail (Drafts Only)`\*\* \*(recommended first)\* or \*\*`Google Workspace (Drafts Only)`\*\* — or the \*\*`(Direct Send)`\*\* equivalent when ready for live sending.

&#x20;  \* \*\*Sender Email \& Reply-To Email:\*\* Enter `email@clientdomain.com` \*(if using a different alias, confirm it is verified in the client's Gmail Settings; otherwise v2.4 safely falls back to the primary mailbox during draft creation)\*.

4\. Click \*\*💾 Save Campaign Settings\*\*.

5\. Click \*\*🩺 Test Connections \& Budget ($0.00 Dry-Run)\*\* and confirm the Relay \& Sender checks pass before running outreach.



\---



\## PART C — AGENCY INTERNAL: Test \& Verify Drafts, Direct Send \& Deliverability



\### 1. Test Safe Review Drafts First

1\. In \*\*`Prospect Review Queue`\*\*, mark 1–2 test prospect rows as \*\*`Approved`\*\* (using \*\*✅ Approve Selected Prospect\*\*).

2\. Click \*\*🎯 AI Prospecting Studio → 📝 Create Outreach Drafts (Safe Review)\*\* and confirm.

3\. Verify in \*\*`Prospect Review Queue`\*\*:

&#x20;  \* \*\*Send Status:\*\* `Draft Created in Gmail` / `Draft Created`

&#x20;  \* \*\*Dispatch Mode (Col AT):\*\* `Workspace Gmail (Drafts Only)` \*(or `Google Workspace (Drafts Only)`)\*

&#x20;  \* \*\*Thread / Message ID (Col AU):\*\* Populated with the client Relay's `draftId`

&#x20;  \* \*\*Draft Created At (Col AV):\*\* Timestamp recorded

&#x20;  \* \*\*Send Error:\*\* Blank/cleared

4\. Have the client check `email@clientdomain.com` → \*\*Gmail → Drafts\*\* to verify the subject, body, Sender Name, Reply-To, and CASL opt-out footer look right.



\### 2. Verify Direct Send \& Duplicate-Send Protection

\* When ready for live sending (`Direct Send` mode via \*\*✉️ Send Approved Outreach Emails\*\*):

&#x20; \* Normal sends log \*\*`Sent`\*\* inline in \*\*`EmailEvents`\*\* with the captured `Message-ID` / `draftId`.

&#x20; \* \*\*Built-in v2.4 Safety:\*\* `ClientGmailRelay.gs` strictly separates draft creation from `.send()`. Alias fallback only runs before sending begins; once `.send()` is called, any unexpected error returns an explicit `ambiguous` error without internally retrying—preventing duplicate emails from ever being sent silently.



\### 3. Verify Deliverability Sync \& Opt-Out Reply Guard (v2.4)

1\. Confirm \*\*🎯 AI Prospecting Studio → ⏱️ Enable Hourly Deliverability Sync\*\* is active \*(or run \*\*🔄 Sync Email Deliverability Events\*\* / \*\*⚡ Sync Events\*\* in Control Panel Section 6 on demand)\*.

2\. Confirm \*\*`EmailEvents`\*\* and \*\*`Email Deliverability`\*\* track:

&#x20;  \* \*\*Manual Draft Sends:\*\* Drafts sent manually from the client's Gmail Drafts folder are detected via `GmailApp.getDrafts()`, promoted to `Sent` in `Prospect Review Queue`, and logged in `EmailEvents`.

&#x20;  \* \*\*Delivery \& Bounces:\*\* Messages with no bounce after 4 hours confirm as \*\*`Delivered`\*\*; verified SMTP bounces log as \*\*`Hard`\*\* or \*\*`Soft`\*\* (and `Hard` bounces auto-suppress into `Lists \\\& Settings` under \*\*`Suppression - Email`\*\*).

&#x20;  \* \*\*Replies \& Opt-Out Guard (v2.4):\*\* Replies from tracked recipients strip quoted threads, mobile signatures, and CASL footers into a clean `bodySnippet` (max 500 chars) + `inReplyTo`, so `"Unsubscribe"` / `"Opt out"` replies auto-suppress into `Lists \\\& Settings` under \*\*`Suppression - Opt-Out Email`\*\* without false positives from your quoted footer.





\---



/\*\*

&#x20;\* ============================================================================

&#x20;\* CLIENT GOOGLE WORKSPACE GMAIL RELAY (STANDALONE WEB APP v2.4)

&#x20;\* ============================================================================

&#x20;\* Deploy this script INSIDE the client's own Google Workspace account at:

&#x20;\* https://script.google.com

&#x20;\*

&#x20;\* CLIENT: ClientName (example.com)

&#x20;\* DEFAULT OUTREACH: FirstName.LastName@example.com

&#x20;\* DEFAULT REPLY-TO: FirstName.LastName@example.com

&#x20;\*

&#x20;\* WHAT IT DOES:

&#x20;\* Supports both campaign-level dispatch modes chosen by the client:

&#x20;\* - Drafts Only ("createDraft"): Stages Gmail drafts and detects manual

&#x20;\*   Draft-to-Sent promotions via GmailApp.getDrafts() lookup.

&#x20;\* - Direct Send ("sendEmail"): Creates the draft first (allowing deterministic

&#x20;\*   pre-send alias fallback ONLY before send() is called), then sends once via

&#x20;\*   draft.send() with zero automatic internal retries on ambiguous send errors.

&#x20;\* - Deliverability Event Polling ("pollEvents"): Paginates manual draft

&#x20;\*   promotions (no 50-draft cap), verified SMTP DSN bounces (Hard/Soft), and

&#x20;\*   replies strictly from tracked campaign recipients within a bounded \~18s

&#x20;\*   budget (returning `partial` + `nextCursor` if more pages remain), including

&#x20;\*   a safe `bodySnippet` (new reply text only, stripped of quoted threads and

&#x20;\*   CASL footers, max 500 chars) for Opt-Out Reply Guard support.

&#x20;\*

&#x20;\* SETUP / UPGRADE STEPS:

&#x20;\* 1. Log in to the client's Google Workspace account (ideally FirstName.LastName@example.com).

&#x20;\* 2. Open the standalone project at https://script.google.com

&#x20;\* 3. Replace all code in Code.gs with this complete script and click Save.

&#x20;\* 4. Confirm Project Settings (gear icon) > Script Properties contains:

&#x20;\*      Property: RELAY\_SECRET

&#x20;\*      Value:    <strong random passphrase, minimum 16 characters (32+ recommended)>

&#x20;\* 5. Select "authorizeRelayPermissions" in the top toolbar and click Run once

&#x20;\*    if Apps Script asks to verify scopes.

&#x20;\* 6. Deploy:

&#x20;\*      - First-time setup: Deploy > New deployment > Web app:

&#x20;\*          \* Execute as: Me (the client's Google Workspace email)

&#x20;\*          \* Who has access: Anyone

&#x20;\*      - Upgrading an existing relay (keeps the exact same /exec URL):

&#x20;\*          Deploy > Manage deployments > Edit (pencil icon) > Version: New version > Deploy

&#x20;\* 7. Ensure YOUR main AI Prospecting Studio Script Properties contain:

&#x20;\*      - CLIENT\_{CLIENT\_NAME}\_GMAIL\_RELAY\_URL    = <Web App /exec URL>

&#x20;\*      - CLIENT\_{CLIENT\_NAME}\_GMAIL\_RELAY\_SECRET = <Same RELAY\_SECRET>

&#x20;\* ============================================================================

&#x20;\*/



const RELAY\_POLL\_DEFAULT\_BUDGET\_MS\_ = 18000; // Leaves safe margin under master's 30s HTTP timeout

const RELAY\_POLL\_MIN\_BUDGET\_MS\_ = 5000;

const RELAY\_POLL\_MAX\_BUDGET\_MS\_ = 22000;

const RELAY\_POLL\_PAGE\_SIZE\_ = 25;

const RELAY\_REPLY\_RECIPIENT\_CHUNK\_SIZE\_ = 15;



function doGet() {

&#x20; return ContentService

&#x20;   .createTextOutput(JSON.stringify({

&#x20;     ok: true,

&#x20;     service: 'Client Gmail Relay (v2.4)',

&#x20;     mailbox: getRelayMailboxEmail\_(),

&#x20;     message: 'Web App is live. Use HTTP POST with a valid RELAY\_SECRET.'

&#x20;   }))

&#x20;   .setMimeType(ContentService.MimeType.JSON);

}



function doPost(e) {

&#x20; try {

&#x20;   if (!e || !e.postData || !e.postData.contents) {

&#x20;     return jsonResponse\_({ success: false, error: 'Missing JSON request body.' });

&#x20;   }



&#x20;   const expectedSecret = String(

&#x20;     PropertiesService.getScriptProperties().getProperty('RELAY\_SECRET') || ''

&#x20;   ).trim();



&#x20;   if (!isValidRelaySecretValue\_(expectedSecret)) {

&#x20;     return jsonResponse\_({

&#x20;       success: false,

&#x20;       error: 'RELAY\_SECRET is not configured properly in client Script Properties (minimum 16 characters, non-placeholder).'

&#x20;     });

&#x20;   }



&#x20;   const payload = JSON.parse(e.postData.contents);

&#x20;   const providedSecret = String(payload.secret || '').trim();



&#x20;   if (!providedSecret || providedSecret !== expectedSecret) {

&#x20;     return jsonResponse\_({ success: false, error: 'Unauthorized: Invalid RELAY\_SECRET.' });

&#x20;   }



&#x20;   const action = String(payload.action || 'createDraft').trim();

&#x20;   const primaryMailbox = getRelayMailboxEmail\_();

&#x20;   const ownInfo = getRelayOwnAddressesInfo\_(primaryMailbox);



&#x20;   // Deliverability Event Polling (v2.4)

&#x20;   if (action === 'pollEvents') {

&#x20;     return jsonResponse\_(handleRelayPollEvents\_(payload, primaryMailbox, ownInfo));

&#x20;   }



&#x20;   const to = String(payload.to || '').trim();

&#x20;   const subject = String(payload.subject || '').trim();

&#x20;   const body = String(payload.body || '');

&#x20;   const senderName = String(payload.senderName || '').trim();

&#x20;   const senderEmail = String(payload.senderEmail || payload.from || '').trim();

&#x20;   const replyTo = String(payload.replyTo || senderEmail || '').trim();



&#x20;   if (!to || to.indexOf('@') < 1) {

&#x20;     return jsonResponse\_({ success: false, error: 'Missing or invalid recipient email ("to").' });

&#x20;   }

&#x20;   if (!subject || !body) {

&#x20;     return jsonResponse\_({ success: false, error: 'Both "subject" and "body" are required.' });

&#x20;   }



&#x20;   const resolved = resolveRelayMailOptions\_(senderName, senderEmail, replyTo, primaryMailbox, ownInfo);

&#x20;   const mailOptions = resolved.mailOptions;



&#x20;   if (action === 'createDraft') {

&#x20;     const staged = createRelayDraftWithSafeAliasFallback\_(

&#x20;       to,

&#x20;       subject,

&#x20;       body,

&#x20;       mailOptions,

&#x20;       primaryMailbox,

&#x20;       resolved.effectiveSenderEmail,

&#x20;       resolved.aliasFallback

&#x20;     );



&#x20;     return jsonResponse\_({

&#x20;       success: true,

&#x20;       action: 'createDraft',

&#x20;       draftId: staged.draft.getId(),

&#x20;       mailbox: primaryMailbox,

&#x20;       senderEmail: staged.effectiveSenderEmail,

&#x20;       replyTo: mailOptions.replyTo || primaryMailbox,

&#x20;       senderName: senderName || 'Default',

&#x20;       aliasFallback: staged.aliasFallback

&#x20;     });

&#x20;   }



&#x20;   if (action === 'sendEmail') {

&#x20;     // Step 1: Stage draft first. Alias fallback is ONLY permitted on deterministic

&#x20;     // pre-send draft creation failures BEFORE .send() is ever invoked.

&#x20;     const staged = createRelayDraftWithSafeAliasFallback\_(

&#x20;       to,

&#x20;       subject,

&#x20;       body,

&#x20;       mailOptions,

&#x20;       primaryMailbox,

&#x20;       resolved.effectiveSenderEmail,

&#x20;       resolved.aliasFallback

&#x20;     );



&#x20;     const draftToSend = staged.draft;

&#x20;     const effectiveSenderEmail = staged.effectiveSenderEmail;

&#x20;     const aliasFallback = staged.aliasFallback;

&#x20;     const draftId = draftToSend ? draftToSend.getId() : '';



&#x20;     // Step 2: Send once. Any exception thrown during/after .send() is ambiguous

&#x20;     // because Gmail may have already dispatched the message — never retry automatically.

&#x20;     let sentMsg = null;

&#x20;     try {

&#x20;       sentMsg = draftToSend.send();

&#x20;     } catch (sendErr) {

&#x20;       return jsonResponse\_({

&#x20;         success: false,

&#x20;         ambiguous: true,

&#x20;         action: 'sendEmail',

&#x20;         draftId: draftId,

&#x20;         mailbox: primaryMailbox,

&#x20;         senderEmail: effectiveSenderEmail,

&#x20;         replyTo: mailOptions.replyTo || primaryMailbox,

&#x20;         senderName: senderName || 'Default',

&#x20;         aliasFallback: aliasFallback,

&#x20;         error: 'Ambiguous send result after calling draft.send() (no automatic retry performed): ' +

&#x20;           (sendErr \&\& sendErr.message ? sendErr.message : String(sendErr))

&#x20;       });

&#x20;     }



&#x20;     let messageId = '';

&#x20;     let threadId = '';

&#x20;     let rfcMessageId = '';



&#x20;     try {

&#x20;       if (sentMsg) {

&#x20;         messageId = sentMsg.getId() || '';

&#x20;         threadId = sentMsg.getThread() ? sentMsg.getThread().getId() : '';

&#x20;         rfcMessageId = sentMsg.getHeader('Message-ID') || '';

&#x20;       }

&#x20;     } catch (idErr) {}



&#x20;     if (!rfcMessageId \&\& messageId) {

&#x20;       try {

&#x20;         const fetchedMsg = GmailApp.getMessageById(messageId);

&#x20;         if (fetchedMsg) {

&#x20;           rfcMessageId = fetchedMsg.getHeader('Message-ID') || '';

&#x20;         }

&#x20;       } catch (fetchErr) {}

&#x20;     }



&#x20;     return jsonResponse\_({

&#x20;       success: true,

&#x20;       action: 'sendEmail',

&#x20;       draftId: draftId,

&#x20;       messageId: messageId,

&#x20;       threadId: threadId,

&#x20;       rfcMessageId: rfcMessageId,

&#x20;       mailbox: primaryMailbox,

&#x20;       senderEmail: effectiveSenderEmail,

&#x20;       replyTo: mailOptions.replyTo || primaryMailbox,

&#x20;       senderName: senderName || 'Default',

&#x20;       aliasFallback: aliasFallback

&#x20;     });

&#x20;   }



&#x20;   return jsonResponse\_({ success: false, error: 'Unsupported action: ' + action });

&#x20; } catch (err) {

&#x20;   return jsonResponse\_({ success: false, error: err \&\& err.message ? err.message : String(err) });

&#x20; }

}



function isValidRelaySecretValue\_(val) {

&#x20; const s = String(val || '').trim();

&#x20; if (!s || s.length < 16) return false;

&#x20; const upper = s.toUpperCase();

&#x20; if (upper.indexOf('PASTE\_') >= 0 || upper.indexOf('PASTE ') >= 0) return false;

&#x20; if (upper.indexOf('CONFIGURED IN SCRIPT PROPERTIES') >= 0) return false;

&#x20; if (upper.indexOf('(PROTECTED)') >= 0 || (upper.indexOf('PROTECTED') >= 0 \&\& s.length < 35)) return false;

&#x20; if (upper === 'PLACEHOLDER') return false;

&#x20; return true;

}



function isRelayPreSendAliasError\_(err, fromEmail) {

&#x20; const msg = String((err \&\& err.message) ? err.message : err || '').toLowerCase();

&#x20; if (!msg) return false;

&#x20; if (/(quota|rate\\s\*limit|too many|service invoked too many|timed?\\s\*out|timeout|invalid.\*recipient|recipient.\*invalid)/i.test(msg)) {

&#x20;   return false;

&#x20; }

&#x20; const fromLow = String(fromEmail || '').trim().toLowerCase();

&#x20; if (fromLow \&\& msg.indexOf(fromLow) >= 0) return true;

&#x20; return /(invalid argument|\\bfrom\\b|\\balias\\b|send\[- ]?as|not authorized to send|permission)/i.test(msg);

}



function createRelayDraftWithSafeAliasFallback\_(to, subject, body, mailOptions, primaryMailbox, initialSenderEmail, initialAliasFallback) {

&#x20; let draft = null;

&#x20; let effectiveSenderEmail = initialSenderEmail;

&#x20; let aliasFallback = Boolean(initialAliasFallback);



&#x20; try {

&#x20;   draft = GmailApp.createDraft(to, subject, body, mailOptions);

&#x20; } catch (draftErr) {

&#x20;   if (mailOptions.from \&\& isRelayPreSendAliasError\_(draftErr, mailOptions.from)) {

&#x20;     delete mailOptions.from;

&#x20;     effectiveSenderEmail = primaryMailbox;

&#x20;     aliasFallback = true;

&#x20;     draft = GmailApp.createDraft(to, subject, body, mailOptions);

&#x20;   } else {

&#x20;     throw draftErr;

&#x20;   }

&#x20; }



&#x20; return {

&#x20;   draft: draft,

&#x20;   effectiveSenderEmail: effectiveSenderEmail,

&#x20;   aliasFallback: aliasFallback

&#x20; };

}



/\*\*

&#x20;\* Resolves mailbox \& verified Send-As aliases so `mailOptions.from` never causes

&#x20;\* unexpected draft or Direct Send failures on unverified aliases.

&#x20;\*/

function getRelayOwnAddressesInfo\_(primaryMailbox) {

&#x20; const primaryLower = String(primaryMailbox || '').trim().toLowerCase();

&#x20; const ownMap = {};

&#x20; const aliasMap = {};

&#x20; let aliasesChecked = false;



&#x20; if (primaryLower \&\& primaryLower.indexOf('@') > 0) {

&#x20;   ownMap\[primaryLower] = true;

&#x20; }



&#x20; try {

&#x20;   const aliases = GmailApp.getAliases() || \[];

&#x20;   aliasesChecked = true;

&#x20;   aliases.forEach(function(alias) {

&#x20;     const trimmed = String(alias || '').trim();

&#x20;     const lower = trimmed.toLowerCase();

&#x20;     if (lower \&\& lower.indexOf('@') > 0) {

&#x20;       ownMap\[lower] = true;

&#x20;       aliasMap\[lower] = trimmed;

&#x20;     }

&#x20;   });

&#x20; } catch (aliasErr) {}



&#x20; return {

&#x20;   primaryLower: primaryLower,

&#x20;   ownMap: ownMap,

&#x20;   aliasMap: aliasMap,

&#x20;   aliasesChecked: aliasesChecked

&#x20; };

}



function resolveRelayMailOptions\_(senderName, senderEmail, replyTo, primaryMailbox, ownInfo) {

&#x20; const mailOptions = {};

&#x20; let effectiveSenderEmail = primaryMailbox;

&#x20; let aliasFallback = false;



&#x20; if (senderName) {

&#x20;   mailOptions.name = senderName;

&#x20; }

&#x20; if (replyTo \&\& replyTo.indexOf('@') > 0) {

&#x20;   mailOptions.replyTo = replyTo;

&#x20; }



&#x20; const cleanSender = String(senderEmail || '').trim();

&#x20; const cleanSenderLower = cleanSender.toLowerCase();



&#x20; if (cleanSender \&\& cleanSender.indexOf('@') > 0 \&\& cleanSenderLower !== ownInfo.primaryLower) {

&#x20;   if (ownInfo.aliasesChecked) {

&#x20;     if (ownInfo.aliasMap\[cleanSenderLower]) {

&#x20;       mailOptions.from = ownInfo.aliasMap\[cleanSenderLower];

&#x20;       effectiveSenderEmail = ownInfo.aliasMap\[cleanSenderLower];

&#x20;     } else {

&#x20;       // Sender email is not an active Send-As alias; safely fall back to primary mailbox

&#x20;       aliasFallback = true;

&#x20;       effectiveSenderEmail = primaryMailbox;

&#x20;     }

&#x20;   } else {

&#x20;     mailOptions.from = cleanSender;

&#x20;     effectiveSenderEmail = cleanSender;

&#x20;   }

&#x20; }



&#x20; return {

&#x20;   mailOptions: mailOptions,

&#x20;   effectiveSenderEmail: effectiveSenderEmail,

&#x20;   aliasFallback: aliasFallback

&#x20; };

}



function normalizeRelayPollCursor\_(rawCursor) {

&#x20; const cur = (rawCursor \&\& typeof rawCursor === 'object') ? rawCursor : {};

&#x20; const validStages = { drafts: true, bounces: true, replies: true };

&#x20; const stage = validStages\[cur.stage] ? cur.stage : 'drafts';

&#x20; return {

&#x20;   stage: stage,

&#x20;   draftIndex: Math.max(0, parseInt(cur.draftIndex, 10) || 0),

&#x20;   bounceStart: Math.max(0, parseInt(cur.bounceStart, 10) || 0),

&#x20;   recipChunkIndex: Math.max(0, parseInt(cur.recipChunkIndex, 10) || 0),

&#x20;   replyStart: Math.max(0, parseInt(cur.replyStart, 10) || 0)

&#x20; };

}



/\*\*

&#x20;\* Polls the client's Gmail mailbox strictly for:

&#x20;\* 1. All tracked draftIds manually sent by the user (checking every tracked draft via

&#x20;\*    GmailApp.getDrafts() lookup, without slicing to 50).

&#x20;\* 2. Verified DSN/NDR bounce notices (paginated across all matching threads).

&#x20;\* 3. Replies strictly from tracked campaign recipient addresses (paginated per chunk),

&#x20;\*    returning a privacy-safe `bodySnippet` (new reply text only, stripped of quoted

&#x20;\*    threads and CASL footers).

&#x20;\* Enforces an internal runtime cutoff (\~18s default) and returns `partial` + `nextCursor`

&#x20;\* when more pages remain so master never hits its 30s HTTP timeout empty-handed.

&#x20;\*/

function handleRelayPollEvents\_(payload, primaryMailbox, ownInfo) {

&#x20; const lookbackDays = Math.min(Math.max(parseInt(payload.lookbackDays, 10) || 7, 1), 30);

&#x20; const trackedDrafts = Array.isArray(payload.trackedDrafts) ? payload.trackedDrafts : \[];

&#x20; const trackedRecipients = Array.isArray(payload.trackedRecipients) ? payload.trackedRecipients : \[];



&#x20; const rawBudget = parseInt(payload.maxDurationMs, 10);

&#x20; const pollBudgetMs = isFinite(rawBudget) \&\& rawBudget > 0

&#x20;   ? Math.min(RELAY\_POLL\_MAX\_BUDGET\_MS\_, Math.max(RELAY\_POLL\_MIN\_BUDGET\_MS\_, rawBudget))

&#x20;   : RELAY\_POLL\_DEFAULT\_BUDGET\_MS\_;

&#x20; const pollDeadlineMs = Date.now() + pollBudgetMs;



&#x20; const cursor = normalizeRelayPollCursor\_(payload.cursor);



&#x20; const recipientSet = {};

&#x20; trackedRecipients.forEach(function(email) {

&#x20;   const clean = sanitizeRelaySearchEmail\_(email);

&#x20;   if (clean \&\& clean.indexOf('@') > 0 \&\& !ownInfo.ownMap\[clean]) {

&#x20;     recipientSet\[clean] = true;

&#x20;   }

&#x20; });



&#x20; const promotedDrafts = \[];

&#x20; const bounces = \[];

&#x20; const replies = \[];

&#x20; const seenBounceKeys = {};



&#x20; let searchesPerformed = 0;

&#x20; let partial = false;

&#x20; let nextCursor = null;



&#x20; // 1. Check ALL tracked drafts for manual sends using GmailApp.getDrafts() lookup

&#x20; if (cursor.stage === 'drafts') {

&#x20;   if (trackedDrafts.length > 0 \&\& cursor.draftIndex < trackedDrafts.length) {

&#x20;     const activeDraftIdMap = {};

&#x20;     let draftLookupOk = false;



&#x20;     try {

&#x20;       const allDrafts = GmailApp.getDrafts() || \[];

&#x20;       for (let d = 0; d < allDrafts.length; d++) {

&#x20;         const id = allDrafts\[d].getId();

&#x20;         if (id) activeDraftIdMap\[id] = true;

&#x20;       }

&#x20;       draftLookupOk = true;

&#x20;     } catch (draftListErr) {

&#x20;       draftLookupOk = false;

&#x20;     }



&#x20;     if (draftLookupOk) {

&#x20;       for (let i = cursor.draftIndex; i < trackedDrafts.length; i++) {

&#x20;         const draftItem = trackedDrafts\[i];

&#x20;         const draftId = String((draftItem \&\& draftItem.draftId) || '').trim();

&#x20;         const recip = sanitizeRelaySearchEmail\_(draftItem \&\& draftItem.email);

&#x20;         const campId = String((draftItem \&\& draftItem.campaignId) || '').trim();

&#x20;         if (!draftId || !recip || activeDraftIdMap\[draftId]) continue;



&#x20;         if (searchesPerformed > 0 \&\& Date.now() >= pollDeadlineMs) {

&#x20;           partial = true;

&#x20;           nextCursor = {

&#x20;             stage: 'drafts',

&#x20;             draftIndex: i,

&#x20;             bounceStart: 0,

&#x20;             recipChunkIndex: 0,

&#x20;             replyStart: 0

&#x20;           };

&#x20;           break;

&#x20;         }



&#x20;         let minSentMs = 0;

&#x20;         const createdRaw = draftItem \&\& (draftItem.createdAt || draftItem.draftCreatedAt);

&#x20;         if (createdRaw) {

&#x20;           const parsedCreated = new Date(createdRaw).getTime();

&#x20;           if (!isNaN(parsedCreated)) {

&#x20;             minSentMs = parsedCreated - 300000; // 5-minute clock skew allowance

&#x20;           }

&#x20;         }



&#x20;         try {

&#x20;           searchesPerformed++;

&#x20;           const sentThreads = GmailApp.search('in:sent to:' + recip + ' newer\_than:' + lookbackDays + 'd', 0, 5);

&#x20;           const sentMsg = findMatchingSentOutboundMessage\_(sentThreads, recip, ownInfo.ownMap, minSentMs);

&#x20;           if (sentMsg) {

&#x20;             let rfcId = '';

&#x20;             let msgId = '';

&#x20;             let sentDate = new Date();



&#x20;             msgId = sentMsg.getId() || '';

&#x20;             sentDate = sentMsg.getDate() || new Date();

&#x20;             try { rfcId = sentMsg.getHeader('Message-ID') || ''; } catch (e) {}



&#x20;             promotedDrafts.push({

&#x20;               draftId: draftId,

&#x20;               campaignId: campId,

&#x20;               recipient: recip,

&#x20;               messageId: rfcId || msgId || draftId,

&#x20;               eventDate: sentDate.toISOString()

&#x20;             });

&#x20;             recipientSet\[recip] = true;

&#x20;           }

&#x20;         } catch (sentSearchErr) {}

&#x20;       }

&#x20;     }

&#x20;   }



&#x20;   if (!partial) {

&#x20;     cursor.stage = 'bounces';

&#x20;     cursor.draftIndex = trackedDrafts.length;

&#x20;     cursor.bounceStart = 0;

&#x20;   }

&#x20; }



&#x20; // 2. Paginate verified DSN/NDR bounce notices (filtering out outbound emails in the same thread)

&#x20; if (!partial \&\& cursor.stage === 'bounces') {

&#x20;   const bounceQuery = 'from:(mailer-daemon OR postmaster) newer\_than:' + lookbackDays + 'd';

&#x20;   let bounceStart = cursor.bounceStart;



&#x20;   while (true) {

&#x20;     if (searchesPerformed > 0 \&\& Date.now() >= pollDeadlineMs) {

&#x20;       partial = true;

&#x20;       nextCursor = {

&#x20;         stage: 'bounces',

&#x20;         draftIndex: trackedDrafts.length,

&#x20;         bounceStart: bounceStart,

&#x20;         recipChunkIndex: 0,

&#x20;         replyStart: 0

&#x20;       };

&#x20;       break;

&#x20;     }



&#x20;     searchesPerformed++;

&#x20;     const bounceThreads = GmailApp.search(bounceQuery, bounceStart, RELAY\_POLL\_PAGE\_SIZE\_) || \[];



&#x20;     bounceThreads.forEach(function(thread) {

&#x20;       const msgs = thread.getMessages();

&#x20;       msgs.forEach(function(msg) {

&#x20;         try {

&#x20;           if (msg.isDraft()) return;

&#x20;         } catch (e) {}



&#x20;         const msgFrom = extractRelayEmailAddress\_(msg.getFrom());

&#x20;         if (msgFrom \&\& ownInfo.ownMap\[msgFrom]) return; // Never parse our own outbound message as a bounce



&#x20;         const subject = String(msg.getSubject() || '');

&#x20;         const plainBody = String(msg.getPlainBody() || '');

&#x20;         let raw = '';

&#x20;         try { raw = msg.getRawContent() || ''; } catch (e) { raw = plainBody; }



&#x20;         if (!isRelayDsnBounceMessage\_(msgFrom, subject, plainBody, raw)) return;



&#x20;         const parsed = parseRelaySmtpBounceDetails\_(subject, plainBody, raw, ownInfo.ownMap);

&#x20;         if (!parsed.recipient) return;



&#x20;         const hasDiagnosticSignal = parsed.smtpCode !== 'UNKNOWN' ||

&#x20;           /Final-Recipient:|X-Failed-Recipients:|Diagnostic-Code:|report-type=delivery-status/i.test(raw);

&#x20;         if (!hasDiagnosticSignal) return;



&#x20;         const msgId = msg.getId() || '';

&#x20;         const dedupeKey = (msgId || parsed.originalMessageId || '') + '|' + parsed.recipient + '|' + parsed.smtpCode;

&#x20;         if (seenBounceKeys\[dedupeKey]) return;

&#x20;         seenBounceKeys\[dedupeKey] = true;



&#x20;         bounces.push({

&#x20;           messageId: msgId,

&#x20;           originalMessageId: parsed.originalMessageId,

&#x20;           recipient: parsed.recipient,

&#x20;           smtpCode: parsed.smtpCode,

&#x20;           bounceType: parsed.bounceType,

&#x20;           reason: parsed.reason,

&#x20;           eventDate: (msg.getDate() || new Date()).toISOString()

&#x20;         });

&#x20;       });

&#x20;     });



&#x20;     if (bounceThreads.length < RELAY\_POLL\_PAGE\_SIZE\_) {

&#x20;       cursor.stage = 'replies';

&#x20;       cursor.recipChunkIndex = 0;

&#x20;       cursor.replyStart = 0;

&#x20;       break;

&#x20;     }

&#x20;     bounceStart += bounceThreads.length;

&#x20;   }

&#x20; }



&#x20; // 3. Paginate replies strictly matching tracked campaign recipients (sorted for deterministic chunking)

&#x20; if (!partial \&\& cursor.stage === 'replies') {

&#x20;   const recipList = Object.keys(recipientSet).sort();

&#x20;   let idx = cursor.recipChunkIndex;

&#x20;   let replyStart = cursor.replyStart;



&#x20;   while (idx < recipList.length) {

&#x20;     const chunk = recipList.slice(idx, idx + RELAY\_REPLY\_RECIPIENT\_CHUNK\_SIZE\_);

&#x20;     const query = 'in:anywhere newer\_than:' + lookbackDays + 'd -from:mailer-daemon -from:postmaster (' +

&#x20;       chunk.map(function(addr) { return 'from:' + addr; }).join(' OR ') + ')';



&#x20;     while (true) {

&#x20;       if (searchesPerformed > 0 \&\& Date.now() >= pollDeadlineMs) {

&#x20;         partial = true;

&#x20;         nextCursor = {

&#x20;           stage: 'replies',

&#x20;           draftIndex: trackedDrafts.length,

&#x20;           bounceStart: 0,

&#x20;           recipChunkIndex: idx,

&#x20;           replyStart: replyStart

&#x20;         };

&#x20;         break;

&#x20;       }



&#x20;       searchesPerformed++;

&#x20;       const replyThreads = GmailApp.search(query, replyStart, RELAY\_POLL\_PAGE\_SIZE\_) || \[];



&#x20;       replyThreads.forEach(function(thread) {

&#x20;         const msgs = thread.getMessages();

&#x20;         msgs.forEach(function(msg) {

&#x20;           try {

&#x20;             if (msg.isDraft()) return;

&#x20;           } catch (e) {}



&#x20;           const sender = extractRelayEmailAddress\_(msg.getFrom());

&#x20;           if (!sender || ownInfo.ownMap\[sender] || !recipientSet\[sender]) return;



&#x20;           const subj = String(msg.getSubject() || '');

&#x20;           const plainBody = String(msg.getPlainBody() || '');

&#x20;           if (isRelayDsnBounceMessage\_(sender, subj, plainBody, '')) return;



&#x20;           let rfcId = '';

&#x20;           let inReplyTo = '';

&#x20;           try { rfcId = msg.getHeader('Message-ID') || ''; } catch (e) {}

&#x20;           try { inReplyTo = msg.getHeader('In-Reply-To') || ''; } catch (e) {}



&#x20;           const cleanSubj = subj.slice(0, 120);

&#x20;           const bodySnippet = extractRelayNewReplySnippet\_(msg, plainBody);



&#x20;           replies.push({

&#x20;             messageId: rfcId || msg.getId() || '',

&#x20;             inReplyTo: inReplyTo,

&#x20;             recipient: sender,

&#x20;             subject: cleanSubj,

&#x20;             bodySnippet: bodySnippet,

&#x20;             reason: 'Reply received: ' + cleanSubj,

&#x20;             eventDate: (msg.getDate() || new Date()).toISOString()

&#x20;           });

&#x20;         });

&#x20;       });



&#x20;       if (replyThreads.length < RELAY\_POLL\_PAGE\_SIZE\_) {

&#x20;         idx += RELAY\_REPLY\_RECIPIENT\_CHUNK\_SIZE\_;

&#x20;         replyStart = 0;

&#x20;         break;

&#x20;       }

&#x20;       replyStart += replyThreads.length;

&#x20;     }



&#x20;     if (partial) break;

&#x20;   }

&#x20; }



&#x20; return {

&#x20;   success: true,

&#x20;   action: 'pollEvents',

&#x20;   mailbox: primaryMailbox,

&#x20;   partial: partial,

&#x20;   nextCursor: nextCursor,

&#x20;   promotedDrafts: promotedDrafts,

&#x20;   bounces: bounces,

&#x20;   replies: replies

&#x20; };

}



/\*\*

&#x20;\* Extracts ONLY the prospect's newly written reply text (max 500 chars),

&#x20;\* stripping HTML quote containers, reply headers, '>' quoted lines, mobile

&#x20;\* signature boilerplate, and standard CASL / opt-out footers so quoted

&#x20;\* original messages never leak or trigger false opt-out suppressions.

&#x20;\*/

function extractRelayNewReplySnippet\_(msg, preloadedPlainBody) {

&#x20; let htmlBody = '';

&#x20; try {

&#x20;   htmlBody = String(msg.getBody() || '');

&#x20; } catch (e) {}



&#x20; let cleaned = '';

&#x20; if (htmlBody) {

&#x20;   cleaned = cleanRelayReplyText\_(htmlBody);

&#x20; }

&#x20; if (!cleaned) {

&#x20;   const plain = preloadedPlainBody !== undefined

&#x20;     ? String(preloadedPlainBody || '')

&#x20;     : String((msg \&\& msg.getPlainBody \&\& msg.getPlainBody()) || '');

&#x20;   if (plain) {

&#x20;     cleaned = cleanRelayReplyText\_(plain);

&#x20;   }

&#x20; }



&#x20; return cleaned ? cleaned.slice(0, 500) : '';

}



function cleanRelayReplyText\_(rawReplyBody) {

&#x20; let text = String(rawReplyBody || '');

&#x20; if (!text) return '';



&#x20; // Remove HTML quote containers (Gmail / Outlook / Apple Mail) before stripping tags

&#x20; text = text

&#x20;   .replace(/<style\[^>]\*>\[\\s\\S]\*?<\\/style>/gi, ' ')

&#x20;   .replace(/<script\[^>]\*>\[\\s\\S]\*?<\\/script>/gi, ' ')

&#x20;   .replace(/<div\[^>]\*class\\s\*=\\s\*\["']?\[^"'>]\*gmail\_quote\[^"'>]\*\["']?\[^>]\*>\[\\s\\S]\*/gi, '\\n')

&#x20;   .replace(/<div\[^>]\*id\\s\*=\\s\*\["']?divRplyFwdMsg\["']?\[^>]\*>\[\\s\\S]\*/gi, '\\n')

&#x20;   .replace(/<blockquote\\b\[\\s\\S]\*?<\\/blockquote>/gi, '\\n')

&#x20;   .replace(/<hr\\b\[^>]\*>\[\\s\\S]\*(?=<b\\b\[^>]\*>\\s\*From:|\\bFrom:\\s)/gi, '\\n')

&#x20;   .replace(/<br\\s\*\\/?>/gi, '\\n')

&#x20;   .replace(/<\\/(?:p|div|tr|li|h\[1-6])>/gi, '\\n')

&#x20;   .replace(/<\[^>]+>/g, ' ')

&#x20;   .replace(/\&nbsp;/gi, ' ')

&#x20;   .replace(/\&quot;/gi, '"')

&#x20;   .replace(/\&apos;|\&#39;/gi, "'")

&#x20;   .replace(/\&lt;/gi, '<')

&#x20;   .replace(/\&gt;/gi, '>')

&#x20;   .replace(/\&amp;/gi, '\&')

&#x20;   .replace(/\\r\\n?/g, '\\n');



&#x20; // Remove standard CASL / B2B opt-out footer if quoted without '>' markers

&#x20; text = text.replace(

&#x20;   /If this isn't relevant or you'd prefer not to receive future emails from us,?\\s\*simply reply\\s\*"?Unsubscribe"?\\s\*or\\s\*"?Opt out"?\[\\s\\S]{0,220}?(?:promptly\\.?|$)/gi,

&#x20;   ''

&#x20; );



&#x20; // Truncate at standard reply / forward thread boundaries (including day-first \& wrapped headers)

&#x20; const threadSplitPatterns = \[

&#x20;   /(?:^|\\n)\\s\*On\\s+(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun|\\d{1,4}\[\\/.-]\\d{1,2}|\\d{1,2}\\s+\[A-Z]\[a-z]{2,8}|\[A-Z]\[a-z]{2,8}\\s+\\d{1,2})\[\\s\\S]{0,240}?\\bwrote:\\s\*(?:\\n|$)/i,

&#x20;   /(?:^|\\n)\\s\*-{2,}\\s\*Original Message\\s\*-{2,}/i,

&#x20;   /(?:^|\\n)\\s\*\_{5,}\\s\*(?:\\n|$)/,

&#x20;   /(?:^|\\n)\\s\*Begin forwarded message:/i,

&#x20;   /(?:^|\\n)\\s\*From:\\s+\[^\\n]+\\n\\s\*(?:Sent|Date):\\s+/i

&#x20; ];



&#x20; for (let i = 0; i < threadSplitPatterns.length; i++) {

&#x20;   const m = text.match(threadSplitPatterns\[i]);

&#x20;   if (m \&\& typeof m.index === 'number') {

&#x20;     text = text.slice(0, m.index);

&#x20;   }

&#x20; }



&#x20; // Drop quoted lines ('>') and common mobile client footers

&#x20; const keptLines = text.split('\\n').filter(function(line) {

&#x20;   const trimmed = line.trim();

&#x20;   if (!trimmed) return false;

&#x20;   if (/^>+/.test(trimmed)) return false;

&#x20;   if (/^(?:Sent from my (?:iPhone|iPad|Galaxy|Android|Pixel)|Get Outlook for (?:iOS|Android))\\b/i.test(trimmed)) {

&#x20;     return false;

&#x20;   }

&#x20;   return true;

&#x20; });



&#x20; return keptLines.join(' ').replace(/\\s+/g, ' ').trim();

}



/\*\*

&#x20;\* Finds the newest non-draft outbound message sent to `recip`, ensuring that

&#x20;\* prospect replies in the same thread are never mistaken for the sent message.

&#x20;\*/

function findMatchingSentOutboundMessage\_(sentThreads, recip, ownMap, minSentMs) {

&#x20; if (!sentThreads || sentThreads.length === 0) return null;



&#x20; for (let t = 0; t < sentThreads.length; t++) {

&#x20;   const msgs = sentThreads\[t].getMessages() || \[];

&#x20;   for (let m = msgs.length - 1; m >= 0; m--) {

&#x20;     const msg = msgs\[m];

&#x20;     try {

&#x20;       if (msg.isDraft()) continue;

&#x20;     } catch (e) {}



&#x20;     const fromAddr = extractRelayEmailAddress\_(msg.getFrom());

&#x20;     if (fromAddr === recip) continue;

&#x20;     if (Object.keys(ownMap).length > 0 \&\& fromAddr \&\& !ownMap\[fromAddr]) continue;



&#x20;     const toField = (String(msg.getTo() || '') + ',' + String(msg.getCc() || '')).toLowerCase();

&#x20;     if (toField.indexOf(recip) < 0) continue;



&#x20;     if (minSentMs > 0) {

&#x20;       const msgTime = msg.getDate() ? msg.getDate().getTime() : 0;

&#x20;       if (msgTime \&\& msgTime < minSentMs) continue;

&#x20;     }



&#x20;     return msg;

&#x20;   }

&#x20; }



&#x20; return null;

}



/\*\*

&#x20;\* Verifies a message is a genuine DSN/NDR delivery failure notice.

&#x20;\*/

function isRelayDsnBounceMessage\_(fromAddr, subject, plainBody, rawContent) {

&#x20; const fromLow = String(fromAddr || '').toLowerCase();

&#x20; const subjLow = String(subject || '').toLowerCase();

&#x20; const rawStr = String(rawContent || '');



&#x20; const isDsnSender = /(?:mailer-daemon|postmaster|mail-daemon|bounces?@|return@)/i.test(fromLow);

&#x20; const hasDsnSubject = /(?:delivery status notification|mail delivery subsystem|undeliverable|returned mail|failure notice|delivery has failed|couldn't be delivered|could not be delivered|message not delivered|address not found|undelivered mail)/i.test(subjLow);

&#x20; const hasDsnHeaders = /(?:Final-Recipient:|X-Failed-Recipients:|report-type=delivery-status)/i.test(rawStr);



&#x20; if (isDsnSender \&\& (hasDsnSubject || hasDsnHeaders || /5\\d{2}|4\\d{2}|Diagnostic-Code:/i.test(plainBody || rawStr))) {

&#x20;   return true;

&#x20; }

&#x20; if (hasDsnHeaders \&\& hasDsnSubject) {

&#x20;   return true;

&#x20; }

&#x20; return false;

}



function parseRelaySmtpBounceDetails\_(subject, plainBody, rawContent, ownMap) {

&#x20; const plainStr = String(plainBody || '');

&#x20; const rawStr = String(rawContent || '');

&#x20; const combined = plainStr + '\\n' + rawStr;

&#x20; const selfMap = ownMap || {};



&#x20; // Isolate embedded original message section (message/rfc822 or "Original message")

&#x20; // so outer DSN headers (like the DSN's own Message-ID and To:) are not misread.

&#x20; let embeddedRfc822 = '';

&#x20; const rfcSplit = rawStr.split(/Content-Type:\\s\*message\\/rfc822\[^\\r\\n]\*|---+\\s\*Original message\\s\*---+/i);

&#x20; if (rfcSplit \&\& rfcSplit.length > 1) {

&#x20;   embeddedRfc822 = rfcSplit.slice(1).join('\\n');

&#x20; }



&#x20; // 1. Extract bounced recipient (never matching mailer-daemon, postmaster, or own addresses)

&#x20; let recipient = '';

&#x20; const recipPatterns = \[

&#x20;   /Final-Recipient:\\s\*(?:rfc822;)?\\s\*(\[^\\s<>;"'\\r\\n]+@\[^\\s<>;"'\\r\\n]+)/i,

&#x20;   /Original-Recipient:\\s\*(?:rfc822;)?\\s\*(\[^\\s<>;"'\\r\\n]+@\[^\\s<>;"'\\r\\n]+)/i,

&#x20;   /X-Failed-Recipients:\\s\*(\[^\\s<>;"',\\r\\n]+@\[^\\s<>;"',\\r\\n]+)/i,

&#x20;   /(?:delivery to the following recipient failed permanently|wasn't delivered to|undeliverable to|could not be delivered to|address not found)\[:\\s]+(\[^\\s<>;"'\\r\\n]+@\[^\\s<>;"'\\r\\n]+)/i

&#x20; ];



&#x20; for (let i = 0; i < recipPatterns.length; i++) {

&#x20;   const m = combined.match(recipPatterns\[i]);

&#x20;   if (m \&\& m\[1]) {

&#x20;     const candidate = m\[1].trim().toLowerCase().replace(/\[.,;>]+$/, '');

&#x20;     if (candidate.indexOf('mailer-daemon') < 0 \&\& candidate.indexOf('postmaster') < 0 \&\& !selfMap\[candidate]) {

&#x20;       recipient = candidate;

&#x20;       break;

&#x20;     }

&#x20;   }

&#x20; }



&#x20; if (!recipient) {

&#x20;   const fallbackSearchText = (embeddedRfc822 || plainStr);

&#x20;   const toMatch = fallbackSearchText.match(/^To:\\s\*(?:\[^<\\r\\n]\*<)?(\[^\\s<>;"',\\r\\n]+@\[^\\s<>;"',\\r\\n]+)/im);

&#x20;   if (toMatch \&\& toMatch\[1]) {

&#x20;     const candidate = toMatch\[1].trim().toLowerCase().replace(/\[.,;>]+$/, '');

&#x20;     if (candidate.indexOf('mailer-daemon') < 0 \&\& candidate.indexOf('postmaster') < 0 \&\& !selfMap\[candidate]) {

&#x20;       recipient = candidate;

&#x20;     }

&#x20;   }

&#x20; }



&#x20; // 2. Prioritize Original-Message-ID / In-Reply-To / embedded message/rfc822 Message-ID

&#x20; //    (Never grab the DSN wrapper's own top-level Message-ID header)

&#x20; let originalMessageId = '';

&#x20; const priorityIdMatch =

&#x20;   combined.match(/(?:In-Reply-To|Original-Message-ID|X-Original-Message-ID):\\s\*(<\[^>]+>)/i) ||

&#x20;   (embeddedRfc822 ? embeddedRfc822.match(/^Message-ID:\\s\*(<\[^>]+>)/im) : null) ||

&#x20;   plainStr.match(/Message-ID:\\s\*(<\[^>]+>)/i);



&#x20; if (priorityIdMatch \&\& priorityIdMatch\[1]) {

&#x20;   originalMessageId = priorityIdMatch\[1].trim();

&#x20; }



&#x20; // 3. Extract SMTP status code strictly from diagnostic/status sections or plainBody

&#x20; const diagnosticSection = (plainStr + '\\n' + (rawStr.match(/Diagnostic-Code:\[\\s\\S]{0,600}/i) || \[''])\[0]);

&#x20; let smtpCode = 'UNKNOWN';



&#x20; const smtpFullMatch =

&#x20;   diagnosticSection.match(/\\b(\[45]\\d{2})\[\\s-]+(\[45]\\.\\d{1,3}\\.\\d{1,3})\\b/) ||

&#x20;   combined.match(/\\b(\[45]\\d{2})\[\\s-]+(\[45]\\.\\d{1,3}\\.\\d{1,3})\\b/);



&#x20; if (smtpFullMatch) {

&#x20;   smtpCode = smtpFullMatch\[1] + ' ' + smtpFullMatch\[2];

&#x20; } else {

&#x20;   const statusMatch = combined.match(/^Status:\\s\*(\[45]\\.\\d{1,3}\\.\\d{1,3})/im);

&#x20;   const explicitCodeMatch =

&#x20;     diagnosticSection.match(/(?:Diagnostic-Code:\[^\\r\\n]\*|Remote server returned\[^\\r\\n]\*|SMTP error\[^\\r\\n]\*|The response(?:\\s+from the remote server)?\\s+was:\[\\s\\S]{0,120}?)\\b(\[45]\\d{2})\\b/i) ||

&#x20;     plainStr.match(/\\b(\[45]\[0-5]\\d)\\b/);



&#x20;   if (explicitCodeMatch \&\& statusMatch) {

&#x20;     smtpCode = explicitCodeMatch\[1] + ' ' + statusMatch\[1];

&#x20;   } else if (explicitCodeMatch) {

&#x20;     smtpCode = explicitCodeMatch\[1];

&#x20;   } else if (statusMatch) {

&#x20;     smtpCode = statusMatch\[1];

&#x20;   }

&#x20; }



&#x20; // 4. Extract reason

&#x20; let reason = '';

&#x20; const diagMatch = combined.match(/Diagnostic-Code:\\s\*(?:smtp;)?\\s\*(\[^\\r\\n]+(?:\\r?\\n\[ \\t]+\[^\\r\\n]+)?)/i) ||

&#x20;   combined.match(/Remote server returned\\s\*'(\[^']+)'/i);

&#x20; if (diagMatch \&\& diagMatch\[1]) {

&#x20;   reason = diagMatch\[1].replace(/\\s+/g, ' ').trim();

&#x20; } else {

&#x20;   reason = String(subject || '').trim() || plainStr.replace(/\\s+/g, ' ').trim().slice(0, 220);

&#x20; }



&#x20; // 5. Classify Hard vs. Soft bounce

&#x20; const codeLead = smtpCode.charAt(0);

&#x20; const reasonLow = (reason + ' ' + String(subject || '')).toLowerCase();

&#x20; let bounceType = 'Soft';



&#x20; if (codeLead === '4' ||

&#x20;     smtpCode.indexOf('552') === 0 ||

&#x20;     smtpCode.indexOf('5.2.2') >= 0 ||

&#x20;     smtpCode.indexOf('5.4.7') >= 0 ||

&#x20;     reasonLow.indexOf('mailbox full') >= 0 ||

&#x20;     reasonLow.indexOf('over quota') >= 0 ||

&#x20;     reasonLow.indexOf('temporarily') >= 0 ||

&#x20;     reasonLow.indexOf('try again') >= 0 ||

&#x20;     reasonLow.indexOf('rate limit') >= 0 ||

&#x20;     reasonLow.indexOf('throttl') >= 0 ||

&#x20;     reasonLow.indexOf('greylist') >= 0) {

&#x20;   bounceType = 'Soft';

&#x20; } else if (codeLead === '5' ||

&#x20;     reasonLow.indexOf('user unknown') >= 0 ||

&#x20;     reasonLow.indexOf('does not exist') >= 0 ||

&#x20;     reasonLow.indexOf('recipientnotfound') >= 0 ||

&#x20;     reasonLow.indexOf('bad-mailbox') >= 0 ||

&#x20;     reasonLow.indexOf('no such user') >= 0 ||

&#x20;     reasonLow.indexOf('domain not found') >= 0 ||

&#x20;     reasonLow.indexOf('address not found') >= 0 ||

&#x20;     reasonLow.indexOf('permanent') >= 0) {

&#x20;   bounceType = 'Hard';

&#x20; }



&#x20; return {

&#x20;   recipient: recipient,

&#x20;   originalMessageId: originalMessageId,

&#x20;   smtpCode: smtpCode,

&#x20;   bounceType: bounceType,

&#x20;   reason: reason.slice(0, 350)

&#x20; };

}



function sanitizeRelaySearchEmail\_(email) {

&#x20; return String(email || '')

&#x20;   .trim()

&#x20;   .toLowerCase()

&#x20;   .replace(/\["'<>\\\\]/g, '');

}



function extractRelayEmailAddress\_(headerStr) {

&#x20; const s = String(headerStr || '').trim();

&#x20; const angle = s.match(/<(\[^>]+@\[^>]+)>/);

&#x20; if (angle \&\& angle\[1]) return angle\[1].trim().toLowerCase();

&#x20; const plain = s.match(/(\[^\\s<>;"']+@\[^\\s<>;"']+)/);

&#x20; return plain \&\& plain\[1] ? plain\[1].trim().toLowerCase() : '';

}



function authorizeRelayPermissions() {

&#x20; GmailApp.getDrafts();

&#x20; GmailApp.getAliases();

&#x20; GmailApp.search('in:sent', 0, 1);

&#x20; Logger.log('Gmail Draft, Alias, Send \& Deliverability Read permissions authorized for: ' + getRelayMailboxEmail\_());

}



function getRelayMailboxEmail\_() {

&#x20; try {

&#x20;   return Session.getActiveUser().getEmail() || 'Client Workspace';

&#x20; } catch (e) {

&#x20;   return 'Client Workspace';

&#x20; }

}



function jsonResponse\_(obj) {

&#x20; return ContentService

&#x20;   .createTextOutput(JSON.stringify(obj))

&#x20;   .setMimeType(ContentService.MimeType.JSON);

}



