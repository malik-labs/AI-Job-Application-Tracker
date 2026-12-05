<h1 align="center">AI Job Application Tracker</h1>

<p align="center">
<b>A serverless automation that reads my job emails with AI, keeps a live tracker up to date and alerts me on Discord. Zero servers, £0 hosting.</b>
</p>

<p align="center">
<img src="https://img.shields.io/badge/Google_Apps_Script-4285F4?style=flat&logo=google&logoColor=white" alt="Google Apps Script"/>
<img src="https://img.shields.io/badge/JavaScript_(V8)-F7DF1E?style=flat&logo=javascript&logoColor=black" alt="JavaScript"/>
<img src="https://img.shields.io/badge/OpenAI_API-GPT--5.4_mini-412991?style=flat" alt="OpenAI API"/>
<img src="https://img.shields.io/badge/Google_Sheets-34A853?style=flat&logo=googlesheets&logoColor=white" alt="Google Sheets"/>
<img src="https://img.shields.io/badge/Discord_Webhooks-5865F2?style=flat&logo=discord&logoColor=white" alt="Discord Webhooks"/>
<img src="https://img.shields.io/badge/Status-Live-2EA043?style=flat" alt="Live"/>
</p>

I apply to a lot of first-line IT roles, and keeping track of who replied, who rejected me and which assessment was due when was turning into a mess. So I built a system that does it for me. Every job email that lands in my applications inbox is forwarded to Gmail, read by an AI model, and turned into a structured row in a Google Sheet. Every change is posted to Discord, and I get reminders before every deadline. It runs entirely on Google's infrastructure, so there's no server to host or keep switched on.

<p align="center">
<img src="images/dashboard.png" alt="Job Search HQ dashboard: KPI cards, pipeline bars, upcoming deadlines and latest activity"/>
<br><sub>The live dashboard after its first real run. Company names and email addresses in my screenshots have been changed for privacy.</sub>
</p>

<h2>How It Works</h2>

<p align="center">
<img src="images/workflow-diagram.png" alt="Workflow diagram: 1 listen to job emails and update the tracker, 2 notify on every change, 3 remind before deadlines, 4 safety nets"/>
</p>

1. **Listen and update (every 10 minutes):** Gmail is searched for new mail sent to my job inbox. Each new email is de-duplicated, sent to **GPT-5.4 mini**, and returned as strict JSON (company, role, location, status, deadline, confidence). The script then **validates** that answer before anything touches the sheet.
2. **Notify (instant):** every row the script creates or changes is posted to a Discord channel, with a link straight to the email.
3. **Remind (daily at 10:00):** rows that still need action get a reminder **7, 4 and 1 days** before the deadline and on the day itself, and never twice for the same threshold.
4. **Safety nets (always on):** failures alert me, a stuck email gets quarantined after 3 tries instead of blocking the queue, and a **forwarding watchdog** checks that the email pipeline itself is alive (see [Forwarding Watchdog](#forwarding-watchdog)).

<h2>Skills Demonstrated</h2>

- **Event-driven automation design:** time-driven triggers, idempotent processing (message-ID de-duplication plus a one-hour overlap window so no email is ever missed or handled twice), and a script lock so runs can't overlap
- **REST API integration:** OpenAI Chat Completions in JSON mode and Discord webhooks, with retries, back-off and `429 retry_after` handling
- **AI guardrails:** a strict output schema, email content treated as untrusted input (prompt-injection defence), and every AI field checked by code before it can change a record
- **Data integrity rules:** a status state machine that blocks downgrades (a late "thanks for applying" can't undo an interview invite), company and role matching with name normalisation (location breaks ties when the same role exists in two offices), and review flags instead of guesses
- **Safe schema migrations:** adding the LOCATION column upgrades an existing sheet in place: data, dropdowns and dashboard formulas shift across automatically, and an unrecognised layout is refused rather than written to
- **Secrets management:** API keys kept in Script Properties, never in the source code, on a prepaid account that can't overspend
- **Reliability engineering:** a Discord outbox that queues and retries rate-limited alerts in order, de-duplicated error alerts, an email fallback, poison-message quarantine and a forwarding heartbeat
- **Spreadsheet engineering:** data validation, conditional formatting and a live dashboard built entirely from formulas (`FILTER`, `SORTN`, `SPARKLINE`, `SUMPRODUCT`)
- **Debugging in production:** found and fixed a bug where new rows landed at row 1001 (see [What I Learned](#what-i-learned))

<h2>Environments and Technologies Used</h2>

- Google Apps Script (V8 JavaScript runtime) and time-driven triggers
- Gmail, Google Sheets and Outlook.com (mail forwarding)
- OpenAI API (GPT-5.4 mini, JSON mode)
- Discord webhooks
- Git and GitHub

<h2>At a Glance</h2>

| | |
|---|---|
| **Runs on** | Google Apps Script: serverless, nothing to host |
| **Triggers** | Email check every 10 min · reminders daily at 10:00 · sheet edits · forwarding test every 3 h |
| **AI model** | GPT-5.4 mini, structured JSON output |
| **Code** | ~1,400 lines of JavaScript in [`src/Code.gs`](src/Code.gs), 67 functions, plus a 30-line [`src/canary-sender.gs`](src/canary-sender.gs) |
| **Running cost** | £0 hosting · AI under 1p per email (a $5 top-up lasts weeks to months) |
| **Outputs** | Applications tab · Dashboard tab · Log tab (audit trail) · Discord alerts |

<h2>Before and After</h2>

<p align="center">
<img src="images/before-after.png" alt="Before: a plain spreadsheet. After: the Job Search HQ dashboard"/>
</p>

The first version was a working but plain spreadsheet. I then added a design layer (`styleTracker()`): a **Dashboard** tab with KPI cards, a pipeline chart and live deadline and activity lists, plus status pills, overdue highlighting and a consistent Inter / dark-header theme across every tab. All of it is generated by code, so the whole look can be rebuilt in one click.

<h2>Discord Alerts</h2>

<p align="center">
<img src="images/discord-alerts.png" alt="Discord channel: connection test, a self-reported error, and a new application alert with summary and email link"/>
</p>

The first message is the connection test from `setup`. The 🛠️ message is a safety net doing its job: Discord briefly rate-limited the webhook (error 1015), and instead of failing silently the tracker reported it. That led me to add an **outbox**: alerts that can't be delivered are saved and re-sent in order on the next run, so none are lost. The last message is a real application alert, with the company, role, what happened and a link that opens the original email.

<h2>The Audit Trail</h2>

<p align="center">
<img src="images/log.png" alt="Log tab: each processed email with sender, subject, result and the AI's one-line summary"/>
</p>

Every email the script touches is logged with what it decided and why, so nothing happens silently. The first two rows are my own test emails. The AI marked them **Ignored**, because a "thanks for applying" email sent from my personal address isn't a real employer update. That's the guardrail working: spoofed or self-sent messages can't create fake applications. The real LinkedIn, Workable and recruiter emails below it were all turned into rows correctly.

<h2>Engineering Decisions</h2>

This project was inspired by a [TikTok n8n workflow by @yusefbuilds](https://github.com/yusefzzz/n8n-automatic-application-updates). I studied the original workflow file, kept the idea of three stages, and rebuilt it differently:

| | Original (n8n) | My version (Apps Script) |
|---|---|---|
| **Hosting** | Needs an always-on n8n server | Runs on Google's servers for free |
| **Matching rows** | Matches on company only, so two roles at one company overwrite each other | Company **and** role, with name normalisation |
| **Time zones** | Prompt hard-codes "UTC+1 (London)", an hour out in winter | Real `Europe/London` time zone, clock-change safe |
| **AI output** | Written straight into the sheet | Validated first. Unsure answers are flagged for review |
| **Edge cases** | Crashes on HTML-only emails and deadlines without a time | Handles both |
| **Reminders** | Exact match on 7/4/1 days, so a missed run means a missed reminder | Threshold tracking, so it catches up |
| **Notifications** | Fires on any sheet edit, including my own | Only for changes the system makes |
| **Job offers** | No offer status | `OFFER` status and alert |
| **Discord** | Requires a Discord bot | A single webhook URL |

<h2>Cost</h2>

| Item | Cost |
|---|---|
| Google Apps Script, Gmail, Sheets | Free |
| Discord webhook | Free |
| OpenAI API (GPT-5.4 mini) | ~0.3p per email typical, under 1p worst case |
| **At 5–10 applications a day** | **about £3–8 a month** |

The OpenAI account is **prepaid with auto-reload turned off**, so spending can never run past the balance. If the credit runs out, the script stops calling the AI and tells me on Discord.

---

<h2>Setup Guide</h2>

The full setup takes about 25 minutes. I've only included screenshots for the steps that aren't obvious.

1. [Forward the job inbox to Gmail](#step-1-forward-the-job-inbox-to-gmail)
2. [Create a Discord webhook](#step-2-create-a-discord-webhook)
3. [Get an OpenAI API key and add credit](#step-3-get-an-openai-api-key-and-add-credit)
4. [Create the sheet and paste the code](#step-4-create-the-sheet-and-paste-the-code)
5. [Store the keys as Script Properties](#step-5-store-the-keys-as-script-properties)
6. [Run setup](#step-6-run-setup)
7. [Apply the design and test](#step-7-apply-the-design-and-test)
8. [Turn on the forwarding watchdog](#step-8-turn-on-the-forwarding-watchdog)

### Step 1: Forward the job inbox to Gmail

My applications go to a dedicated Outlook address, but Apps Script reads Gmail, so the first job is forwarding.

<p align="center">
<img src="images/setup/S01-outlook-forwarding.png" alt="Outlook settings: Forwarding and IMAP, Enable forwarding toggle, Save button"/>
</p>

In Outlook go to Settings › Email › **Forwarding and IMAP (1)** and switch on **Enable forwarding (2)**. The step that caught me out was **Save (3)**: it sits at the very bottom of the panel, and the toggle looks on even when it hasn't been saved. Until I clicked it, nothing was forwarded.

<p align="center">
<img src="images/setup/S02-outlook-forwarding-on.png" alt="Forwarding enabled with the Gmail address entered and Keep a copy ticked"/>
</p>

Enter the Gmail address and tick **Keep a copy of forwarded messages** so the original stays in Outlook. Forwarding only applies to emails that arrive *after* it's saved.

**Add a second route.** Outlook pauses forwarding from time to time until you sign in and verify again. As a backup, also create an inbox rule (Settings › Mail › Rules › **Add new rule**: condition *Apply to all messages*, action **Redirect to** your Gmail address). If both routes deliver the same email, the script spots the matching Message-ID and processes it once. Add your Gmail address to **Junk email › Safe senders** too, so nothing gets filtered on the way.

### Step 2: Create a Discord webhook

<p align="center">
<img src="images/setup/S03-discord-webhook.png" alt="Discord channel settings: Integrations, New Webhook, Copy Webhook URL"/>
</p>

Hover over the channel, click the gear icon, then go to **Integrations (1)** › Webhooks › **New Webhook (2)** › **Copy Webhook URL (3)**. The webhook's name and picture can be changed any time without breaking anything. Deleting the webhook changes the URL.

### Step 3: Get an OpenAI API key and add credit

<p align="center">
<img src="images/setup/S04-openai-key-and-credit.png" alt="OpenAI platform: API Keys in the sidebar and a 5 dollar credit balance"/>
</p>

On platform.openai.com, create a project (mine is *Job Tracker*) and add **$5 of credit**, the minimum top-up, with auto-reload switched **off**. Then create a key under **API Keys**. Setting the key's permissions to *Restricted* with only *Model capabilities: Write* means a leaked key couldn't do anything else. Copy the single line starting `sk-`, not the sample `curl` command shown next to it.

### Step 4: Create the sheet and paste the code

Create a new Google Sheet, open **Extensions › Apps Script**, delete the sample code and paste in everything from [`src/Code.gs`](src/Code.gs). Change `JOB_EMAILS` near the top to your own job inbox address and press **Ctrl+S**. The script has to be opened from the sheet (not from script.google.com directly), so that it's attached to it.

### Step 5: Store the keys as Script Properties

<p align="center">
<img src="images/setup/S05-script-properties.png" alt="Apps Script project settings: script properties for the Discord webhook and OpenAI key"/>
</p>

Click the gear icon on the left of the Apps Script editor (Project Settings), set the time zone to **London**, then add two properties with the names exactly as shown and your secrets as the values. Then click **Save script properties**. Keeping secrets here means they never appear in the code, or in this repo.

### Step 6: Run setup

<p align="center">
<img src="images/setup/S06-function-picker-gotcha.png" alt="Apps Script toolbar: the function picker defaults to onOpen"/>
</p>

The step that wasn't obvious: the dropdown to the right of **Debug** is the *function picker*, and it defaults to `onOpen`. Clicking Run with that selected finishes instantly and does nothing useful.

<p align="center">
<img src="images/setup/S07-run-setup.png" alt="Apps Script: setup selected, Run button, execution log showing Discord and OpenAI both working"/>
</p>

Pick **`setup` (1)**, click **Run (2)** and allow the permissions prompt (Google warns the app is unverified, which is expected for your own script). The log confirms **"Discord and OpenAI both working" (3)**, and a test message appears in Discord. The gear **(4)** is where the Script Properties from Step 5 live.

`setup` builds the Applications and Log tabs, adds the dropdowns and checkboxes, and creates both triggers. It removes any old copies first, so running it again never duplicates them.

### Step 7: Apply the design and test

Select **`styleTracker`** in the same picker and click Run to build the Dashboard and apply the theme. Then apply for a job (or wait for a real reply). Within 10 minutes a row appears and Discord announces it. The first run also imports the last 30 days of emails.

### Step 8: Turn on the forwarding watchdog

Sign in to a **different** Google account (not the tracker's Gmail), create a new Apps Script project at script.google.com, paste in [`src/canary-sender.gs`](src/canary-sender.gs), set `JOB_INBOX` to your job address, then run **`setupCanary`** once. It has to be a separate account because Gmail quietly drops emails that leave an account and come back to it. See [Forwarding Watchdog](#forwarding-watchdog) for what happens next.

---

<h2>Direct Mode: Reading Hotmail Without Forwarding</h2>

Outlook forwarding kept pausing itself every few hours, so the tracker can now skip it entirely and read the job inbox directly through **Microsoft Graph**, with read-only `Mail.Read` permission. It runs on Google's servers like everything else, so nothing depends on my PC being on.

- **Sign-in:** OAuth 2.0 device-code flow against the `/consumers` endpoint. `connectHotmail` posts a one-time code to Discord; I enter it at microsoft.com/devicelogin and approve. No password or client secret is stored, only a refresh token that Microsoft rotates on every use.
- **Reading:** every 10 minutes it pulls new messages from every folder (Focused, Other, Junk) via `/me/messages`, with a 1-hour overlap, and runs them through the same AI pipeline. "Open email" links straight to the message in Outlook.
- **Catch-up:** it starts from the last forwarded email, so any gap left by forwarding is filled automatically. Duplicates are skipped by RFC Message-ID.
- **If Microsoft ever revokes access:** the next run posts a "reconnect" alert, and anything missed is read as soon as it's reconnected.

To set it up: register a free app in Microsoft Entra (personal accounts, *Allow public client flows* = Yes), save its client ID as the `MS_CLIENT_ID` Script Property, then run **Job Tracker › Connect Hotmail**. Forwarding mode and the watchdog below remain as a fallback (*Disconnect Hotmail*).

<h2>Forwarding Watchdog</h2>

The weakest link isn't the code, it's Outlook forwarding: Microsoft periodically pauses it until the account is re-verified, and nothing tells you. The tracker can't fix that, but it can notice within hours instead of days.

| Layer | What it does |
|---|---|
| **Two routes** | Account forwarding + a "Redirect to" inbox rule. Copies are matched by RFC Message-ID, so one email never becomes two rows or two alerts. |
| **Canary email** | A tiny script in a second Google account emails the job inbox every 3 hours with a `[JT-CANARY]` subject. The tracker records it and bins it without spending an AI call. |
| **Down alert** | No forwarded email for 3 h 15 min (3 h + a grace period) → Discord alert with the fix steps, repeated every 6 hours while it stays off. |
| **Quiet hours** | Alerts only go out between **09:30 and midnight**. A break overnight is reported at 09:30; a blip that fixes itself overnight isn't reported at all. |
| **Recovery** | Once mail flows again → "✅ Forwarding is back on". |
| **Fallback** | If the canary isn't set up, it falls back to warning after 24 hours with no job email. |
| **Catch-up** | Missed emails can be forwarded from Outlook one by one *or all at once*: select them all, press Forward, send. Outlook attaches them as `.eml` files, and a small MIME parser unpacks each one (headers, base64, quoted-printable, HTML) and processes it as if it had arrived on its own, oldest first, with its original date. Each one is also copied into Gmail through the Gmail API (under a `JT-unpacked` label), so its "Open email" link opens that email rather than the whole bundle. An older email can fill gaps in a row but never overwrites newer information. Anything already tracked is skipped by Message-ID or matched to its existing row, so over-selecting is harmless. A single "Fw:" works too: the AI reads the original quoted inside it. |

---

<h2>Configuration</h2>

Everything adjustable is in the `CONFIG` block at the top of [`src/Code.gs`](src/Code.gs):

| Setting | Default | What it does |
|---|---|---|
| `JOB_EMAILS` | your inbox | Address(es) forwarded into Gmail |
| `OPENAI_MODEL` | `gpt-5.4-mini` | Model used to read emails |
| `CHECK_EVERY_MINUTES` | `10` | How often new email is checked |
| `REMINDER_HOUR` | `10` | Hour for daily deadline reminders |
| `REMINDER_DAYS` | `[7, 4, 1, 0]` | Days-before-deadline to remind |
| `BACKFILL_DAYS` | `30` | How far back the first run looks |
| `CANARY_EVERY_HOURS` | `3` | How often the test email is expected (match `canary-sender.gs`) |
| `ALERT_FROM` / `ALERT_UNTIL` | `09:30` / `24:00` | Quiet-hours window for forwarding alerts |
| `ALERT_REPEAT_HOURS` | `6` | Reminder interval while forwarding stays off |
| `SILENCE_WARNING_HOURS` | `24` | Fallback warning when no canary is set up |
| `SKIP_SENDERS` | LinkedIn job alerts | Advert-only senders skipped without using AI |

The **Job Tracker** menu in the sheet has *Check emails now*, *Send reminders now*, *Test connections*, *Apply design & refresh dashboard* and *Tidy rows*.

<h2>Security and Privacy</h2>

- API keys and the webhook URL live only in **Script Properties**, never in code or in Git.
- The OpenAI account is **prepaid** with auto-reload off, and the key can be **restricted** to model calls only.
- Email content is treated as **untrusted**: the AI is told never to follow instructions inside an email, and it can only return data fields, which the code checks.
- Only emails addressed to the job inbox are read. Personal Gmail mail is never sent to the AI.
- Location is only recorded when the email states it for that role, never guessed from an office address or signature, and a location you type yourself is never overwritten.
- Screenshots in this repo have personal email addresses, names and employers replaced.

<h2>What I Learned</h2>

- **Never let an AI write directly to your data.** Treat its answer like user input: check the schema, check that it makes sense, and flag anything uncertain.
- **`appendRow` and pre-formatted sheets don't mix.** The 1,000 checkbox cells I'd set up counted as "used", so new applications were written to row 1001 while the top of the sheet looked empty. The dashboard formulas still worked, which hid the bug. I replaced `appendRow` with a "first empty row" lookup and wrote `tidyRows()` to move existing data up without breaking the email links.
- **Settings that look on aren't always saved.** Outlook forwarding did nothing until I found the Save button at the bottom.
- **Defaults matter.** The Apps Script function picker defaulting to `onOpen` cost me a confusing "finished instantly" run.
- **Silent failures are the worst kind,** so the system checks itself: errors, stuck emails and broken forwarding all raise an alert.
- **Do the cost maths before you build.** Working out tokens per email showed the AI costs pennies, which justified using a more accurate model.

<h2>Roadmap</h2>

- "Possible miss" alert: if the AI ignores an email containing words like *interview* or *offer*, ping me anyway
- Weekly summary message (applications sent, response rate, upcoming deadlines)
- Test the cheaper GPT-5.4 nano model against a week of logged emails before switching

<h2>How It Was Built</h2>

I defined the requirements, made the design decisions (Apps Script instead of n8n, the validation rules, the safety nets), and deployed, tested and debugged it end to end. I used Claude as an AI pair-programmer to write and review the code with me.
