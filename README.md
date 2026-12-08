<h1 align="center">AI Application Tracker</h1>

<p align="center">
<b>A serverless automation that reads my job emails with AI, keeps a live tracker up to date and alerts me on Discord. Zero servers, £0 hosting.</b>
</p>

<p align="center">
<img src="https://img.shields.io/badge/Google_Apps_Script-4285F4?style=flat&logo=google&logoColor=white" alt="Google Apps Script"/>
<img src="https://img.shields.io/badge/JavaScript_(V8)-F7DF1E?style=flat&logo=javascript&logoColor=black" alt="JavaScript"/>
<img src="https://img.shields.io/badge/OpenAI_API-GPT--5.4_mini-412991?style=flat" alt="OpenAI API"/>
<img src="https://img.shields.io/badge/Microsoft_Graph-0078D4?style=flat&logo=microsoft&logoColor=white" alt="Microsoft Graph"/>
<img src="https://img.shields.io/badge/Microsoft_Entra_ID-OAuth_2.0-0078D4?style=flat&logo=microsoftazure&logoColor=white" alt="Microsoft Entra ID, OAuth 2.0"/>
<img src="https://img.shields.io/badge/Google_Sheets-34A853?style=flat&logo=googlesheets&logoColor=white" alt="Google Sheets"/>
<img src="https://img.shields.io/badge/Discord_Webhooks-5865F2?style=flat&logo=discord&logoColor=white" alt="Discord Webhooks"/>
<img src="https://img.shields.io/badge/Status-Live-2EA043?style=flat" alt="Live"/>
</p>

<p align="center">
<a href="#how-it-works">How it works</a> ·
<a href="#discord-alerts">Discord alerts</a> ·
<a href="#setup-guide">Setup guide</a> ·
<a href="#how-the-microsoft-graph-connection-works">Microsoft Graph</a> ·
<a href="#security-and-privacy">Security</a> ·
<a href="#what-i-learned">What I learned</a>
</p>

I apply to a lot of first-line IT roles, and keeping track of who replied, who rejected me and which assessment was due when was turning into a mess. So I built a system that does it for me. Every job email that lands in my Hotmail applications inbox is read directly through the **Microsoft Graph API**, understood by an AI model and turned into a structured row in a Google Sheet. Every change is posted to Discord, and I get reminders before every deadline. It runs entirely in the cloud on Google Apps Script, signed in to my mailbox once with **OAuth 2.0** through a free **Microsoft Entra ID** app registration, so there's no server to host and it works with my PC switched off.

<p align="center">
<img src="images/dashboard.png" alt="Job Search HQ dashboard: KPI cards, pipeline bars, upcoming deadlines and latest activity"/>
<br><sub>The dashboard with sample data (a typical mid-search pipeline) so every stage and the Coming up list are visible. Company names in my screenshots are fictional and email addresses are hidden.</sub>
</p>

<p align="center">
<img src="images/applications.png" alt="Applications tab: one row per application with company, role, location, date applied, colour-coded status, deadline, review flag, last update, last email and a link to open it"/>
<br><sub>The Applications tab behind it (same sample data): one row per application, written and updated entirely by the script. A row is flagged for review (yellow) when the email leaves something unclear, like here where the role wasn't named.</sub>
</p>

## How It Works

<p align="center">
<img src="images/workflow-diagram.png" alt="Workflow diagram: 1 listen to job emails and update the tracker, 2 notify on every change, 3 remind before deadlines, 4 safety nets"/>
</p>

1. **Listen and update (every 10 minutes):** new mail in the Outlook/Hotmail inbox is pulled from Graph's `/me/messages` endpoint. Each new email is de-duplicated, sent to **GPT-5.4 mini**, and returned as strict JSON (company, role, location, status, deadline, confidence). The script then **validates** that answer before anything touches the sheet.
2. **Notify (instant):** every row the script creates or changes is posted to a Discord channel, with a link that opens the email in Outlook.
3. **Remind (daily at 10:00):** rows that still need action get a reminder **7, 4 and 1 days** before the deadline and on the day itself, and never twice for the same threshold.
4. **Safety nets (always on):** failures alert me, a stuck email gets quarantined after 3 tries instead of blocking the queue, Discord alerts that get rate-limited are queued and re-sent, and if Microsoft ever revokes the sign-in I get a "reconnect" alert.

## Skills Demonstrated

- **Identity and access management:** a Microsoft Entra ID app registration for personal Microsoft accounts, the **OAuth 2.0 device authorization grant** (device-code flow, RFC 8628), a **public client** with no client secret, **least-privilege delegated scopes** (`Mail.Read`, read-only), and **refresh-token rotation**
- **REST API integration:** Microsoft Graph (OData `$filter`, `$orderby`, `$select`, paging with `@odata.nextLink`), OpenAI Chat Completions in JSON mode and Discord webhooks, with retries, back-off and `429 retry_after` handling
- **Event-driven automation design:** time-driven triggers, idempotent processing (RFC 5322 `Message-ID` de-duplication plus a one-hour overlap window so no email is ever missed or handled twice), and a script lock so runs can't overlap
- **AI guardrails:** a strict output schema, email content treated as untrusted input (prompt-injection defence), and every AI field checked by code before it can change a record
- **Data integrity rules:** a status state machine that blocks downgrades (a late "thanks for applying" can't undo an interview invite), company and role matching with name normalisation (location breaks ties when the same role exists in two offices), and review flags instead of guesses
- **Safe schema migrations:** adding the LOCATION column upgrades an existing sheet in place: data, dropdowns and dashboard formulas shift across automatically, and an unrecognised layout is refused rather than written to
- **Secrets management:** API keys, the client ID and OAuth tokens kept in Script Properties, never in the source code, on a prepaid AI account that can't overspend
- **Reliability engineering:** a Discord outbox that queues and retries rate-limited alerts in order, de-duplicated error alerts, an email fallback, poison-message quarantine and run time and AI-call budgets per run
- **Spreadsheet engineering:** data validation, conditional formatting and a live dashboard built entirely from formulas (`FILTER`, `SORTN`, `SPARKLINE`, `SUMPRODUCT`)
- **Debugging in production:** found and fixed a bug where new rows landed at row 1001 (see [What I Learned](#what-i-learned))

## Environments and Technologies Used

- Google Apps Script (V8 JavaScript runtime) and time-driven triggers
- Microsoft Azure portal, Microsoft Entra ID (app registrations) and Microsoft Graph API v1.0
- Outlook.com / Hotmail and Google Sheets
- OpenAI API (GPT-5.4 mini, JSON mode)
- Discord webhooks
- Git and GitHub

## At a Glance

| | |
|---|---|
| **Runs on** | Google Apps Script: serverless, nothing to host, works with my PC off |
| **Inbox** | Outlook.com / Hotmail, read directly through Microsoft Graph |
| **Sign-in** | OAuth 2.0 device-code flow, once. Read-only `Mail.Read` |
| **Triggers** | Email check every 10 min · reminders daily at 10:00 · sheet edits |
| **AI model** | GPT-5.4 mini, structured JSON output |
| **Code** | ~1,000 lines of JavaScript in [`src/Code.gs`](src/Code.gs), 58 functions |
| **Running cost** | £0 hosting · AI under 1p per email (a $5 top-up lasts weeks to months) |
| **Outputs** | Applications tab · Dashboard tab · Log tab (audit trail) · Discord alerts |

## Before and After

<p align="center">
<img src="images/before-after.png" alt="Before: a plain spreadsheet. After: the Job Search HQ dashboard"/>
</p>

The first version was a working but plain spreadsheet. I then added a design layer (`styleTracker()`): a **Dashboard** tab with KPI cards, a pipeline chart and live deadline and activity lists, plus status pills, overdue highlighting and a consistent Inter / dark-header theme across every tab. All of it is generated by code, so the whole look can be rebuilt in one click.

## Discord Alerts

<p align="center">
<img src="images/discord-alerts.png" alt="Discord channel: three new application alerts, each with company, role, status, location, AI summary and a link to the email in Outlook"/>
</p>

Every alert says **who** (company and role, marked *new* the first time), **what happened** (here, *Application received*), **where** the job is based when the email says so, the AI's one-line summary, and a link that opens the original email in Outlook. Status changes, deadlines and reminders arrive in the same channel.

Early on, Discord briefly rate-limited the webhook (error 1015) and an alert was lost. Instead of failing silently, the tracker reported the problem to me, and that led me to add an **outbox**: an alert that can't be delivered is saved and re-sent in order on the next run, so none go missing.

## The Audit Trail

<p align="center">
<img src="images/log.png" alt="Log tab: each processed email with sender, subject, result and the AI's one-line summary"/>
</p>

Every email the script touches is logged with what it decided and why, so nothing happens silently. The first two rows are my own test emails. The AI marked them **Ignored**, because a "thanks for applying" email sent from my personal address isn't a real employer update. That's the guardrail working: spoofed or self-sent messages can't create fake applications. The real LinkedIn, Workable and recruiter emails below it were all turned into rows correctly.

## Engineering Decisions

This project was inspired by a [TikTok n8n workflow by @yusefbuilds](https://github.com/yusefzzz/n8n-automatic-application-updates). I studied the original workflow file, kept the idea of three stages, and rebuilt it differently:

| | Original (n8n) | My version (Apps Script) |
|---|---|---|
| **Hosting** | Needs an always-on n8n server | Runs on Google's servers for free |
| **Inbox** | Gmail, read through n8n | Outlook/Hotmail read directly through the Microsoft Graph API |
| **Matching rows** | Matches on company only, so two roles at one company overwrite each other | Company **and** role, with name normalisation |
| **Time zones** | Prompt hard-codes "UTC+1 (London)", an hour out in winter | Real `Europe/London` time zone, clock-change safe |
| **AI output** | Written straight into the sheet | Validated first. Unsure answers are flagged for review |
| **Edge cases** | Crashes on HTML-only emails and deadlines without a time | Handles both |
| **Reminders** | Exact match on 7/4/1 days, so a missed run means a missed reminder | Threshold tracking, so it catches up |
| **Notifications** | Fires on any sheet edit, including my own | Only for changes the system makes |
| **Job offers** | No offer status | `OFFER` status and alert |
| **Discord** | Requires a Discord bot | A single webhook URL |

## Cost

| Item | Cost |
|---|---|
| Google Apps Script and Sheets | Free |
| Microsoft Entra app registration and Graph API | Free (the Azure free account asks for a card to verify identity; nothing is charged) |
| Discord webhook | Free |
| OpenAI API (GPT-5.4 mini) | ~0.3p per email typical, under 1p worst case |
| **At 5–10 applications a day** | **about £3–8 a month** |

The OpenAI account is **prepaid with auto-reload turned off**, so spending can never run past the balance. If the credit runs out, the script stops calling the AI and tells me on Discord.

---

## Setup Guide

The full setup takes about 35 minutes. It has three parts. The first two each produce a value (a webhook URL, an API key and a client ID) that you store in the Apps Script project:

```mermaid
flowchart LR
    subgraph S1["1 · Accounts and keys"]
        direction TB
        D["Discord webhook"]
        O["OpenAI API key"]
    end
    subgraph S2["2 · Microsoft Entra ID"]
        direction TB
        AZ["Free Azure account"] --> REG["App registration<br/>personal accounts<br/>public client"]
    end
    subgraph S3["3 · Google Apps Script"]
        direction TB
        SH["Sheet + Code.gs"] --> SP["Script Properties<br/>webhook URL · API key<br/>client ID"] --> SU["Run setup"] --> CH["connectHotmail<br/>device-code sign-in"]
    end
    S1 --> S2 --> S3 --> LIVE(["Live: Hotmail checked<br/>every 10 minutes"])
```

I've only included screenshots for the steps that aren't obvious, and private details in them (email addresses, IDs, sign-in codes and names) have been replaced.

**Accounts and keys**
1. [Create a Discord webhook](#step-1-create-a-discord-webhook)
2. [Get an OpenAI API key and add credit](#step-2-get-an-openai-api-key-and-add-credit)

**Microsoft Entra ID (Azure)**

3. [Create a free Azure account](#step-3-create-a-free-azure-account)
4. [Register an app in Microsoft Entra ID](#step-4-register-an-app-in-microsoft-entra-id)
5. [Copy the client ID and allow public client flows](#step-5-copy-the-client-id-and-allow-public-client-flows)

**Google Apps Script**

6. [Create the sheet and paste the code](#step-6-create-the-sheet-and-paste-the-code)
7. [Store the keys as Script Properties](#step-7-store-the-keys-as-script-properties)
8. [Run setup](#step-8-run-setup)
9. [Connect the Hotmail inbox](#step-9-connect-the-hotmail-inbox)
10. [Apply the design and test](#step-10-apply-the-design-and-test)

### Step 1: Create a Discord webhook

<p align="center">
<img src="images/setup/01-discord-webhook.png" alt="Discord channel settings: Integrations, New Webhook, Copy Webhook URL"/>
</p>

Hover over the channel, click the gear icon, then go to **Integrations (1)** › Webhooks › **New Webhook (2)** › **Copy Webhook URL (3)**. The webhook's name and picture can be changed any time without breaking anything. Deleting the webhook changes the URL.

### Step 2: Get an OpenAI API key and add credit

<p align="center">
<img src="images/setup/02-openai-key-and-credit.png" alt="OpenAI platform: API Keys in the sidebar and a 5 dollar credit balance"/>
</p>

On platform.openai.com, create a project (mine is *Job Tracker*) and add **$5 of credit**, the minimum top-up, with auto-reload switched **off**. Then create a key under **API Keys**. Setting the key's permissions to *Restricted* with only *Model capabilities: Write* means a leaked key couldn't do anything else. Copy the single line starting `sk-`, not the sample `curl` command shown next to it.

### Step 3: Create a free Azure account

The tracker reads the mailbox through Microsoft Graph, and Microsoft needs to know which app is asking. That means registering one in **Microsoft Entra ID** (formerly Azure Active Directory), which is free.

<p align="center">
<img src="images/setup/03-azure-free-account.png" alt="Azure free account page with the Try Azure for free button highlighted"/>
</p>

A personal Microsoft account can't register apps until it has a **directory (tenant)** to keep them in, and the free Azure account creates one. Go to azure.microsoft.com/free, click **Try Azure for free (1)** and sign up. Using the same Microsoft account as your job inbox keeps things simple. Microsoft asks for a card to verify your identity, but app registrations cost nothing and keep working after the free trial ends, because they belong to the Entra tenant, not to the Azure subscription.

If the portal later says *"user account does not exist in tenant"*, the sign-up hasn't finished creating your directory yet. *Azure for Students* can also refuse personal addresses; the standard free account works.

### Step 4: Register an app in Microsoft Entra ID

<p align="center">
<img src="images/setup/04a-app-registrations.png" alt="Azure portal: search bar, then App registrations page with the New registration button"/>
</p>

In portal.azure.com, type **App registrations** into the search bar **(1)** and open it, then click **New registration (2)**.

<p align="center">
<img src="images/setup/04b-register-app.png" alt="Register an application form: name, supported account types and the Register button"/>
</p>

- **Name (1):** anything you'll recognise, e.g. *Job Tracker*. It's the name you'll see on the Microsoft consent screen.
- **Supported account types (2):** the setting that matters. It defaults to *Single tenant only*, which only allows accounts inside your new directory. Change it to **Personal Microsoft accounts only**, because Outlook.com and Hotmail are consumer accounts and sign in through the `/consumers` endpoint.
- **Redirect URI:** leave it blank. The device-code flow doesn't redirect anywhere.
- Click **Register (3)**.

### Step 5: Copy the client ID and allow public client flows

<p align="center">
<img src="images/setup/05-app-overview-client-id.png" alt="App overview: Application (client) ID, supported account types set to Personal Microsoft account users, Manage menu"/>
</p>

1. On the app's **Overview** page, copy the **Application (client) ID (1)**. It identifies the app, not you, and it isn't a secret, but there's no reason to publish it either.
2. Check that **Supported account types (2)** says *Personal Microsoft account users*. If it doesn't, the sign-in in Step 9 fails with *"The client does not exist or is not enabled for consumers"*.
3. Open **Manage › Authentication (3)** and set **Allow public client flows** to **Yes** (on the **Settings** tab in the newer layout, under **Advanced settings** in the older one), then **Save**. This marks the app as a *public client*: it can't keep a secret safe, so it never gets one and signs in with a device code instead. Without it, Microsoft rejects the sign-in with error `AADSTS7000218`.

You don't need to add API permissions by hand. The tracker asks for exactly three delegated scopes when you sign in, and you approve them on Microsoft's consent screen:

| Scope | Why |
|---|---|
| `Mail.Read` | Read the job inbox. Read-only: it can't send, move or delete anything. |
| `User.Read` | Read the signed-in address, so the tracker can check you connected the right mailbox. |
| `offline_access` | Get a refresh token, so it keeps working without you signing in again. |

### Step 6: Create the sheet and paste the code

Create a new Google Sheet, open **Extensions › Apps Script**, delete the sample code and paste in everything from [`src/Code.gs`](src/Code.gs). Change `JOB_EMAILS` near the top to your Hotmail/Outlook job inbox and press **Ctrl+S**. The script has to be opened from the sheet (not from script.google.com directly), so that it's bound to it.

### Step 7: Store the keys as Script Properties

<p align="center">
<img src="images/setup/07-script-properties.png" alt="Apps Script project settings: script properties"/>
</p>

Click the gear icon on the left of the Apps Script editor (Project Settings), set the time zone to **London**, then add these three properties with the names exactly as written, and click **Save script properties**:

| Property | Value |
|---|---|
| `DISCORD_WEBHOOK_URL` | The webhook URL from Step 1 |
| `OPENAI_API_KEY` | The `sk-…` key from Step 2 |
| `MS_CLIENT_ID` | The Application (client) ID from Step 5 |

Keeping these here means they never appear in the code, or in this repo.

### Step 8: Run setup

<p align="center">
<img src="images/setup/08a-function-picker-gotcha.png" alt="Apps Script toolbar: the function picker defaults to onOpen"/>
</p>

The step that wasn't obvious: the dropdown to the right of **Debug** is the *function picker*, and it defaults to `onOpen`. Clicking Run with that selected finishes instantly and does nothing useful.

<p align="center">
<img src="images/setup/08b-run-setup.png" alt="Apps Script: setup selected, Run button, execution log showing Discord and OpenAI both working"/>
</p>

Pick **`setup` (1)**, click **Run (2)** and allow the permissions prompt (Google warns the app is unverified, which is expected for your own script). The log confirms **"Discord and OpenAI both working" (3)**, and a test message appears in Discord. The gear **(4)** is where the Script Properties from Step 7 live.

`setup` builds the Applications and Log tabs, adds the dropdowns and checkboxes, and creates the time-driven triggers. It removes any old copies first, so running it again never duplicates them.

### Step 9: Connect the Hotmail inbox

<p align="center">
<img src="images/setup/09-connect-hotmail.png" alt="Apps Script: connectHotmail selected, Run, the execution log showing the sign-in code and then Hotmail connected directly"/>
</p>

1. In the function picker choose **`connectHotmail` (1)** and click **Run (2)**. (From the sheet, *Job Tracker › Connect Hotmail* does the same.)
2. The log **(3)** and your Discord channel show a link and a one-time code. On any device, open **microsoft.com/link**, enter the code, sign in **as the job inbox** and accept *"read your mail"*. The code lasts 15 minutes. The script waits about 5 minutes for you, and if you take longer the next 10-minute check finishes the connection.
3. When **"Hotmail connected directly" (4)** appears, you're done.

If you sign in with a different account than the one in `JOB_EMAILS`, the script refuses it and asks you to run `connectHotmail` again. Use a private browser window if your browser keeps choosing the wrong account. The first run imports the last 30 days of email.

### Step 10: Apply the design and test

Select **`styleTracker`** in the function picker and click Run to build the Dashboard and apply the theme. Then apply for a job (or wait for a real reply). Within 10 minutes a row appears and Discord announces it.

---

## How the Microsoft Graph Connection Works

```mermaid
sequenceDiagram
    participant AS as Apps Script
    participant ID as Microsoft identity platform
    participant U as You, in any browser
    participant G as Microsoft Graph
    AS->>ID: POST /devicecode (client ID, scopes)
    ID-->>AS: device code + one-time user code
    AS-->>U: user code posted to Discord and the log
    U->>ID: microsoft.com/link, enter code, sign in, consent
    loop until approved
        AS->>ID: POST /token (device code)
    end
    ID-->>AS: access token + refresh token
    AS->>G: GET /me (is this the job inbox?)
    loop every 10 minutes
        AS->>G: GET /me/messages (new since last check)
        G-->>AS: new emails as plain text
    end
```

- **Authentication:** the OAuth 2.0 device authorization grant against the `/consumers` authority (`login.microsoftonline.com/consumers/oauth2/v2.0`). `connectHotmail` requests a device code, posts it to Discord and the log, then polls the token endpoint (respecting `authorization_pending` and `slow_down`) until you approve.
- **Tokens:** no password or client secret exists anywhere. Only a refresh token is stored, in Script Properties, and Microsoft rotates it on every use. Access tokens last about an hour, are cached and refreshed automatically, and a `401` is retried once with a fresh token.
- **Identity check:** after sign-in the script calls `/me` and refuses any mailbox that isn't listed in `JOB_EMAILS`, so it can't end up reading the wrong account.
- **Reading:** every 10 minutes it calls `/me/messages` with `$filter=receivedDateTime ge … and isDraft eq false`, sorted oldest first and paged through `@odata.nextLink`. That covers every folder (Focused, Other, Junk). A 1-hour overlap catches late arrivals, `$select` keeps the response small, and `Prefer: outlook.body-content-type="text"` returns plain text for the AI. Mail sent from the job inbox itself is skipped.
- **De-duplication:** the RFC `internetMessageId` is checked against the Log tab, so an email is never handled twice.
- **Links:** "Open email" uses the message's `webLink`, so it opens straight in Outlook on the web.
- **If access is ever revoked** (for example after a password change): the refresh fails with `invalid_grant`, the run posts a *"Hotmail connection expired"* alert on Discord, and once `connectHotmail` is run again it carries on from where it stopped, so nothing is missed.

## Configuration

Everything adjustable is in the `CONFIG` block at the top of [`src/Code.gs`](src/Code.gs):

| Setting | Default | What it does |
|---|---|---|
| `JOB_EMAILS` | your inbox | The Hotmail/Outlook job inbox (the only account `connectHotmail` accepts) |
| `OPENAI_MODEL` | `gpt-5.4-mini` | Model used to read emails |
| `CHECK_EVERY_MINUTES` | `10` | How often new email is checked |
| `REMINDER_HOUR` | `10` | Hour for daily deadline reminders |
| `REMINDER_DAYS` | `[7, 4, 1, 0]` | Days-before-deadline to remind |
| `BACKFILL_DAYS` | `30` | How far back the first run looks |
| `MAX_EMAILS_PER_RUN` / `MAX_AI_CALLS_PER_RUN` | `60` / `40` | Per-run caps; anything left is picked up next run |
| `SKIP_SENDERS` | LinkedIn job alerts | Advert-only senders skipped without using AI |

The **Job Tracker** menu in the sheet has *Run setup*, *Check emails now*, *Send reminders now*, *Test connections*, *Apply design & refresh dashboard*, *Tidy rows*, *Connect Hotmail* and *Disconnect Hotmail*.

## Troubleshooting

| Symptom | Cause and fix |
|---|---|
| Run finishes instantly and nothing happens | The function picker is still on `onOpen`. Pick the function you meant first. |
| `Missing Script Property …` | A property name is misspelt or missing. Names are case-sensitive. |
| *"The client does not exist or is not enabled for consumers"* | The app's account type isn't *Personal Microsoft accounts*. Register a new app with that setting (Step 4). |
| `AADSTS7000218` (asks for a client secret) | *Allow public client flows* is still off (Step 5). |
| *"You signed in as …, but the job inbox is …"* | You approved the code with the wrong Microsoft account. Run `connectHotmail` again, in a private window. |
| *"Hotmail connection expired"* alert on Discord | Microsoft revoked the refresh token (password change, removed consent, long inactivity). Run `connectHotmail`; missed mail is caught up. |
| No rows appear | Check the Log tab: every email is listed with what the AI decided. If it's empty, check `JOB_EMAILS` and that Step 9 finished. |

## Security and Privacy

- API keys, the webhook URL, the client ID and OAuth tokens live only in **Script Properties**, never in code or in Git.
- **Least privilege:** delegated, read-only `Mail.Read`. The app is a public client with no client secret to leak, and access can be revoked at any time from the Microsoft account's privacy settings (*Apps and services you've given access to*).
- The OpenAI account is **prepaid** with auto-reload off, and the key can be **restricted** to model calls only.
- Email content is treated as **untrusted**: the AI is told never to follow instructions inside an email, and it can only return data fields, which the code checks.
- Only the dedicated job inbox is connected, so personal email is never sent to the AI.
- Location is only recorded when the email states it for that role, never guessed from an office address or signature, and a location you type yourself is never overwritten.
- Screenshots in this repo have personal email addresses, names, tenant and client IDs and sign-in codes replaced.

## What I Learned

- **Never let an AI write directly to your data.** Treat its answer like user input: check the schema, check that it makes sense, and flag anything uncertain.
- **Identity settings decide everything.** The Entra app only worked once its account type was set to *personal Microsoft accounts* and public client flows were allowed. Both are one setting each, and both fail with error codes that make sense once you know what they mean.
- **`appendRow` and pre-formatted sheets don't mix.** The 1,000 checkbox cells I'd set up counted as "used", so new applications were written to row 1001 while the top of the sheet looked empty. The dashboard formulas still worked, which hid the bug. I replaced `appendRow` with a "first empty row" lookup and wrote `tidyRows()` to move existing data up without breaking the email links.
- **Defaults matter.** The Apps Script function picker defaulting to `onOpen` cost me a confusing "finished instantly" run.
- **Silent failures are the worst kind,** so the system checks itself: errors, stuck emails and expired sign-ins all raise an alert.
- **Do the cost maths before you build.** Working out tokens per email showed the AI costs pennies, which justified using a more accurate model.

## Roadmap

- "Possible miss" alert: if the AI ignores an email containing words like *interview* or *offer*, ping me anyway
- Weekly summary message (applications sent, response rate, upcoming deadlines)
- Test the cheaper GPT-5.4 nano model against a week of logged emails before switching

## How It Was Built

I defined the requirements, made the design decisions (Apps Script instead of n8n, Microsoft Graph with OAuth, the validation rules, the safety nets), and deployed, tested and debugged it end to end. I used Claude as an AI pair-programmer to write and review the code with me.
