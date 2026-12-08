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
<img src="https://img.shields.io/badge/Gmail-EA4335?style=flat&logo=gmail&logoColor=white" alt="Gmail"/>
<img src="https://img.shields.io/badge/Google_Sheets-34A853?style=flat&logo=googlesheets&logoColor=white" alt="Google Sheets"/>
<img src="https://img.shields.io/badge/Discord_Webhooks-5865F2?style=flat&logo=discord&logoColor=white" alt="Discord Webhooks"/>
<img src="https://img.shields.io/badge/Status-Live-2EA043?style=flat" alt="Live"/>
</p>

I apply to a lot of first-line IT roles, and keeping track of who replied, who rejected me and which assessment was due when was turning into a mess. So I built a system that does it for me. Every job email that lands in my applications inbox is picked up automatically, read by an AI model and turned into a structured row in a Google Sheet. Every change is posted to Discord, and I get reminders before every deadline. It runs entirely on Google's infrastructure, so there's no server to host or keep switched on.

It works with either kind of inbox, from the same code:

- **Outlook / Hotmail:** read directly through the **Microsoft Graph API**, signed in once with **OAuth 2.0** through a free **Microsoft Entra ID** app registration. This is what I run.
- **Gmail:** read natively with Apps Script, either as the job inbox itself or with mail forwarded in from another address.

<p align="center">
<img src="images/dashboard.png" alt="Job Search HQ dashboard: KPI cards, pipeline bars, upcoming deadlines and latest activity"/>
<br><sub>The live dashboard after its first real run. Company names and email addresses in my screenshots have been changed for privacy.</sub>
</p>

## How It Works

<p align="center">
<img src="images/workflow-diagram.png" alt="Workflow diagram: 1 listen to job emails and update the tracker, 2 notify on every change, 3 remind before deadlines, 4 safety nets"/>
</p>

1. **Listen and update (every 10 minutes):** new mail is pulled from the job inbox: from Outlook through Graph's `/me/messages` endpoint, or from Gmail through `GmailApp`. Each new email is de-duplicated, sent to **GPT-5.4 mini**, and returned as strict JSON (company, role, location, status, deadline, confidence). The script then **validates** that answer before anything touches the sheet.
2. **Notify (instant):** every row the script creates or changes is posted to a Discord channel, with a link straight to the email.
3. **Remind (daily at 10:00):** rows that still need action get a reminder **7, 4 and 1 days** before the deadline and on the day itself, and never twice for the same threshold.
4. **Safety nets (always on):** failures alert me, a stuck email gets quarantined after 3 tries instead of blocking the queue, an expired Microsoft sign-in raises a "reconnect" alert, and on forwarding setups a **watchdog** checks that the forwarding is still on (see [How Path B Works](#how-path-b-works-gmail-and-the-forwarding-watchdog)).

## Skills Demonstrated

- **Identity and access management:** a Microsoft Entra ID app registration for personal Microsoft accounts, the **OAuth 2.0 device authorization grant** (device-code flow, RFC 8628), a **public client** with no client secret, **least-privilege delegated scopes** (`Mail.Read`, read-only), and **refresh-token rotation**
- **Event-driven automation design:** time-driven triggers, idempotent processing (message-ID de-duplication plus a one-hour overlap window so no email is ever missed or handled twice), and a script lock so runs can't overlap
- **REST API integration:** Microsoft Graph (OData `$filter`, `$orderby`, paging with `@odata.nextLink`), OpenAI Chat Completions in JSON mode and Discord webhooks, with retries, back-off and `429 retry_after` handling
- **Email systems:** mail flow (forwarding, redirect rules, Junk/Spam handling), RFC 5322 `Message-ID` de-duplication, Gmail sub-addressing (`you+jobs@gmail.com`), and a MIME parser for `.eml` attachments (multipart, base64, quoted-printable, RFC 2047 headers)
- **AI guardrails:** a strict output schema, email content treated as untrusted input (prompt-injection defence), and every AI field checked by code before it can change a record
- **Data integrity rules:** a status state machine that blocks downgrades (a late "thanks for applying" can't undo an interview invite), company and role matching with name normalisation (location breaks ties when the same role exists in two offices), and review flags instead of guesses
- **Safe schema migrations:** adding the LOCATION column upgrades an existing sheet in place: data, dropdowns and dashboard formulas shift across automatically, and an unrecognised layout is refused rather than written to
- **Secrets management:** API keys, the client ID and OAuth tokens kept in Script Properties, never in the source code, on a prepaid AI account that can't overspend
- **Reliability engineering:** a Discord outbox that queues and retries rate-limited alerts in order, de-duplicated error alerts, an email fallback, poison-message quarantine and a forwarding heartbeat with quiet hours
- **Spreadsheet engineering:** data validation, conditional formatting and a live dashboard built entirely from formulas (`FILTER`, `SORTN`, `SPARKLINE`, `SUMPRODUCT`)
- **Root-cause problem solving:** Outlook forwarding kept pausing itself, so instead of only monitoring it I removed the dependency by reading the mailbox directly through Graph (see [What I Learned](#what-i-learned))

## Environments and Technologies Used

- Google Apps Script (V8 JavaScript runtime) and time-driven triggers
- Microsoft Azure portal, Microsoft Entra ID (app registrations) and Microsoft Graph API v1.0
- Outlook.com / Hotmail, Gmail and Google Sheets
- OpenAI API (GPT-5.4 mini, JSON mode)
- Discord webhooks
- Git and GitHub

## At a Glance

| | |
|---|---|
| **Runs on** | Google Apps Script: serverless, nothing to host, works with my PC off |
| **Inboxes** | Outlook.com / Hotmail via Microsoft Graph, or Gmail (direct or forwarded) |
| **Triggers** | Email check every 10 min · reminders daily at 10:00 · sheet edits · forwarding test every 3 h (forwarding setups only) |
| **AI model** | GPT-5.4 mini, structured JSON output |
| **Code** | ~1,430 lines of JavaScript in [`src/Code.gs`](src/Code.gs), 83 functions, plus a 36-line [`src/canary-sender.gs`](src/canary-sender.gs) for the forwarding watchdog |
| **Running cost** | £0 hosting · AI under 1p per email (a $5 top-up lasts weeks to months) |
| **Outputs** | Applications tab · Dashboard tab · Log tab (audit trail) · Discord alerts |

## Before and After

<p align="center">
<img src="images/before-after.png" alt="Before: a plain spreadsheet. After: the Job Search HQ dashboard"/>
</p>

The first version was a working but plain spreadsheet. I then added a design layer (`styleTracker()`): a **Dashboard** tab with KPI cards, a pipeline chart and live deadline and activity lists, plus status pills, overdue highlighting and a consistent Inter / dark-header theme across every tab. All of it is generated by code, so the whole look can be rebuilt in one click.

## Discord Alerts

<p align="center">
<img src="images/discord-alerts.png" alt="Discord channel: connection test, a self-reported error, and a new application alert with summary and email link"/>
</p>

The first message is the connection test from `setup`. The 🛠️ message is a safety net doing its job: Discord briefly rate-limited the webhook (error 1015), and instead of failing silently the tracker reported it. That led me to add an **outbox**: alerts that can't be delivered are saved and re-sent in order on the next run, so none are lost. The last message is a real application alert, with the company, role, what happened and a link that opens the original email.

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
| **Inboxes** | Gmail only | Outlook via Microsoft Graph, or Gmail, from one code file |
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
| Google Apps Script, Gmail, Sheets | Free |
| Microsoft Entra app registration and Graph API | Free (the Azure free account asks for a card to verify identity; nothing is charged) |
| Discord webhook | Free |
| OpenAI API (GPT-5.4 mini) | ~0.3p per email typical, under 1p worst case |
| **At 5–10 applications a day** | **about £3–8 a month** |

The OpenAI account is **prepaid with auto-reload turned off**, so spending can never run past the balance. If the credit runs out, the script stops calling the AI and tells me on Discord.

---

## Setup Guide

### Choose your setup path

There's one code file for everyone. Which path you follow depends only on where your application emails arrive:

```mermaid
flowchart LR
    Q{Where do your<br/>application emails arrive?}
    Q -->|Outlook or Hotmail| A["Path A<br/>Microsoft Graph API<br/>(direct, OAuth 2.0)"]
    Q -->|Gmail| B1["Path B<br/>Gmail direct"]
    Q -->|Another address| B2["Path B<br/>forward into Gmail<br/>+ watchdog"]
    A --> S["Same pipeline:<br/>AI · Sheet · Discord · reminders"]
    B1 --> S
    B2 --> S
```

| | **Path A: Outlook or Hotmail inbox** | **Path B: Gmail** |
|---|---|---|
| **Your job emails go to** | An Outlook.com, Hotmail or Live address | A Gmail address, or any address you can forward into Gmail |
| **How the tracker reads them** | Microsoft Graph REST API, delegated `Mail.Read` | Apps Script `GmailApp` (built in, no extra sign-in) |
| **Sign-in** | OAuth 2.0 device-code flow, once | None |
| **Extra accounts** | A free Azure account (for the Entra app registration) | None. Forwarding setups use a second Google account for the watchdog |
| **What can break** | The Microsoft sign-in, which alerts you if it ever needs renewing | Direct: nothing. Forwarded: the forwarding, which the watchdog checks |
| **Setup time** | About 35 minutes | About 25 minutes |

The script picks the mode itself: once `connectHotmail` has been run it reads Outlook through Graph, otherwise it reads Gmail. You can switch later without reinstalling (*Job Tracker › Disconnect Hotmail* goes back to Gmail).

### Contents

**Part 1: Shared setup (both paths)**
1. [Create a Discord webhook](#step-1-create-a-discord-webhook)
2. [Get an OpenAI API key and add credit](#step-2-get-an-openai-api-key-and-add-credit)
3. [Create the sheet and paste the code](#step-3-create-the-sheet-and-paste-the-code)
4. [Store the keys as Script Properties](#step-4-store-the-keys-as-script-properties)
5. [Run setup](#step-5-run-setup)

**Part 2A: Outlook or Hotmail inbox (Microsoft Graph)**
- [A1. Create a free Azure account](#a1-create-a-free-azure-account)
- [A2. Register an app in Microsoft Entra ID](#a2-register-an-app-in-microsoft-entra-id)
- [A3. Copy the client ID and allow public client flows](#a3-copy-the-client-id-and-allow-public-client-flows)
- [A4. Add the client ID as a Script Property](#a4-add-the-client-id-as-a-script-property)
- [A5. Connect the mailbox](#a5-connect-the-mailbox)

**Part 2B: Gmail inbox**
- [B1. Gmail as the job inbox (direct)](#b1-gmail-as-the-job-inbox-direct)
- [B2. Forward another inbox into Gmail](#b2-forward-another-inbox-into-gmail)
- [B3. Turn on the forwarding watchdog](#b3-turn-on-the-forwarding-watchdog)

**Part 3: Finish (both paths)**
6. [Apply the design and test](#step-6-apply-the-design-and-test)

I've only included screenshots for the steps that aren't obvious. Private details in them (email addresses, IDs, sign-in codes and names) have been replaced.

---

## Part 1: Shared Setup (Both Paths)

### Step 1: Create a Discord webhook

<p align="center">
<img src="images/setup/S01-discord-webhook.png" alt="Discord channel settings: Integrations, New Webhook, Copy Webhook URL"/>
</p>

Hover over the channel, click the gear icon, then go to **Integrations (1)** › Webhooks › **New Webhook (2)** › **Copy Webhook URL (3)**. The webhook's name and picture can be changed any time without breaking anything. Deleting the webhook changes the URL.

### Step 2: Get an OpenAI API key and add credit

<p align="center">
<img src="images/setup/S02-openai-key-and-credit.png" alt="OpenAI platform: API Keys in the sidebar and a 5 dollar credit balance"/>
</p>

On platform.openai.com, create a project (mine is *Job Tracker*) and add **$5 of credit**, the minimum top-up, with auto-reload switched **off**. Then create a key under **API Keys**. Setting the key's permissions to *Restricted* with only *Model capabilities: Write* means a leaked key couldn't do anything else. Copy the single line starting `sk-`, not the sample `curl` command shown next to it.

### Step 3: Create the sheet and paste the code

Create a new Google Sheet, open **Extensions › Apps Script**, delete the sample code and paste in everything from [`src/Code.gs`](src/Code.gs). The script has to be opened from the sheet (not from script.google.com directly), so that it's bound to it.

Near the top, set `JOB_EMAILS` to your job inbox, then press **Ctrl+S**:

| Your path | Put in `JOB_EMAILS` |
|---|---|
| **A:** Outlook or Hotmail | Your Outlook/Hotmail address, e.g. `['you@hotmail.com']` |
| **B:** Gmail direct | This Gmail address, or better a `+jobs` alias of it, e.g. `['you+jobs@gmail.com']` (see [B1](#b1-gmail-as-the-job-inbox-direct)) |
| **B:** Forwarded into Gmail | The address you forward **from**, e.g. `['you@hotmail.com']` |

### Step 4: Store the keys as Script Properties

<p align="center">
<img src="images/setup/S03-script-properties.png" alt="Apps Script project settings: script properties for the Discord webhook and OpenAI key"/>
</p>

Click the gear icon on the left of the Apps Script editor (Project Settings), set the time zone to **London**, then add two properties with the names exactly as shown (`DISCORD_WEBHOOK_URL` and `OPENAI_API_KEY`) and your secrets as the values. Then click **Save script properties**. Keeping secrets here means they never appear in the code, or in this repo. Path A adds a third property, `MS_CLIENT_ID`, in [A4](#a4-add-the-client-id-as-a-script-property).

### Step 5: Run setup

<p align="center">
<img src="images/setup/S04-function-picker-gotcha.png" alt="Apps Script toolbar: the function picker defaults to onOpen"/>
</p>

The step that wasn't obvious: the dropdown to the right of **Debug** is the *function picker*, and it defaults to `onOpen`. Clicking Run with that selected finishes instantly and does nothing useful.

<p align="center">
<img src="images/setup/S05-run-setup.png" alt="Apps Script: setup selected, Run button, execution log showing Discord and OpenAI both working"/>
</p>

Pick **`setup` (1)**, click **Run (2)** and allow the permissions prompt (Google warns the app is unverified, which is expected for your own script). The log confirms **"Discord and OpenAI both working" (3)**, and a test message appears in Discord. The gear **(4)** is where the Script Properties from Step 4 live.

`setup` builds the Applications and Log tabs, adds the dropdowns and checkboxes, and creates the time-driven triggers. It removes any old copies first, so running it again never duplicates them.

**Now follow your path:** [Part 2A (Outlook or Hotmail)](#part-2a-outlook-or-hotmail-inbox-microsoft-graph) or [Part 2B (Gmail)](#part-2b-gmail-inbox).

---

## Part 2A: Outlook or Hotmail Inbox (Microsoft Graph)

The tracker signs in to your mailbox once, using the OAuth 2.0 device-code flow, and from then on reads it directly through the Microsoft Graph API. To do that, Microsoft needs to know which app is asking, so you register one in Microsoft Entra ID (formerly Azure Active Directory). It's free and takes about 10 minutes. Nothing is forwarded, and it keeps working with your computer off.

### A1. Create a free Azure account

<p align="center">
<img src="images/setup/A01-azure-free-account.png" alt="Azure free account page with the Try Azure for free button highlighted"/>
</p>

A personal Microsoft account can't register apps until it has a **directory (tenant)** to keep them in, and the free Azure account creates one. Go to azure.microsoft.com/free, click **Try Azure for free (1)** and sign up. Using the same Microsoft account as your job inbox keeps things simple. Microsoft asks for a card to verify your identity, but app registrations cost nothing and keep working after the free trial ends, because they belong to the Entra tenant, not to the Azure subscription.

If the portal later says *"user account does not exist in tenant"*, the sign-up hasn't finished creating your directory yet. *Azure for Students* can also refuse personal addresses; the standard free account works.

### A2. Register an app in Microsoft Entra ID

<p align="center">
<img src="images/setup/A02-app-registrations.png" alt="Azure portal: search bar, then App registrations page with the New registration button"/>
</p>

In portal.azure.com, type **App registrations** into the search bar **(1)** and open it, then click **New registration (2)**.

<p align="center">
<img src="images/setup/A03-register-app.png" alt="Register an application form: name, supported account types and the Register button"/>
</p>

- **Name (1):** anything you'll recognise, e.g. *Job Tracker*. It's the name you'll see on the Microsoft consent screen.
- **Supported account types (2):** the setting that matters. It defaults to *Single tenant only*, which only allows accounts inside your new directory. Change it to **Personal Microsoft accounts only**, because Outlook.com and Hotmail are consumer accounts and sign in through the `/consumers` endpoint.
- **Redirect URI:** leave it blank. The device-code flow doesn't redirect anywhere.
- Click **Register (3)**.

### A3. Copy the client ID and allow public client flows

<p align="center">
<img src="images/setup/A04-app-overview-client-id.png" alt="App overview: Application (client) ID, supported account types set to Personal Microsoft account users, Manage menu"/>
</p>

1. On the app's **Overview** page, copy the **Application (client) ID (1)**. It identifies the app, not you, and it isn't a secret, but there's no reason to publish it either.
2. Check that **Supported account types (2)** says *Personal Microsoft account users*. If it doesn't, the sign-in in A5 fails with *"The client does not exist or is not enabled for consumers"*.
3. Open **Manage › Authentication (3)** and set **Allow public client flows** to **Yes** (on the **Settings** tab in the newer layout, under **Advanced settings** in the older one), then **Save**. This marks the app as a *public client*: it can't keep a secret safe, so it never gets one and signs in with the device code instead. Without it, Microsoft rejects the sign-in with error `AADSTS7000218`.

You don't need to add API permissions by hand. The tracker asks for exactly three delegated scopes when you sign in, and you approve them on Microsoft's consent screen:

| Scope | Why |
|---|---|
| `Mail.Read` | Read the job inbox. Read-only: it can't send, move or delete anything. |
| `User.Read` | Read the signed-in address, so the tracker can check you connected the right mailbox. |
| `offline_access` | Get a refresh token, so it keeps working without you signing in again. |

### A4. Add the client ID as a Script Property

Back in Apps Script, open **Project Settings** (the gear, as in [Step 4](#step-4-store-the-keys-as-script-properties)), click **Add script property**, and add:

| Property | Value |
|---|---|
| `MS_CLIENT_ID` | The Application (client) ID from A3 |

Click **Save script properties**.

### A5. Connect the mailbox

<p align="center">
<img src="images/setup/A05-connect-hotmail.png" alt="Apps Script: connectHotmail selected, Run, the execution log showing the sign-in code and then Hotmail connected directly"/>
</p>

1. In the function picker choose **`connectHotmail` (1)** and click **Run (2)**. (From the sheet, *Job Tracker › Connect Hotmail* does the same.)
2. The log **(3)** and your Discord channel show a link and a one-time code. On any device, open **microsoft.com/link**, enter the code, sign in **as the job inbox** and accept *"read your mail"*. The code lasts 15 minutes, and the script waits about 5 minutes for you before it stops checking (a later run picks the sign-in up anyway).
3. When **"Hotmail connected directly" (4)** appears, you're done. From now on every run reads the mailbox through Graph.

If you sign in with a different account than the one in `JOB_EMAILS`, the script refuses it and asks you to run `connectHotmail` again. Use a private browser window if your browser keeps choosing the wrong account.

On a new setup the first run imports the last 30 days of email. If you're switching over from forwarding, it carries on from the last forwarded email instead, so nothing in between is missed.

**Next:** [Part 3](#part-3-finish-both-paths).

---

## Part 2B: Gmail Inbox

Apps Script can read the Gmail account that owns the sheet with no extra sign-in, so this path needs no Azure account. Do **B1** if your applications already go to this Gmail, or **B2 and B3** if they go to another address that you forward into it.

### B1. Gmail as the job inbox (direct)

Set `JOB_EMAILS` to this Gmail address. Better still, use a **`+jobs` alias**: give job sites `you+jobs@gmail.com`, and put that in `JOB_EMAILS`. Gmail delivers it to your normal inbox (this is called *sub-addressing*), but the tracker only picks up mail sent to the alias, so your personal email is never sent to the AI.

There's nothing to forward here, so nothing can switch itself off, and the watchdog stays out of the way. Emails you send yourself from this Gmail, such as replies to recruiters, are ignored. **Next:** [Part 3](#part-3-finish-both-paths).

### B2. Forward another inbox into Gmail

My applications originally went to Outlook while the tracker read Gmail, so the first version forwarded one into the other. (Path A has since replaced this for me, but it still works for any provider that can forward mail.)

<p align="center">
<img src="images/setup/B01-outlook-forwarding.png" alt="Outlook settings: Forwarding and IMAP, Enable forwarding toggle, Save button"/>
</p>

In Outlook go to Settings › Email › **Forwarding and IMAP (1)** and switch on **Enable forwarding (2)**. The step that caught me out was **Save (3)**: it sits at the very bottom of the panel, and the toggle looks on even when it hasn't been saved. Until I clicked it, nothing was forwarded.

<p align="center">
<img src="images/setup/B02-outlook-forwarding-on.png" alt="Forwarding enabled with the Gmail address entered and Keep a copy ticked"/>
</p>

Enter the Gmail address and tick **Keep a copy of forwarded messages** so the original stays in Outlook. Forwarding only applies to emails that arrive *after* it's saved.

- **Add a second route.** Outlook pauses forwarding from time to time until you sign in and verify again. As a backup, also create an inbox rule (Settings › Mail › Rules › **Add new rule**: condition *Apply to all messages*, action **Redirect to** your Gmail address). If both routes deliver the same email, the script spots the matching `Message-ID` and processes it once.
- **Keep it out of junk.** Add your Gmail address to Outlook's **Junk email › Safe senders**. Forwarded mail sometimes lands in Gmail's Spam; the tracker searches Spam too, but a Gmail filter (*from:* your Outlook address › **Never send it to Spam**) keeps your inbox tidy.
- **Optional: Gmail API service.** In the Apps Script editor, click **Services +** › **Gmail API** › **Add**. It lets emails you forward in bulk (see [Catch-up](#how-path-b-works-gmail-and-the-forwarding-watchdog)) each get their own "Open email" link.

### B3. Turn on the forwarding watchdog

Sign in to a **different** Google account (not the tracker's Gmail), create a new Apps Script project at script.google.com, paste in [`src/canary-sender.gs`](src/canary-sender.gs), set `JOB_INBOX` to the address you forward from, then run **`setupCanary`** once. It has to be a separate account because Gmail quietly drops emails that leave an account and come back to it. See [How Path B Works](#how-path-b-works-gmail-and-the-forwarding-watchdog) for what happens next.

---

## Part 3: Finish (Both Paths)

### Step 6: Apply the design and test

Select **`styleTracker`** in the function picker and click Run to build the Dashboard and apply the theme. Then apply for a job (or wait for a real reply). Within 10 minutes a row appears and Discord announces it.

---

## How Path A Works: Microsoft Graph Direct Mode

Outlook forwarding kept pausing itself every few hours, so rather than keep monitoring it, I removed it. The tracker reads the job inbox directly through **Microsoft Graph** with read-only `Mail.Read` permission. It runs on Google's servers like everything else, so nothing depends on my PC being on.

- **Authentication:** the OAuth 2.0 device authorization grant against the `/consumers` authority (`login.microsoftonline.com/consumers/oauth2/v2.0`). `connectHotmail` requests a device code, posts the code to Discord and the log, then polls the token endpoint (respecting `authorization_pending` and `slow_down`) until you approve.
- **Tokens:** no password or client secret exists anywhere. Only a refresh token is stored, in Script Properties, and Microsoft rotates it on every use. Access tokens last about an hour and are refreshed automatically; a `401` is retried once with a fresh token.
- **Identity check:** after sign-in the script calls `/me` and refuses any mailbox that isn't listed in `JOB_EMAILS`, so it can't end up reading the wrong account.
- **Reading:** every 10 minutes it calls `/me/messages` with `$filter=receivedDateTime ge … and isDraft eq false`, sorted oldest first and paged through `@odata.nextLink`. That covers every folder (Focused, Other, Junk). A 1-hour overlap catches late arrivals, and `Prefer: outlook.body-content-type="text"` returns plain text for the AI.
- **De-duplication:** the RFC `internetMessageId` is checked against the Log tab, so an email is never handled twice, even across a switch between modes.
- **Links:** "Open email" uses the message's `webLink`, so it opens straight in Outlook on the web.
- **If access is ever revoked** (for example after a password change): the refresh fails with `invalid_grant`, the next run posts a *"Hotmail connection expired"* alert on Discord, and anything missed is read as soon as `connectHotmail` is run again.

## How Path B Works: Gmail and the Forwarding Watchdog

On Path B, every 10 minutes the script runs a Gmail search across all mail, Spam included (`in:anywhere`), for messages to, from or copied to the `JOB_EMAILS` addresses, with the same 1-hour overlap.

**Direct Gmail** needs nothing else. **Forwarded mail** adds one weak link that isn't in the code: the forwarding itself. Microsoft periodically pauses Outlook forwarding until the account is re-verified, and nothing tells you. The tracker can't fix that, but it notices within hours instead of days:

| Layer | What it does |
|---|---|
| **Two routes** | Account forwarding plus a "Redirect to" inbox rule. Copies are matched by RFC `Message-ID`, so one email never becomes two rows or two alerts. |
| **Canary email** | A tiny script in a second Google account emails the job inbox every 3 hours with a `[JT-CANARY]` subject. The tracker records it and bins it without spending an AI call. |
| **Down alert** | No forwarded email for 3 h 15 min (3 h + a grace period) → Discord alert with the fix steps, repeated every 6 hours while it stays off. |
| **Quiet hours** | Alerts only go out between **09:30 and midnight**. A break overnight is reported at 09:30; a blip that fixes itself overnight isn't reported at all. |
| **Recovery** | Once mail flows again → "✅ Forwarding is back on". |
| **Fallback** | If the canary isn't set up, it falls back to warning after 24 hours with no job email. |
| **Scope** | The watchdog only runs when an address in `JOB_EMAILS` is forwarded in from elsewhere. It's off for direct Gmail and for Path A. |
| **Catch-up** | Missed emails can be forwarded one by one *or all at once*: select them all, press Forward, send. Outlook attaches them as `.eml` files, and a small MIME parser unpacks each one (headers, base64, quoted-printable, HTML) and processes it as if it had arrived on its own, oldest first, with its original date. With the Gmail API service added, each one is also copied into Gmail (under a `JT-unpacked` label), so its "Open email" link opens that email rather than the whole bundle. An older email can fill gaps in a row but never overwrites newer information. Anything already tracked is skipped by `Message-ID` or matched to its existing row, so over-selecting is harmless. A single "Fw:" works too: the AI reads the original quoted inside it. |

---

## Configuration

Everything adjustable is in the `CONFIG` block at the top of [`src/Code.gs`](src/Code.gs):

| Setting | Default | What it does |
|---|---|---|
| `JOB_EMAILS` | your inbox | The job inbox address(es). See the table in [Step 3](#step-3-create-the-sheet-and-paste-the-code) |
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

Secrets and IDs live in **Script Properties**, not in the code:

| Property | Needed for | What it is |
|---|---|---|
| `OPENAI_API_KEY` | Both paths | OpenAI API key |
| `DISCORD_WEBHOOK_URL` | Both paths | Discord channel webhook |
| `MS_CLIENT_ID` | Path A | Application (client) ID of your Entra app registration |

The **Job Tracker** menu in the sheet has *Check emails now*, *Send reminders now*, *Test connections*, *Apply design & refresh dashboard*, *Tidy rows*, *Connect Hotmail*, *Disconnect Hotmail* and *Fix "Open email" links from bulk forwards*.

## Troubleshooting

| Symptom | Path | Cause and fix |
|---|---|---|
| Run finishes instantly and nothing happens | Both | The function picker is still on `onOpen`. Pick the function you meant first. |
| `Missing Script Property …` | Both | A property name is misspelt or missing. Names are case-sensitive. |
| *"The client does not exist or is not enabled for consumers"* | A | The app's account type isn't *Personal Microsoft accounts*. Register a new app with that setting (A2). |
| `AADSTS7000218` (asks for a client secret) | A | *Allow public client flows* is still off (A3). |
| *"You signed in as …, but the job inbox is …"* | A | You approved the code with the wrong Microsoft account. Run `connectHotmail` again, in a private window. |
| *"Hotmail connection expired"* alert on Discord | A | Microsoft revoked the refresh token (password change, removed consent, long inactivity). Run `connectHotmail`; missed mail is caught up. |
| No rows appear from Gmail | B | `JOB_EMAILS` must match the address the mail was sent to, including any `+jobs` alias. |
| "Outlook forwarding looks OFF" alert | B (forwarded) | Follow the steps in the alert: sign in to Outlook, re-enable forwarding, **Save**, then forward anything you missed in one go. |

## Security and Privacy

- API keys, the webhook URL, the client ID and OAuth tokens live only in **Script Properties**, never in code or in Git.
- **Least privilege:** Path A uses delegated, read-only `Mail.Read`. The app is a public client with no client secret to leak, and access can be revoked at any time from the Microsoft account's privacy settings (*Apps and services you've given access to*).
- The OpenAI account is **prepaid** with auto-reload off, and the key can be **restricted** to model calls only.
- Email content is treated as **untrusted**: the AI is told never to follow instructions inside an email, and it can only return data fields, which the code checks.
- Only emails addressed to the job inbox are read. Personal mail is never sent to the AI: Path A only connects the job mailbox, and Path B only searches for the `JOB_EMAILS` addresses.
- Location is only recorded when the email states it for that role, never guessed from an office address or signature, and a location you type yourself is never overwritten.
- Screenshots in this repo have personal email addresses, names, tenant and client IDs and sign-in codes replaced.

## What I Learned

- **Never let an AI write directly to your data.** Treat its answer like user input: check the schema, check that it makes sense, and flag anything uncertain.
- **Fix the root cause, not just the symptom.** I built a watchdog to catch Outlook forwarding pausing itself, and it worked, but the real fix was removing the forwarding entirely and reading the mailbox through Microsoft Graph with OAuth.
- **Identity settings decide everything.** The Entra app worked only once its account type was set to *personal Microsoft accounts* and public client flows were allowed. Both are one setting each, and both fail with error codes that make sense once you know what they mean.
- **`appendRow` and pre-formatted sheets don't mix.** The 1,000 checkbox cells I'd set up counted as "used", so new applications were written to row 1001 while the top of the sheet looked empty. The dashboard formulas still worked, which hid the bug. I replaced `appendRow` with a "first empty row" lookup and wrote `tidyRows()` to move existing data up without breaking the email links.
- **Settings that look on aren't always saved.** Outlook forwarding did nothing until I found the Save button at the bottom.
- **Defaults matter.** The Apps Script function picker defaulting to `onOpen` cost me a confusing "finished instantly" run.
- **Silent failures are the worst kind,** so the system checks itself: errors, stuck emails, expired sign-ins and broken forwarding all raise an alert.
- **Do the cost maths before you build.** Working out tokens per email showed the AI costs pennies, which justified using a more accurate model.

## Roadmap

- "Possible miss" alert: if the AI ignores an email containing words like *interview* or *offer*, ping me anyway
- Weekly summary message (applications sent, response rate, upcoming deadlines)
- Test the cheaper GPT-5.4 nano model against a week of logged emails before switching

## How It Was Built

I defined the requirements, made the design decisions (Apps Script instead of n8n, the validation rules, the safety nets, Graph instead of forwarding), and deployed, tested and debugged it end to end. I used Claude as an AI pair-programmer to write and review the code with me.
