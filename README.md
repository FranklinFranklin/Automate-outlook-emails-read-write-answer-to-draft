# Automate Outlook Emails: Read & Write AI Answer Drafts (n8n + Microsoft Graph + Google Gemini)

A self-hosted **n8n workflow template** that automatically reads incoming unread emails in **Microsoft 365 / Outlook**, generates a polite, context-aware reply using **Google Gemini**, and saves it directly as a **threaded Reply Draft** inside Outlook — **without auto-sending** and **without needing a public URL or OAuth Redirect URI**.

Ideal for self-hosted n8n instances running strictly on a private **LAN / Docker** network (`http://192.168.x.x:5678` or `http://10.x.x.x:5678`).

---

## Why This Template Uses Microsoft Graph Client Credentials (App-Only)

n8n's built-in *Microsoft Outlook* node relies on interactive browser OAuth (`Authorization Code`) and requires a Redirect URI. Microsoft Entra ID blocks plain `http://` redirect URIs for LAN IP addresses (causing `AADSTS50011` / `HTTP scheme not allowed` errors).

By using **Microsoft Graph API with `OAuth2 Client Credentials`**:
- **Zero Redirect URIs required** — n8n never needs to be exposed to the internet.
- **No expiring browser sessions** — token acquisition happens unattended via HTTPS.
- **Native threaded reply drafts** — uses Graph's `createReply` endpoint so drafts appear inside the exact email conversation.
- **Keeps emails unread** — applies an Outlook category tag (`AI Draft`) after creating a draft, leaving emails unread for human review.
- **Prevents duplicates & HTTP 429 rate limits** — checks existing Drafts first, processes emails strictly 1-by-1 via `Loop Over Items` + `Rate Limit Wait` (avoiding Microsoft's `MailboxConcurrency` limit of 4 concurrent requests), and includes automatic retries.

---

## Workflow Architecture

1. **Schedule Trigger** — Polls on a configurable interval (default: every 1 minute).
2. **Workflow Config** — Single node holding your mailbox email, company name, category tag, reply language, signature, and batch limit.
3. **Fetch Unread Emails (Graph)** — Calls `GET /users/{mailbox}/mailFolders/Inbox/messages` filtered by `isRead eq false`.
4. **Fetch Existing Drafts (Graph)** — Fetches `conversationId` values from `Drafts` so threads that already have a draft are skipped.
5. **Filter & Clean Emails** — Filters out drafts, self-sent emails, `noreply`/`no-reply`/`donotreply`/`mailer-daemon`/`postmaster`, and emails already tagged with `aiCategoryTag`; strips HTML into clean plain text.
6. **Loop Over Items** (`Batch Size: 1`) — Processes one email at a time.
7. **Generate Draft Reply (Google Gemini)** — Generates a tailored reply using `gemini-2.5-flash`.
8. **Build Reply Payload** — Safely HTML-escapes the AI output and builds valid JSON payloads for both `createReply` and category tagging.
9. **Create Reply Draft (Graph)** — Calls `POST /users/{mailbox}/messages/{id}/createReply`.
10. **Tag Email as Processed (Graph)** — Calls `PATCH /users/{mailbox}/messages/{id}` to add the `AI Draft` category without marking the email as read.
11. **Rate Limit Wait** — Waits 1 second before looping to the next email.

---

## Prerequisites

- Self-hosted **n8n** (`v2.x` or newer)
- A **Microsoft 365 work/school tenant** (personal `@outlook.com` / `@hotmail.com` accounts do not support App-Only Client Credentials)
- A **Google Gemini API key** from [Google AI Studio](https://aistudio.google.com/)

---

## Setup Guide

### Step 1: Register an App in Microsoft Entra ID (Azure)

1. Go to the [Microsoft Entra admin center](https://entra.microsoft.com/) -> **Identity** -> **Applications** -> **App registrations** -> **New registration**.
2. Name the app (e.g., `n8n Outlook Draft Assistant`) and select **Accounts in this organizational directory only**.
   - Leave **Redirect URI** completely **blank**.
3. On the app's **Overview** page, copy:
   - **Application (client) ID**
   - **Directory (tenant) ID**
4. Go to **Certificates & secrets** -> **+ New client secret** -> **Add**.
   - Immediately copy the **Value** column *(not the Secret ID)*.
5. Go to **API permissions** -> **+ Add a permission** -> **Microsoft Graph** -> **Application permissions** *(do not select Delegated permissions)*.
6. Search for and add **`Mail.ReadWrite`**.
7. Click **Grant admin consent for [Your Organization]** until the status shows a green **Granted** checkmark.

> **Security Tip (Optional):** By default, `Mail.ReadWrite` application permission grants access to mailboxes across your tenant. In Exchange Online PowerShell, you can restrict the app registration to only the target mailbox (`New-ApplicationAccessPolicy` or RBAC for Applications in Exchange Online).

---

### Step 2: Import the Template into n8n

1. Download [`workflows/outlook-gemini-draft-reply.json`](workflows/outlook-gemini-draft-reply.json).
2. In n8n, create a new workflow -> click **`...` (Actions)** -> **Import from File...** and select `outlook-gemini-draft-reply.json`.

---

### Step 3: Create n8n Credentials

#### 1. Microsoft Graph (`OAuth2 API`)
In n8n, create a new **Generic -> OAuth2 API** credential and configure:

| Field | Value |
| --- | --- |
| **Grant Type** | `Client Credentials` |
| **Access Token URL** | `https://login.microsoftonline.com/<YOUR_TENANT_ID>/oauth2/v2.0/token` |
| **Client ID** | `<YOUR_APPLICATION_CLIENT_ID>` |
| **Client Secret** | `<YOUR_CLIENT_SECRET_VALUE>` |
| **Scope** | `https://graph.microsoft.com/.default` |
| **Authentication** | `Header` (`Send credentials as Basic Auth header`) |

Attach this credential to all four HTTP Request nodes:
- `Fetch Unread Emails (Graph)`
- `Fetch Existing Drafts (Graph)`
- `Create Reply Draft (Graph)`
- `Tag Email as Processed (Graph)`

#### 2. Google Gemini API (`Google Gemini(PaLM) Api`)
In n8n, create a **Google Gemini(PaLM) Api** credential with your API key from [Google AI Studio](https://aistudio.google.com/) and select it in **`Generate Draft Reply (Google Gemini)`**.

---

### Step 4: Customize `Workflow Config`

Open the **`Workflow Config`** node and replace the placeholder values with your own:

| Field | Example Value |
| --- | --- |
| `mailboxEmail` | `info@yourdomain.com` |
| `companyName` | `Acme Support` |
| `aiCategoryTag` | `AI Draft` |
| `replyLanguage` | `English` *(or `Dutch`, `German`, `French`, etc.)* |
| `replySignature` | `Best regards,\nAcme Support Team` |
| `maxEmailsPerRun` | `10` |

---

### Step 5: Test & Activate

1. Make sure there is at least one unread email in the target Inbox.
2. Click **Execute workflow** in n8n.
3. Open Outlook and confirm:
   - A reply draft was created directly inside the email thread.
   - The original email remains **unread** and has the `AI Draft` category attached.
4. Click **Publish / Active** to run automatically every minute.

---

## Troubleshooting

- **`Client authentication failed` (`invalid_client`)**: Double-check that you copied the Client Secret **Value** (not the Secret ID), that it has not expired, and that there are no leading/trailing spaces.
- **`Access is denied` / `403 Forbidden`**: Ensure **`Mail.ReadWrite`** was added under **Application permissions** (not Delegated) and **Grant admin consent** was clicked in Entra ID.
- **`429 MailboxConcurrency`**: Microsoft limits mailboxes to 4 concurrent requests. This template uses `Loop Over Items` (`Batch Size: 1`), a 1-second `Wait` node, and `Retry On Fail` to stay at concurrency `1`.

---

## License

[MIT](LICENSE)
