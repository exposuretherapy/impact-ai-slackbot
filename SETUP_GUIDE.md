# Impact AI — FDE Request Intake Bot: Setup Guide

This guide walks you through every step needed to get the Slack chatbot running, from creating the Slack app to deploying on a cloud server. No prior Slack bot experience required.

---

## What You'll Need Before Starting

1. **A Slack workspace** where you have admin access (you confirmed you have this)
2. **An Anthropic API key** — sign up at [console.anthropic.com](https://console.anthropic.com) if you haven't already
3. **Python 3.10+** installed on your computer (for local testing)
4. **A cloud hosting account** (we'll use Railway — free tier is fine for prototyping)

---

## Part 1: Create the Slack App (15 minutes)

### Step 1 — Go to the Slack API portal

Open [api.slack.com/apps](https://api.slack.com/apps) and click **"Create New App"**.

Choose **"From scratch"** (not from a manifest).

- **App Name:** `Impact AI Intake Bot`
- **Workspace:** Select your Impact AI workspace
- Click **"Create App"**

### Step 2 — Enable Socket Mode

Socket Mode lets your bot connect without a public URL — perfect for development and simple deployments.

1. In the left sidebar, go to **Settings → Socket Mode**
2. Toggle **Enable Socket Mode** to ON
3. You'll be prompted to create an **App-Level Token**:
   - Token name: `socket-token`
   - Scope: `connections:write`
   - Click **"Generate"**
4. **Copy this token** (starts with `xapp-...`). This is your `SLACK_APP_TOKEN`.

### Step 3 — Set Bot Permissions (OAuth Scopes)

1. Go to **Features → OAuth & Permissions**
2. Scroll to **Bot Token Scopes** and add these scopes:

| Scope | What it does |
|-------|-------------|
| `app_mentions:read` | Bot sees when someone @mentions it |
| `chat:write` | Bot can send messages |
| `channels:history` | Bot can read channel messages (for threads) |
| `groups:history` | Same, for private channels |
| `im:history` | Same, for DMs |
| `users:read` | Bot can look up user display names |

### Step 4 — Enable Events

1. Go to **Features → Event Subscriptions**
2. Toggle **Enable Events** to ON
3. Under **Subscribe to bot events**, add:
   - `app_mention`
   - `message.channels`
   - `message.groups`
   - `message.im`

4. Click **"Save Changes"**

### Step 5 — Enable the Home Tab (optional but nice)

1. Go to **Features → App Home**
2. Toggle **Home Tab** to ON

### Step 6 — Install the App

1. Go to **Settings → Install App**
2. Click **"Install to Workspace"**
3. Authorize the permissions
4. **Copy the Bot User OAuth Token** (starts with `xoxb-...`). This is your `SLACK_BOT_TOKEN`.

### Step 7 — Invite the Bot to a Channel

In Slack, go to the channel where FDEs will submit requests. Type:

```
/invite @Impact AI Intake Bot
```

---

## Part 2: Get Your Anthropic API Key (5 minutes)

1. Go to [console.anthropic.com](https://console.anthropic.com)
2. Sign up or log in
3. Go to **API Keys** in the left sidebar
4. Click **"Create Key"**, name it `impact-ai-slackbot`
5. Copy the key (starts with `sk-ant-...`). This is your `ANTHROPIC_API_KEY`.

**Pricing note:** Claude Sonnet costs roughly $3 per million input tokens and $15 per million output tokens. A typical 10-question intake session uses about 4,000–8,000 tokens total, costing roughly $0.02–$0.05 per session.

---

## Part 3: Run the Bot Locally (10 minutes)

### Step 1 — Set up the project

```bash
cd SlackBot
python -m venv venv

# macOS/Linux:
source venv/bin/activate

# Windows:
venv\Scripts\activate

pip install -r requirements.txt
```

### Step 2 — Create your .env file

```bash
cp .env.example .env
```

Edit `.env` and paste in your three tokens:

```
SLACK_BOT_TOKEN=xoxb-your-actual-token
SLACK_APP_TOKEN=xapp-your-actual-token
ANTHROPIC_API_KEY=sk-ant-your-actual-key
```

### Step 3 — Run the bot

```bash
python bot.py
```

You should see:

```
⚡ Impact AI FDE Intake Bot is running (Socket Mode)...
```

### Step 4 — Test it

In your Slack channel, type:

```
@Impact AI Intake Bot I have a new request
```

The bot should respond with Q1 and begin the intake flow. Answer each question in the thread, and the bot will guide you through all 10. At the end, it will produce a feasibility assessment and save the request to `FDE_Request_Database.xlsx`.

---

## Part 4: Deploy to the Cloud (Railway)

Railway is the simplest option for a small Python bot. No Docker knowledge needed.

### Step 1 — Create a Railway account

Go to [railway.app](https://railway.app) and sign up (GitHub login works).

### Step 2 — Push your code to GitHub

```bash
cd SlackBot
git init
echo ".env" > .gitignore
echo "venv/" >> .gitignore
echo "__pycache__/" >> .gitignore
git add .
git commit -m "Initial commit: Impact AI Slack bot"
```

Create a new GitHub repo (e.g., `impact-ai-slackbot`) and push:

```bash
git remote add origin https://github.com/YOUR_USERNAME/impact-ai-slackbot.git
git branch -M main
git push -u origin main
```

### Step 3 — Deploy on Railway

1. In Railway, click **"New Project" → "Deploy from GitHub repo"**
2. Select your `impact-ai-slackbot` repo
3. Railway will auto-detect it as a Python project
4. Go to the **Variables** tab and add:
   - `SLACK_BOT_TOKEN` = your xoxb token
   - `SLACK_APP_TOKEN` = your xapp token
   - `ANTHROPIC_API_KEY` = your sk-ant key
5. Go to **Settings → Start Command** and set it to:
   ```
   python bot.py
   ```
6. Click **Deploy**

The bot will start running in the cloud and stay online 24/7.

### Alternative: Heroku

If you prefer Heroku, create a `Procfile` in the SlackBot folder:

```
worker: python bot.py
```

Then deploy with:

```bash
heroku create impact-ai-slackbot
heroku config:set SLACK_BOT_TOKEN=xoxb-...
heroku config:set SLACK_APP_TOKEN=xapp-...
heroku config:set ANTHROPIC_API_KEY=sk-ant-...
git push heroku main
heroku ps:scale worker=1
```

---

## Part 5: How the Bot Works (Reference)

### Conversation Flow

1. An FDE @mentions the bot in a channel
2. The bot starts a thread and asks Q1 (Request Summary)
3. After each FDE answer, Claude:
   - Acknowledges the answer
   - Checks if it's detailed enough (pushes back if vague)
   - Cross-references against known projects, team capacity, etc.
   - Moves to the next question (or asks a clarifying follow-up)
4. After Q10, Claude produces a structured JSON with:
   - All 10 answers summarized
   - A **feasibility score (1–10)**
   - Recommended team members
   - Estimated cost range
   - Risk flags
5. The bot saves the request to `FDE_Request_Database.xlsx`
6. The dev team reviews via the Excel file or Dashboard sheet

### The 10 Questions

| # | Label | What it captures |
|---|-------|-----------------|
| Q1 | Request Summary | What is being asked for |
| Q2 | Customer & Site | Who and where |
| Q3 | Business Problem | The "why" behind the request |
| Q4 | POC Status | How mature is the idea |
| Q5 | Technical Scope | Systems, data, equipment involved |
| Q6 | Similarity to Past Work | Overlap with existing projects |
| Q7 | Effort & Timeline | Urgency and estimated hours |
| Q8 | Customer Constraints | Special requirements or restrictions |
| Q9 | Success Criteria | How to measure "done" |
| Q10 | FDE Availability | How much the FDE can support |

### Feasibility Scoring (1–10)

The score considers:
- **Similarity to past work** — if we've done something like this before, score goes up
- **Team capacity** — checks how many active projects each team member has
- **Technical complexity** — matches required skills against team strengths
- **Requirement clarity** — vague requests score lower
- **POC maturity** — validated POCs score higher

### Excel Database

The `FDE_Request_Database.xlsx` file has two sheets:
- **Dashboard** — live summary metrics (total requests, avg score, status breakdown)
- **FDE Requests** — one row per submitted request with all 22 columns

### Bot Commands

In any active intake thread, the FDE can type:
- `cancel` / `quit` / `exit` — cancels the current session
- Sessions auto-expire after 60 minutes of inactivity

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| Bot doesn't respond to @mentions | Make sure the bot is invited to the channel (`/invite @Impact AI Intake Bot`) |
| "not_in_channel" error | Same — the bot needs to be in the channel |
| "invalid_auth" error | Check your `SLACK_BOT_TOKEN` in `.env` — make sure it starts with `xoxb-` |
| Socket mode connection fails | Check your `SLACK_APP_TOKEN` — make sure it starts with `xapp-` |
| Claude errors | Verify your `ANTHROPIC_API_KEY` and check your account has credits |
| Excel file not saving | Make sure the `SlackBot/` directory is writable by the process |
| Bot responds but seems confused | Check that Socket Mode is enabled in your Slack app settings |

---

## Cost Estimate

- **Slack:** Free (standard workspace)
- **Claude API:** ~$0.02–$0.05 per intake session (Claude Sonnet)
- **Railway hosting:** Free tier covers small bots; $5/month for reliable uptime
- **Total for ~100 sessions/month:** Under $10/month
