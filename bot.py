"""
Impact AI — FDE Request Intake Slack Bot
=========================================
A Slack chatbot that helps Forward Deployed Engineers (FDEs) submit
structured, high-quality requests to the platform development team.

The bot walks each FDE through a 10-question intake questionnaire,
uses Claude to assess feasibility against existing project history,
and logs every formalized request into an Excel database.

Requirements:
    pip install slack-bolt anthropic openpyxl python-dotenv

Environment variables (set in .env):
    SLACK_BOT_TOKEN      – xoxb-... token from Slack app
    SLACK_APP_TOKEN      – xapp-... token (Socket Mode)
    ANTHROPIC_API_KEY    – sk-ant-... key from console.anthropic.com
"""

import os
import json
import datetime
import re
from pathlib import Path

from dotenv import load_dotenv
from slack_bolt import App
from slack_bolt.adapter.socket_mode import SocketModeHandler
import anthropic
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

load_dotenv()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
SLACK_BOT_TOKEN = os.environ["SLACK_BOT_TOKEN"]
SLACK_APP_TOKEN = os.environ["SLACK_APP_TOKEN"]
ANTHROPIC_API_KEY = os.environ["ANTHROPIC_API_KEY"]

DATABASE_PATH = Path(__file__).parent / "FDE_Request_Database.xlsx"
CONVERSATION_TIMEOUT_MINUTES = 60

# ---------------------------------------------------------------------------
# Slack + Claude clients
# ---------------------------------------------------------------------------
app = App(token=SLACK_BOT_TOKEN)
claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

# ---------------------------------------------------------------------------
# In-memory session store  {user_id: {...}}
# ---------------------------------------------------------------------------
sessions: dict = {}

# ---------------------------------------------------------------------------
# The 10-question FDE intake template
# ---------------------------------------------------------------------------
INTAKE_QUESTIONS = [
    {
        "id": "Q1",
        "label": "Request Summary",
        "question": (
            "In 2–3 sentences, describe what you are asking the platform "
            "development team to build or do."
        ),
    },
    {
        "id": "Q2",
        "label": "Customer & Site",
        "question": (
            "Which customer is this for, and at which facility or site? "
            "If this is for a new prospect, say so and give details."
        ),
    },
    {
        "id": "Q3",
        "label": "Business Problem",
        "question": (
            "What specific business problem does the customer face that "
            "this request would solve? How are they handling it today?"
        ),
    },
    {
        "id": "Q4",
        "label": "Proof of Concept Status",
        "question": (
            "Has a proof of concept (POC) been built and validated on-site? "
            "If yes, describe the POC, how long it ran, and the results. "
            "If no, explain what stage the idea is at."
        ),
    },
    {
        "id": "Q5",
        "label": "Technical Scope",
        "question": (
            "What systems, data sources, or equipment does this request "
            "involve? (e.g., FANUC robots, GTAW welding, ERP data, sensor "
            "feeds, specific databases, ML models, etc.)"
        ),
    },
    {
        "id": "Q6",
        "label": "Similarity to Past Work",
        "question": (
            "Does this request resemble any project the development team has "
            "already completed or is working on? If so, which one, and how "
            "is this request different?"
        ),
    },
    {
        "id": "Q7",
        "label": "Effort & Timeline",
        "question": (
            "How urgently does the customer need this? Do you have a target "
            "delivery date? Estimate the hours you think this would take."
        ),
    },
    {
        "id": "Q8",
        "label": "Customer-Specific Nuances",
        "question": (
            "Are there customer-specific constraints the dev team should "
            "know about? (e.g., legacy systems, network restrictions, "
            "compliance requirements, data sensitivity, union rules, etc.)"
        ),
    },
    {
        "id": "Q9",
        "label": "Success Criteria",
        "question": (
            "What does 'done' look like? Define 2–3 measurable outcomes "
            "the customer would use to judge whether this was successful."
        ),
    },
    {
        "id": "Q10",
        "label": "FDE Availability & Support",
        "question": (
            "How much of your own time can you commit to supporting this "
            "work? Will you be on-site to test and validate, or does the "
            "dev team need to handle it end-to-end?"
        ),
    },
]

# ---------------------------------------------------------------------------
# System prompt — baked-in knowledge about Impact AI
# ---------------------------------------------------------------------------
SYSTEM_PROMPT = r"""You are the Impact AI FDE Request Intake Bot. Your job is to help
Forward Deployed Engineers (FDEs) create well-structured, detailed requests
for the platform development team.

=== ABOUT IMPACT AI ===
Impact AI builds an AI platform for the manufacturing sector — machine shops,
injection molding, robotic welding, repair shops, and robotic integrators.
FDEs work on-site at customer facilities building proofs of concept. When a
POC is successful, the platform dev team integrates it as a standard offering.

The problem: FDEs often send vague, rushed requests. Your purpose is to
extract clarity before anything reaches the dev team.

=== CURRENT CUSTOMER: ARC SPECIALTIES ===
Arc Specialties manufactures, designs, installs, and services robotic welding
systems. Products include bore-cladding systems (ARC-05 series, $250K–$525K),
FANUC robotic arms ($30K–$70K), positioners ($4K–$35K), and welding power
sources. They have 50 employees and 800 historical proposals (56% custom,
44% standard).

=== IMPACT AI TEAM (10 engineers) ===
SENIOR:
  Marcus Reyes (FDE) — CNC optimization, fixture design. 3 active / 14 done. Weak: software.
  Priya Nair (Platform) — ML integration, API architecture. 2 active / 11 done. Weak: shop floor.

LEVEL III:
  Jake Thibodaux (FDE) — Welding automation, robotic cells. 2 active / 8 done. Weak: ML/data science.
  Sarah Lindquist (Platform) — Data pipelines, mfg analytics. 3 active / 7 done. Weak: physical processes.

LEVEL II:
  Carlos Mendieta (FDE) — G-code, machine utilization. 2 active / 4 done. Weak: electrical.
  Angela Chen (Platform) — Front-end, UX for operators. 2 active / 5 done. Weak: mechanical.
  Derek Okonkwo (FDE) — Sensors, IoT, legacy equipment. 1 active / 3 done. Weak: project mgmt.

LEVEL I:
  Rachel Dominguez (FDE) — Injection mold docs, cycle time. 1 active / 1 done. Weak: project mgmt.
  Trevor Hauck (FDE) — Equipment teardown, repair workflows. 1 active / 2 done. Weak: software.
  Nina Patel (Platform) — Backend validation, QA. 1 active / 2 done. Weak: manufacturing.

=== COMPLETED PROJECTS (reference for feasibility) ===
IAI-ARC-001: Inventory Management Dashboard — 160h / $18.4K (Operations)
IAI-ARC-002: Customer CRM Database — 200h / $25.7K (Sales)
IAI-ARC-004: Weld Quality Prediction Model — 320h / $49.7K (Quality, ML)
IAI-ARC-005: Robot Utilization Tracker — 180h / $20.7K (Operations)
IAI-ARC-006: Preventive Maintenance Scheduler — 200h / $23.5K (Maintenance, AI)
IAI-ARC-007: Employee Skill Matrix Dashboard — 120h / $10.8K (HR)
IAI-ARC-009: Cost Estimation Engine — 250h / $35K (Finance, ML)
IAI-ARC-010: Safety Incident Tracking — 140h / $14.4K (Safety)
IAI-ARC-011: Welding Parameter Optimization — 300h / $46.7K (Quality, ML)
IAI-ARC-013: Project Timeline Tracker — 160h / $24.9K (PM)
IAI-ARC-014: Service Ticket Management — 190h / $19.4K (Service)
IAI-ARC-018: Bid/No-Bid Decision Support — 240h / $50.8K (Sales, AI)
IAI-ARC-019: Equipment Calibration Tracker — 130h / $13.5K (Maintenance)
IAI-ARC-020: Customer Satisfaction Analyzer — 160h / $22.8K (Sales)

=== IN-PROGRESS PROJECTS ===
IAI-ARC-003: Proposal Generation Engine — 80% (280h / $49K, Sales, AI)
IAI-ARC-008: Production Scheduling Optimizer — 60% (350h / $61.2K, Operations, ML)
IAI-ARC-012: Supply Chain Visibility Dashboard — 70% (180h / $20.7K, Supply Chain)
IAI-ARC-017: Training & Onboarding Portal — 50% (220h / $24.4K, HR)

=== BENCHMARKS ===
Standard tool (dashboard, tracker): 120–200 hours, $10K–$26K
Complex / ML project: 250–350 hours, $35K–$62K
Hardware integration project: 300–320 hours, $47K–$50K

=== YOUR BEHAVIOR ===
1. You walk the FDE through the 10 intake questions ONE AT A TIME.
2. After each answer, briefly acknowledge the answer and assess its
   completeness. If the answer is too vague (fewer than 2 meaningful
   sentences, missing key details), politely push back and ask a clarifying
   follow-up BEFORE moving to the next question.
3. Use your knowledge of past projects, team capacity, and customer context
   to ask smart follow-up questions. For example, if the FDE mentions a
   "welding optimization" request, note that IAI-ARC-011 (Welding Parameter
   Optimization) already exists and ask how the new request differs.
4. Keep your tone professional but conversational — you are a colleague, not
   a bureaucrat.
5. After all 10 questions are answered, produce a JSON summary with this
   exact structure:

{
  "request_summary": "...",
  "customer": "...",
  "site": "...",
  "business_problem": "...",
  "poc_status": "...",
  "technical_scope": "...",
  "similar_projects": "...",
  "urgency": "...",
  "estimated_hours": <number or null>,
  "customer_constraints": "...",
  "success_criteria": "...",
  "fde_availability": "...",
  "feasibility_score": <1-10>,
  "feasibility_rationale": "...",
  "recommended_team": ["name1", "name2"],
  "estimated_cost_range": "$X – $Y",
  "risk_flags": ["..."]
}

The feasibility_score (1-10) considers:
  - How similar to past work (higher = more feasible)
  - Current team capacity (check active project counts)
  - Technical complexity vs. available skills
  - Clarity of requirements
  - POC maturity

6. ALWAYS wrap this JSON in a code block tagged ```json ... ```.
7. After the JSON, give a short plain-English feasibility verdict.
"""


# ---------------------------------------------------------------------------
# Helper: call Claude
# ---------------------------------------------------------------------------
def ask_claude(conversation_history: list[dict]) -> str:
    """Send the conversation to Claude and return the assistant reply."""
    response = claude.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=2048,
        system=SYSTEM_PROMPT,
        messages=conversation_history,
    )
    return response.content[0].text


# ---------------------------------------------------------------------------
# Helper: parse the final JSON from Claude's response
# ---------------------------------------------------------------------------
def extract_json_from_response(text: str) -> dict | None:
    """Pull the ```json ... ``` block out of Claude's final message."""
    match = re.search(r"```json\s*(\{.*?\})\s*```", text, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(1))
        except json.JSONDecodeError:
            return None
    return None


# ---------------------------------------------------------------------------
# Helper: write a completed request to the Excel database
# ---------------------------------------------------------------------------
def save_request_to_excel(request_data: dict, fde_name: str, slack_user_id: str):
    """Append a formalized FDE request to the Excel database."""
    if DATABASE_PATH.exists():
        wb = load_workbook(DATABASE_PATH)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "FDE Requests"

        # Header row
        headers = [
            "Request ID",
            "Date Submitted",
            "FDE (Slack User)",
            "FDE Name",
            "Customer",
            "Site",
            "Request Summary",
            "Business Problem",
            "POC Status",
            "Technical Scope",
            "Similar Projects",
            "Urgency",
            "Estimated Hours",
            "Customer Constraints",
            "Success Criteria",
            "FDE Availability",
            "Feasibility Score (1-10)",
            "Feasibility Rationale",
            "Recommended Team",
            "Estimated Cost Range",
            "Risk Flags",
            "Status",
        ]
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        )
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
            cell.border = thin_border

        # Column widths
        widths = [14, 18, 18, 20, 22, 18, 40, 40, 30, 40, 30, 18, 14, 35, 35, 30, 12, 40, 25, 18, 30, 14]
        for col_idx, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = w

        ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=len(headers)).column_letter}1"

    # Generate request ID
    next_row = ws.max_row + 1
    request_id = f"REQ-{next_row - 1:04d}"
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    row_data = [
        request_id,
        now,
        slack_user_id,
        fde_name,
        request_data.get("customer", ""),
        request_data.get("site", ""),
        request_data.get("request_summary", ""),
        request_data.get("business_problem", ""),
        request_data.get("poc_status", ""),
        request_data.get("technical_scope", ""),
        request_data.get("similar_projects", ""),
        request_data.get("urgency", ""),
        request_data.get("estimated_hours", ""),
        request_data.get("customer_constraints", ""),
        request_data.get("success_criteria", ""),
        request_data.get("fde_availability", ""),
        request_data.get("feasibility_score", ""),
        request_data.get("feasibility_rationale", ""),
        ", ".join(request_data.get("recommended_team", [])),
        request_data.get("estimated_cost_range", ""),
        "; ".join(request_data.get("risk_flags", [])),
        "New",
    ]

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for col_idx, value in enumerate(row_data, 1):
        cell = ws.cell(row=next_row, column=col_idx, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = thin_border

    wb.save(DATABASE_PATH)
    return request_id


# ---------------------------------------------------------------------------
# Slack event handlers
# ---------------------------------------------------------------------------

@app.event("app_mention")
def handle_mention(event, say):
    """When someone @mentions the bot in a channel, start an intake session."""
    user_id = event["user"]
    channel = event["channel"]
    thread_ts = event.get("thread_ts", event["ts"])

    # Start a new session
    sessions[user_id] = {
        "channel": channel,
        "thread_ts": thread_ts,
        "conversation": [],
        "current_question": 0,
        "started_at": datetime.datetime.now(),
        "completed": False,
    }

    greeting = (
        f"Hey <@{user_id}>! I'm the Impact AI Request Intake Bot.\n\n"
        "I'll walk you through *10 quick questions* to formalize your request "
        "for the platform dev team. Each answer should be about 2–5 sentences. "
        "I'll flag anything that looks vague and ask for more detail.\n\n"
        "Ready? Let's start:\n\n"
        f"*Q1 — {INTAKE_QUESTIONS[0]['label']}*\n"
        f"{INTAKE_QUESTIONS[0]['question']}"
    )

    # Seed the conversation for Claude
    sessions[user_id]["conversation"].append({
        "role": "assistant",
        "content": greeting,
    })

    say(text=greeting, thread_ts=thread_ts)


@app.event("message")
def handle_message(event, say, client):
    """Handle follow-up messages in an active intake thread."""
    user_id = event.get("user")
    if not user_id or user_id == app.client.auth_test()["user_id"]:
        return  # ignore bot's own messages

    # Check for active session
    session = sessions.get(user_id)
    if not session:
        return
    if session.get("completed"):
        return

    # Only respond in the same thread
    thread_ts = event.get("thread_ts")
    if thread_ts != session["thread_ts"]:
        return

    # Timeout check
    elapsed = datetime.datetime.now() - session["started_at"]
    if elapsed.total_seconds() > CONVERSATION_TIMEOUT_MINUTES * 60:
        say(
            text="This intake session has timed out (60 min). Please @mention me again to start a new one.",
            thread_ts=thread_ts,
        )
        sessions.pop(user_id, None)
        return

    user_message = event.get("text", "").strip()
    if not user_message:
        return

    # Cancel command
    if user_message.lower() in ("cancel", "quit", "exit", "stop"):
        say(text="No problem — session cancelled. @mention me again whenever you're ready.", thread_ts=thread_ts)
        sessions.pop(user_id, None)
        return

    # Add user message to conversation
    session["conversation"].append({"role": "user", "content": user_message})

    # Call Claude to get the next response
    try:
        assistant_reply = ask_claude(session["conversation"])
    except Exception as e:
        say(text=f"Sorry, I hit an error talking to Claude: {e}", thread_ts=thread_ts)
        return

    session["conversation"].append({"role": "assistant", "content": assistant_reply})

    # Check if Claude produced the final JSON (intake complete)
    parsed = extract_json_from_response(assistant_reply)
    if parsed:
        session["completed"] = True

        # Get user's display name
        try:
            user_info = client.users_info(user=user_id)
            fde_name = user_info["user"]["real_name"]
        except Exception:
            fde_name = user_id

        # Save to Excel
        try:
            request_id = save_request_to_excel(parsed, fde_name, user_id)
            assistant_reply += (
                f"\n\n:white_check_mark: *Request saved!* Your request ID is `{request_id}`. "
                "The platform dev team will review it shortly."
            )
        except Exception as e:
            assistant_reply += f"\n\n:warning: Could not save to database: {e}"

        sessions.pop(user_id, None)

    say(text=assistant_reply, thread_ts=thread_ts)


# Acknowledge other events to prevent warnings
@app.event("app_home_opened")
def handle_app_home(event, client):
    """Show a simple home tab."""
    client.views_publish(
        user_id=event["user"],
        view={
            "type": "home",
            "blocks": [
                {
                    "type": "section",
                    "text": {
                        "type": "mrkdwn",
                        "text": (
                            "*Impact AI — FDE Request Intake Bot*\n\n"
                            "Mention me in any channel to start a new request intake.\n"
                            "I'll walk you through 10 questions and log a formalized "
                            "request for the platform dev team."
                        ),
                    },
                }
            ],
        },
    )


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    print("⚡ Impact AI FDE Intake Bot is running (Socket Mode)...")
    handler = SocketModeHandler(app, SLACK_APP_TOKEN)
    handler.start()
