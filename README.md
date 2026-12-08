# Calendar Scheduling AI Agent

A LangChain agent that schedules meetings from your own Outlook calendar using plain-language requests, such as *"Schedule a project review with john@example.com tomorrow at 3 pm for 30 minutes in Room 4B"*. The model works out the details and drafts the invite. You review the preview, and nothing is sent until you type **yes** (terminal) or click **Schedule** (browser). Sent meetings are kept in a local SQLite database that you can browse from the chat page.

## How it works

```
Your request ──► agent (LangChain create_agent, Groq model)
                    │  works out subject, attendee, start, duration, location, agenda
                    │  asks a follow-up question if something is missing
                    ▼
                 schedule_teams_meeting tool
                    │  1. validates the fields
                    │  2. shows the meeting in a yellow preview panel
                    │  3. sends only if you type "yes"
                    ▼
                 classic Outlook desktop app (pywin32 COM)
                    creates a meeting request, sends the invite,
                    and adds the meeting to your calendar
                    │  only after Outlook has sent it
                    ▼
                 local SQLite database (my_database.db, SQLAlchemy)
                    records the meeting as SCHEDULED
                    (browser: "Show All Meetings")
```

| Part | Technology |
|---|---|
| Agent | LangChain 1.x `create_agent` (LangGraph underneath), keeps the last 20 messages so follow-ups like "make it 45 minutes" or "yes" refer to the latest draft |
| LLM | Groq (default), OpenRouter, Hugging Face or Ollama, all OpenAI-compatible |
| Calendar | Classic Outlook desktop app already signed in on this PC: no app registration, sign-in code or admin consent |
| Meeting history | SQLite + SQLAlchemy 2.x (`dbutils.py`), file `my_database.db` in the project folder |
| Browser UI | FastAPI + Jinja2 template (`web.py`, `templates/index.html`) |
| Terminal output | `rich` (panels, Markdown, spinner, preview) |

## The tool

`schedule_teams_meeting(recipients, subject, body, location, start, duration)` in `outlook_tool.py`:

| Field | Format |
|---|---|
| `recipients` | **One** attendee email address, for example `john@example.com` |
| `subject` | Meeting title |
| `body` | Agenda or description (plain text) |
| `location` | Room, address, or "Online" |
| `start` | `YYYY-MM-DD HH:MM` in 24-hour time, in your PC's/Outlook's time zone, for example `2026-12-04 15:00` |
| `duration` | Minutes, for example `30` |

All six fields are required. The attendee is added as **Required**. Outlook sends the invite from your account and keeps the meeting in your calendar.

## Meeting database

Every invite that Outlook sends is also saved in a local SQLite file, `my_database.db`, in the project folder (`dbutils.py`, table `Meeting`).

- The table is created automatically the first time the app starts.
- A meeting is saved **only after** Outlook has sent the invite. If Outlook fails, nothing is saved, so the database never lists a meeting that wasn't sent. If the invite goes out but saving fails, the reply says so with a warning.
- The file is always in the project folder, whichever folder you start the app from.
- `my_database.db` is listed in `.gitignore` (`*.db`) because it contains attendee email addresses. Delete the file to clear the history; a new empty one is created on the next start.

| Column | Contents |
|---|---|
| `meetingId` | Number assigned by the database |
| `meetingName` / `meetingSubject` | Meeting subject |
| `requiredUsers` | Attendee email address |
| `optionalUsers` | Optional attendees (empty for now: the tool can't take them yet) |
| `meetingBody` | Agenda or description |
| `meetingStartTime` | `YYYY-MM-DD HH:MM` |
| `meetingDurationInMinutes` | Minutes |
| `meetingLocation` | Location |
| `meetingStatus` | `SCHEDULED` or `CANCELLED` |

`Meeting` also has `updateMeeting`, `cancelMeeting` and `getAllMeetings` helpers. `getAllMeetings` powers the browser's **Show All Meetings** list. The agent doesn't call update or cancel yet, and they only change the database row, not the invite in Outlook.

## Safety: you always confirm

The confirmation is enforced **in code**, not just by the prompt:

- **Terminal:** the tool calls `confirm_in_terminal` (in `main.py`), which shows the attendee, subject, body, location, start and duration. The invite is sent only if you answer `yes` or `y`. Anything else (including Enter or Ctrl+C) cancels it.
- **Browser:** the tool never sends. It stores the meeting, and `web.py` shows it as a preview card. Only a click on **Schedule** (`POST /api/decision`) sends the invite. Sending a new message instead discards the waiting meeting.

Before the preview, the tool also checks the details:
- `start` must be a real `YYYY-MM-DD HH:MM` time in the future.
- `duration` must be whole minutes. "30 minutes", "1 hour" and "1.5 hours" are converted automatically.

The agent is given the current local date and time with every request, so "tomorrow" and "next Monday" work.

## Current limitations

- **One attendee per meeting.** Several addresses separated by commas or semicolons fail validation.
- **No Teams link is created automatically.** Despite the tool's name, it sends a standard Outlook meeting request. Put a link in the location or body if you need one.
- **No availability check.** The agent can't see your calendar or the attendee's free/busy, so it won't detect conflicts.
- **Create only.** The agent can't update or cancel meetings yet. Do that in Outlook. Changes made in Outlook aren't reflected in `my_database.db`.
- **No optional attendees.** The database has an `optionalUsers` column, but the tool has no field for it yet.
- **Classic Outlook on Windows only.** The new Outlook app can't be automated.

The system prompt describes checking availability, updating and cancelling, so those are ready for when such tools are added. Today only `schedule_teams_meeting` exists, and the prompt tells the model never to pretend it ran a tool it doesn't have.

## Setup (once, in cmd)

```cmd
cd /d "C:\Users\KartikSarraf\python-projects\calender scheduling"
uv venv --python 3.12 .venv
uv pip install --python .venv\Scripts\python.exe -r requirements.txt
notepad .env
```

In `.env`, set at least:

```
GROQ_API_KEY=<your free key from console.groq.com>
MODEL=
```

Leave `MODEL` empty for the default. The folder name contains a space, so keep the quotes in `cd`.

Use Python 3.11–3.13. Python 3.15 on this laptop has a broken pip, so don't create the venv with it.

## Run

There are two ways to chat with the same agent.

### Browser chat UI (FastAPI)

```cmd
cd /d "C:\Users\KartikSarraf\python-projects\calender scheduling"
.venv\Scripts\python.exe -m uvicorn web:app --port 8000
```

Then open http://127.0.0.1:8000. The meeting preview appears in the chat as a card with **Schedule** and **Cancel** buttons. The invite is sent only when you click **Schedule**.
- Click **Show All Meetings** in the header to see every meeting saved in `my_database.db` (scheduled and cancelled) in a table. Click **Close** or outside the window to go back to the chat.
- Click **New chat** to start over.
- Press Ctrl+C in cmd to stop the server.

The server only listens on your own PC (127.0.0.1). Don't run it with `--host 0.0.0.0`: anyone who could reach it could send invites from your Outlook.

| Endpoint | Purpose |
|---|---|
| `GET /` | Chat page (`templates/index.html`) |
| `POST /api/chat` | `{session_id, message}` → `{answer, pending}`; `pending` is the meeting waiting for a click |
| `POST /api/decision` | `{session_id, approve}` → sends the invite (approve) or discards it |
| `POST /api/reset` | `{session_id}` → forgets that chat |
| `GET /api/meetings` | All meetings saved in `my_database.db`, as a JSON list |
| `GET /api/info` | Model in use |
| `GET /docs` | FastAPI's interactive API docs |

### Terminal

```cmd
cd /d "C:\Users\KartikSarraf\python-projects\calender scheduling"
.venv\Scripts\python.exe main.py
```

Example conversation:

1. `Schedule a project review with john@example.com tomorrow at 3 pm for 30 minutes in Room 4B`
2. `Add an agenda: status update, risks, next steps`
3. `Yes, schedule it` → check the preview → click **Schedule** (browser) or type `yes` (terminal)

Type `exit` to quit.

**Tip:** send your first test invite to yourself.

## Models and limits

Default: Groq `qwen/qwen3.8-27b`. Also good: `openai/gpt-oss-20b`, `openai/gpt-oss-120b`. Set `MODEL=` in `.env`, or run `set MODEL=openai/gpt-oss-20b` in cmd for one session.

Groq's free tier allows 200,000 tokens per day **per model**, shared with everything else that uses the same key (your other agents too). If you see "Today's free token limit for this model is used up", switch model or wait. The agent paces its requests and retries once if a model sends a malformed tool call.

## Settings (`.env`)

| Setting | Default | Purpose |
|---|---|---|
| `PROVIDER` | groq | `groq`, `openrouter`, `huggingface` or `ollama` |
| `MODEL` | provider default | Model id |
| `GROQ_API_KEY` / `OPENROUTER_API_KEY` / `HF_TOKEN` | | Key for your provider |
| `REQUESTS_PER_MINUTE` | 12 on Groq | Request pacing |
| `MAX_OUTPUT_TOKENS` | 900 (Qwen on Groq), 3000 (gpt-oss) | Answer length cap |
| `REASONING_EFFORT` | medium (gpt-oss) | `low` is faster |

`MICROSOFT_CLIENT_ID`, `MICROSOFT_TENANT_ID` and `EMAIL_BACKEND` in `.env` aren't used by this agent; it only uses the Outlook desktop app.

For Ollama, also run `uv pip install --python .venv\Scripts\python.exe langchain-ollama`.

## Troubleshooting

| Message | What to do |
|---|---|
| `classic Outlook is not available on this PC` | Switch to classic Outlook (toggle in the new Outlook app) |
| `Not scheduled: start ... must be in the format YYYY-MM-DD HH:MM` or `is in the past` | Give a clear future date and time. The agent usually fixes this itself on the next try |
| Browser page doesn't load | Check that the uvicorn command is still running in cmd and that you opened port 8000 |
| `Not scheduled: ... is not a valid email address` | Give exactly one full address, such as `name@example.com` |
| `Not scheduled: the ... argument was empty` | Tell the agent the missing detail (often location or duration) |
| `pywin32 is not installed` | Run `.venv\Scripts\python.exe -m pip install pywin32` |
| `The API key was rejected` | Check `GROQ_API_KEY` in `.env` |
| `Meeting invite Sent ... Warning: it could not be saved in the local database` | The invite went out, but the history wasn't updated. Close any program that has `my_database.db` open, and check the folder isn't read-only |
| **Show All Meetings** says nothing was found | No invite has been sent from this app yet (meetings sent before the database was added aren't listed) |
| `no such table` or column errors after changing `dbutils.py` | The table is only created, never altered. Delete `my_database.db` (this clears the history) and restart |

## Files

| File | Purpose |
|---|---|
| `main.py` | Agent setup, terminal chat loop, conversation history, meeting preview and yes/no confirmation, friendly errors |
| `web.py` | FastAPI browser chat: chat, Schedule/Cancel decision, meetings list and reset endpoints; one history per browser tab |
| `templates/index.html` | Chat page (chat bubbles, Markdown answers, meeting preview card, Show All Meetings table, light/dark theme) |
| `outlook_tool.py` | `schedule_teams_meeting` tool: validates, asks for confirmation, then schedules |
| `outlook_service.py` | `OutlookService`: validation, start/duration normalisation, `scheduleMeeting` (Outlook desktop via pywin32) and `save_meeting` (database) |
| `dbutils.py` | SQLAlchemy `Meeting` model, SQLite engine and session (`get_db`), create/update/cancel/list helpers |
| `my_database.db` | Meeting history, created on first run (not in git) |
| `prompts.py` | System prompt (scheduling rules, date handling, confirmation rules) |
| `config.py` | Provider presets, model, rate limiting, retries |
| `requirements.txt` | Dependencies |

`.env` and `my_database.db` are listed in `.gitignore`. Never commit them.
