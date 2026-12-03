# Calendar Scheduling AI Agent

A LangChain agent that schedules meetings from your own Outlook calendar using plain-language requests, such as *"Schedule a project review with john@example.com tomorrow at 3 pm for 30 minutes in Room 4B"*. The model works out the details and drafts the invite. You review the preview, and nothing is sent until you type **yes**.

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
```

| Part | Technology |
|---|---|
| Agent | LangChain 1.x `create_agent` (LangGraph underneath), keeps the last 20 messages so follow-ups like "make it 45 minutes" or "yes" refer to the latest draft |
| LLM | Groq (default), OpenRouter, Hugging Face or Ollama, all OpenAI-compatible |
| Calendar | Classic Outlook desktop app already signed in on this PC: no app registration, sign-in code or admin consent |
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
- **Create only.** Updating or cancelling meetings isn't supported yet. Do that in Outlook.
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

Then open http://127.0.0.1:8000. The meeting preview appears in the chat as a card with **Schedule** and **Cancel** buttons. The invite is sent only when you click **Schedule**. Click **New chat** to start over, and press Ctrl+C in cmd to stop the server.

The server only listens on your own PC (127.0.0.1). Don't run it with `--host 0.0.0.0`: anyone who could reach it could send invites from your Outlook.

| Endpoint | Purpose |
|---|---|
| `GET /` | Chat page (`templates/index.html`) |
| `POST /api/chat` | `{session_id, message}` → `{answer, pending}`; `pending` is the meeting waiting for a click |
| `POST /api/decision` | `{session_id, approve}` → sends the invite (approve) or discards it |
| `POST /api/reset` | `{session_id}` → forgets that chat |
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

## Files

| File | Purpose |
|---|---|
| `main.py` | Agent setup, terminal chat loop, conversation history, meeting preview and yes/no confirmation, friendly errors |
| `web.py` | FastAPI browser chat: chat, Schedule/Cancel decision and reset endpoints; one history per browser tab |
| `templates/index.html` | Chat page (chat bubbles, Markdown answers, meeting preview card, light/dark theme) |
| `outlook_tool.py` | `schedule_teams_meeting` tool: validates, asks for confirmation, then schedules |
| `outlook_service.py` | Validation, start/duration normalisation, and `scheduleMeeting` (Outlook desktop via pywin32) |
| `prompts.py` | System prompt (scheduling rules, date handling, confirmation rules) |
| `config.py` | Provider presets, model, rate limiting, retries |
| `requirements.txt` | Dependencies |

`.env` is listed in `.gitignore`. Never commit it.
