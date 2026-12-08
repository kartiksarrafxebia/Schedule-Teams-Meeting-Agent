"""Browser chat UI for the meeting scheduling agent (FastAPI).

Run:  .venv\\Scripts\\python.exe -m uvicorn web:app --port 8000
Open: http://127.0.0.1:8000

Same agent and tool as the terminal app (main.py). Instead of typing "yes" in the terminal, the
meeting preview appears in the chat with Schedule / Cancel buttons. The invite is sent only when you
click Schedule: the tool itself never sends from the web UI, it just stores the meeting for the buttons.
"""

from __future__ import annotations

import threading
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request, Depends
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates
from langchain_core.messages import AIMessage, HumanMessage
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session

import outlook_tool
from config import describe
from main import MAX_HISTORY, ask_schedule_meeting, create_schedule_teams_meeting_agent, friendly_error
from outlook_service import OutlookService
from dbutils import get_db, Meeting


scheduleMeeting = OutlookService.scheduleMeeting
validate = OutlookService.validate

ROOT = Path(__file__).resolve().parent
FIELDS = ("recipients", "subject", "body", "location", "start", "duration")
WAITING = ("Waiting for the user: the meeting preview is now shown in the chat with Schedule and Cancel "
           "buttons. Nothing has been sent yet. Tell the user to review it and click Schedule to send the "
           "invite, or tell you what to change.")

app = FastAPI(title="Meeting Scheduling Agent")
templates = Jinja2Templates(directory=ROOT / "templates")  # absolute path: works from any folder
agent = create_schedule_teams_meeting_agent()
sessions: dict[str, dict] = {}   # browser tab id -> {"history": [...], "pending": meeting or None}
lock = threading.Lock()          # one agent call at a time (local, single-user app)
current: dict | None = None      # session whose agent call is running (read by the confirm hook)


def hold_for_buttons(recipients, subject, body, location, start, duration):
    """confirm_send hook for the web UI: remember the meeting; the user decides with the buttons."""
    if current is None:
        return False
    current["pending"] = dict(zip(FIELDS, (recipients, subject, body, location, start, duration)))
    return WAITING


outlook_tool.confirm_send = hold_for_buttons


def session(session_id: str) -> dict:
    return sessions.setdefault(session_id, {"history": [], "pending": None})


class ChatIn(BaseModel):
    session_id: str = Field(min_length=1, max_length=100)
    message: str = Field(min_length=1, max_length=4000)


class DecisionIn(BaseModel):
    session_id: str = Field(min_length=1, max_length=100)
    approve: bool


@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    """Render the chat page (templates/index.html)."""
    return templates.TemplateResponse(request, "index.html")


@app.get("/api/info")
def info():
    return {"model": describe()}

@app.get("/api/meetings")
def getAllMeetings(db: Session = Depends(get_db)):
    return Meeting.getAllMeetings(session=db)

@app.post("/api/chat")
def chat(req: ChatIn):
    global current
    s = session(req.session_id)
    with lock:
        current, s["pending"] = s, None   # a new message replaces any meeting still waiting for a click
        try:
            answer, s["history"] = ask_schedule_meeting(agent, s["history"], req.message.strip())
        except Exception as e:
            return {"error": friendly_error(e), "pending": None}
        finally:
            current = None
    return {"answer": answer, "pending": s["pending"]}


@app.post("/api/decision")
def decision(req: DecisionIn):
    s = session(req.session_id)
    meeting = s["pending"]
    if not meeting:
        raise HTTPException(409, "There is no meeting waiting for confirmation.")
    s["pending"] = None
    if req.approve:
        problem = validate(**meeting)
        result = f"Not scheduled: {problem}" if problem else scheduleMeeting(**meeting)
        note = "[Clicked Schedule]"
    else:
        result, note = "Meeting was not scheduled (cancelled by the user).", "[Clicked Cancel]"
    # Tell the agent what happened, so "move it to 4 pm" or "send it again" makes sense next turn.
    s["history"] = (s["history"] + [HumanMessage(note), AIMessage(result)])[-MAX_HISTORY:]
    return {"result": result, "ok": req.approve and not result.startswith(("Error", "Not"))}


class ResetIn(BaseModel):
    session_id: str = Field(min_length=1, max_length=100)


@app.post("/api/reset")
def reset(req: ResetIn):
    sessions.pop(req.session_id, None)
    return {"ok": True}
