from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[A-Za-z]{2,}$")
START_FORMAT = "%Y-%m-%d %H:%M"


def validate(recipients: str, subject: str, body: str, location: str, start: str, duration: str) -> str | None:
    """Return an error message, or None when the meeting can be schedule."""
    missing = [name for name, value in (("recipient", recipients), ("subject", subject), ("body", body), ("location", location), ("start", start), ("duration", duration))
               if not value]
    if missing:
        return (f"the {', '.join(missing)} argument was empty. Call schedule_teams_meeting again with "
                "recipients, subject, start, duration, location and body all filled in from the latest draft.")

    if not EMAIL_RE.match(recipients.strip()):
        return f"'{recipients}' is not a valid email address."
    if not subject.strip():
        return "The subject is empty."
    if not body.strip():
        return "The body is empty."
    if not location.strip():
            return "The location is empty."
    try:
        when = datetime.strptime(start.strip(), START_FORMAT)
    except ValueError:
        return f"start '{start}' must be in the format YYYY-MM-DD HH:MM (24-hour), e.g. 2026-12-10 15:00."
    if when < datetime.now():
        return f"start '{start}' is in the past."
    if not duration.isdigit() or not 1 <= int(duration) <= 24 * 60:
        return f"duration '{duration}' must be a whole number of minutes, e.g. 30."
    return None


def normalize_start(start: str) -> str:
    """Accept common variants the model sends ("2026-12-10T15:00", "2026-12-10 15:00:00")."""
    text = (start or "").strip().replace("T", " ")
    for fmt in (START_FORMAT, "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).strftime(START_FORMAT)
        except ValueError:
            pass
    return text


def normalize_duration(duration: str) -> str:
    """'30', '30 min', '30 minutes' -> '30'; '1 hour', '1.5 hours' -> '60', '90'. Anything else is left as is."""
    text = str(duration or "").strip().lower()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(m|min|mins|minute|minutes|h|hr|hrs|hour|hours)?", text)
    if not m:
        return text
    value = float(m.group(1)) * (60 if (m.group(2) or "").startswith("h") else 1)
    return str(int(round(value)))


def scheduleMeeting(recipients: str, subject: str, body: str, location: str, start: str, duration: str) -> str:
    """Send through the classic Outlook desktop app (COM automation) with the account already signed in there."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return "Error: pywin32 is not installed. Run: .venv\\Scripts\\python.exe -m pip install pywin32"
    pythoncom.CoInitialize()
    try:
        # Convert input into Python datetime
        start_datetime = datetime.strptime(start.strip(), START_FORMAT)

        outlook = win32com.client.Dispatch("Outlook.Application")  # starts Outlook in the background if needed
        meeting = outlook.CreateItem(1)  # 1 = olMeeting
        meeting.MeetingStatus = 1
        meeting.Start = start_datetime   # Format: YYYY-MM-DD HH:MM
        meeting.Duration = int(duration)
        meeting.Subject = subject.strip()
        meeting.Body = body
        meeting.Location = location

        # Add each recipient individually
        required_attendee = meeting.Recipients.Add(recipients)
        # Optional: Set attendee type (1 = Required, 2 = Optional, 3 = Resource)
        required_attendee.Type = 1 

        meeting.Recipients.ResolveAll()
        meeting.Save()
        meeting.Send()  # goes to the Outbox; Outlook delivers it and keeps a copy in Sent Items
        return f"Meeting invite Sent to {recipients} (sent from your Outlook desktop app)."
    except Exception as e:  # pywintypes.com_error and friends
        text = str(e)
        if "Invalid class string" in text or "-2147221005" in text:
            return ("Error: classic Outlook is not available on this PC. The new Outlook app cannot be automated; "
                    "use classic Outlook")
        return f"Error: Outlook could not send meeting ({text[:200]})."
    finally:
        pythoncom.CoUninitialize()
