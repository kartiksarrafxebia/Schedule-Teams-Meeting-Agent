from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[A-Za-z]{2,}$")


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
    if not start.strip():
            return "The start time is empty."
    if not duration:
            return "The duration is empty."
    return None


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
        start_datetime = datetime.strptime(
            start, "%Y-%m-%d %H:%M"
        )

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
