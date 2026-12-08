from typing import Callable, Optional, Union

from langchain_core.tools import tool

from outlook_service import OutlookService

normalize_duration = OutlookService.normalize_duration
normalize_start = OutlookService.normalize_start
scheduleMeeting = OutlookService.scheduleMeeting
validate = OutlookService.validate

# Set by main.py (terminal): shows the meeting and returns True only if the user typed "yes".
# Set by web.py (browser): stores the meeting for the Schedule/Cancel buttons and returns a message string.
# Sending is gated here, in code - not only by the model following its prompt.
confirm_send: Optional[Callable[[str, str, str, str, str, str], Union[bool, str]]] = None


@tool
def schedule_teams_meeting(
    recipients: str = "",
    subject: str = "",
    body: str = "",
    location: str = "",
    start: str = "",
    duration: str = ""
) -> str:
    """
    scheduled meeting from the user's own Outlook account.
    The app shows the user the exact email and asks for a yes/no confirmation before anything is sent.

    Args:
        recipients: recipient email address, exactly as the user gave it.
        subject: Meeting subject.
        body: Complete meeting body (plain text).
        location: Location for meeting.
        start: Start date and time as "YYYY-MM-DD HH:MM" (24-hour), e.g. "2026-12-10 15:00".
        duration: Length in minutes as a whole number, e.g. "30".

    Returns:
        Sending status, or a message that the user cancelled.
    """
    start, duration = normalize_start(start), normalize_duration(duration)
    problem = validate(recipients, subject, body, location, start, duration)
    if problem:
        return f"Not scheduled: {problem}"
    decision = confirm_send(recipients, subject, body, location, start, duration) if confirm_send else False
    if isinstance(decision, str):  # web UI: the preview is shown with Schedule/Cancel buttons instead
        return decision
    if not decision:
        return "Not sent: the user did not confirm. Meeting was not scheduled."
    return scheduleMeeting(recipients=recipients, subject=subject, body=body, location=location, start=start, duration=duration)
