from typing import Callable, Optional

from langchain_core.tools import tool

from outlook_service import scheduleMeeting, validate

# Set by main.py: shows the email and returns True only if the user typed "yes".
# Sending is gated here, in code - not only by the model following its prompt.
confirm_send: Optional[Callable[[str, str, str, str, str, str], bool]] = None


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
        start: Start time of the meeting.
        duration: Duration of the meeting.

    Returns:
        Sending status, or a message that the user cancelled.
    """
    problem = validate(recipients, subject, body, location, start, duration)
    if problem:
        return f"Not scheduled: {problem}"
    if confirm_send is None or not confirm_send(recipients, subject, body, location, start, duration):
        return "Not sent: the user did not confirm. Meeting was not scheduled."
    return scheduleMeeting(recipients=recipients, subject=subject, body=body, location=location, start=start, duration=duration)
