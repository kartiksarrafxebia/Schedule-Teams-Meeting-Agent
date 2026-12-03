from datetime import datetime

from langchain.agents import create_agent
from langchain.agents.middleware import dynamic_prompt
from rich.console import Console
from rich.markdown import Markdown
from rich.panel import Panel
from rich.prompt import Prompt
from rich.table import Table
from rich.text import Text

import outlook_tool
from config import describe, get_llm
from outlook_tool import schedule_teams_meeting
from prompts import SYSTEM_PROMPT

console = Console()
MAX_HISTORY = 20  # messages kept between turns, so "yes" or "make it shorter" refers to the last draft
status = None     # the "Working..." spinner, paused while asking for confirmation
# The browser chat UI (FastAPI) is in web.py and reuses the functions below.


@dynamic_prompt
def with_current_time(request):
    """System prompt plus the current local time, so "tomorrow" or "next Monday" resolve correctly."""
    now = datetime.now().astimezone()
    return (f"{SYSTEM_PROMPT}\n\nCurrent local date and time: {now:%A %Y-%m-%d %H:%M} ({now.tzname()}). "
            "Pass start to the tool as YYYY-MM-DD HH:MM in this local time, and duration in minutes.")


def create_schedule_teams_meeting_agent():

    llm = get_llm()

    tools = [
        schedule_teams_meeting
    ]

    agent = create_agent(
        model=llm,
        tools=tools,
        middleware=[with_current_time],
    )

    return agent


def ask_schedule_meeting(agent, history, question):
    """Send the question with the conversation so far; returns (answer, updated history)."""

    messages = history + [("user", question)]
    for attempt in (1, 2):
        try:
            response = agent.invoke({"messages": messages})
            return response["messages"][-1].content, response["messages"][-MAX_HISTORY:]
        except Exception as e:
            # Free models sometimes send a malformed tool call, which Groq rejects outright: try once more.
            if attempt == 1 and "tool call validation failed" in str(e):
                continue
            raise


def confirm_in_terminal(recipients, subject, body, location, start, duration):
    """Show the exact email and send only on an explicit 'yes'."""

    if status:
        status.stop()
    preview = Table.grid(padding=(0, 2))
    preview.add_column(style="bold")
    preview.add_column()
    preview.add_row("To", recipients)
    preview.add_row("Subject", subject)
    preview.add_row("Body", body)
    preview.add_row("Location", location)
    preview.add_row("Start", start)
    preview.add_row("Duration", duration)
    console.print(Panel(preview, title="[bold yellow]Meeting preview[/]", title_align="left",
                        border_style="yellow", padding=(0, 1)))
    try:
        answer = Prompt.ask("[bold yellow]Schedule this meeting?[/] (yes/no)", default="no")
    except (EOFError, KeyboardInterrupt):
        answer = "no"
    approved = answer.strip().lower() in ("yes", "y")
    console.print("[green]Sending...[/]" if approved else "[red]Meeting not scheduled.[/]")
    if status:
        status.start()
    return approved


def friendly_error(e: Exception) -> str:
    msg = str(e)
    if "tokens per day" in msg or "(TPD)" in msg:
        return ("Today's free token limit for this model is used up.\n"
                "Switch model for this window:  set MODEL=openai/gpt-oss-20b")
    if "429" in msg or "rate limit" in msg.lower():
        return "Too many requests this minute. Wait a few seconds and ask again."
    if "401" in msg or "invalid api key" in msg.lower():
        return "The API key was rejected. Check GROQ_API_KEY in .env."
    return msg[:300]


def main():
    global status

    agent = create_schedule_teams_meeting_agent()
    outlook_tool.confirm_send = confirm_in_terminal
    history = []

    console.print(Panel(
        Text.assemble(("SEND TEAMS MEETING AGENT\n", "bold cyan"),
                      (f"Model: {describe()}\n", "dim"),
                      ("Try: Schedule a meeting to someone@example.com about tomorrow's meeting\n", "dim"),
                      ("Nothing is sent until you type yes at the preview  ·  Type exit to quit", "dim")),
        border_style="cyan", expand=False, padding=(1, 4)))

    while True:

        try:
            question = Prompt.ask("\n[bold green]You[/]").strip().lstrip("﻿")  # PowerShell pipes may add a BOM
        except (EOFError, KeyboardInterrupt):  # Ctrl+C / Ctrl+Z or end of piped input
            console.print("\n[cyan]Goodbye![/]")
            break

        if question.lower() in ["exit", "quit"]:
            console.print("[cyan]Goodbye![/]")
            break

        if not question:
            continue

        try:
            with console.status("[cyan]Working...[/]", spinner="dots") as status:
                answer, history = ask_schedule_meeting(agent, history, question)
            status = None
            console.print(Panel(Markdown(answer.strip()), title="[bold cyan]Outlook Email Agent[/]",
                                title_align="left", border_style="cyan", padding=(0, 1)))

        except Exception as e:
            status = None
            console.print(Panel(friendly_error(e), title="[bold red]Error[/]", title_align="left",
                                border_style="red", padding=(0, 1)))


if __name__ == "__main__":
    main()
