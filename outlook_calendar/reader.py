"""
Outlook Calendar Reader — win32com (no Azure required)
Reads the locally installed Outlook. Splits events into:
  - deadlines  →  subject starts with DD:
  - other      →  everything else
"""

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Optional
from loguru import logger


@dataclass
class CalendarEvent:
    subject:          str
    start:            date
    start_dt:         Optional[datetime]
    end_dt:           Optional[datetime]
    is_all_day:       bool
    location:         str
    days_until:       int           # negative = overdue, 0 = today, positive = future
    duration_minutes: int  = 0
    is_cancelled:     bool = False
    organizer:        str  = ""
    is_recurring:     bool = False
    attendees:        list = field(default_factory=list)   # list of display name strings
    teams_link:       str  = ""

    # Populated only for DD: events
    is_deadline:  bool = False
    client_name:  str  = ""
    task_label:   str  = ""


_TEAMS_RE = re.compile(
    r'https://teams\.microsoft\.com/l/meetup-join/[^\s<>"&]+',
    re.IGNORECASE,
)


def _parse_deadline_subject(subject: str, prefix: str) -> tuple[str, str]:
    text = subject[len(prefix):].strip()
    for sep in [" \u2014 ", " \u2013 ", " - "]:
        if sep in text:
            parts = text.split(sep, 1)
            return parts[0].strip(), parts[1].strip()
    return "", text


def _to_dt(com_time) -> Optional[datetime]:
    """Convert a pywintypes.datetime → plain Python datetime."""
    try:
        return datetime(
            com_time.year, com_time.month, com_time.day,
            com_time.hour, com_time.minute, com_time.second,
        )
    except Exception:
        return None


def fetch_events(
    lookahead_days: int = 30,
    deadline_prefix: str = "DD:",
    calendar_name: str = "",
    **_kwargs,
) -> tuple[list[CalendarEvent], list[CalendarEvent]]:
    """
    Read Outlook calendar events: yesterday → today + lookahead_days.
    Returns (deadlines, others).
    """
    try:
        import win32com.client
    except ImportError:
        raise SystemExit(
            "pywin32 is not installed.\nRun:  pip install pywin32"
        )

    try:
        outlook   = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
    except Exception as e:
        raise SystemExit(
            f"Could not connect to Outlook: {e}\n"
            "Make sure Outlook is installed and you are signed in."
        )

    # Locate calendar folder
    folder = None
    if calendar_name:
        try:
            default_cal = namespace.GetDefaultFolder(9)
            for f in default_cal.Folders:
                if f.Name.lower() == calendar_name.lower():
                    folder = f
                    break
            if folder is None:
                logger.warning(f"Calendar '{calendar_name}' not found — using default.")
        except Exception:
            pass
    if folder is None:
        folder = namespace.GetDefaultFolder(9)  # 9 = olFolderCalendar

    today     = date.today()
    win_start = today - timedelta(days=1)
    win_end   = today + timedelta(days=lookahead_days)
    fmt       = "%m/%d/%Y"
    restriction = (
        f"[Start] >= '{win_start.strftime(fmt)}' "
        f"AND [Start] <= '{win_end.strftime(fmt)}'"
    )

    items = folder.Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")
    filtered = items.Restrict(restriction)

    deadlines: list[CalendarEvent] = []
    others:    list[CalendarEvent] = []
    prefix_lower = deadline_prefix.lower()
    count = 0

    for item in filtered:
        try:
            subject  = (item.Subject or "").strip()
            start_dt = _to_dt(item.Start)
            end_dt   = _to_dt(item.End)
            if start_dt is None:
                continue

            ev_date    = start_dt.date()
            days_until = (ev_date - today).days
            is_all_day = (
                start_dt.hour == 0 and start_dt.minute == 0
                and start_dt.second == 0
                and end_dt is not None
                and end_dt.hour == 0 and end_dt.minute == 0
            )

            duration_minutes = 0
            if start_dt and end_dt:
                duration_minutes = max(0, int((end_dt - start_dt).total_seconds() / 60))

            is_cancelled = False
            try:
                is_cancelled = item.MeetingStatus in (5, 7)
            except Exception:
                is_cancelled = subject.lower().startswith("canceled event:")

            organizer = ""
            try:
                organizer = item.Organizer or ""
            except Exception:
                pass

            is_recurring = False
            try:
                is_recurring = bool(item.IsRecurring)
            except Exception:
                pass

            # Attendees (Required + Optional, semicolon-separated)
            attendees: list[str] = []
            try:
                req = (item.RequiredAttendees or "").strip()
                opt = (item.OptionalAttendees or "").strip()
                combined = "; ".join(filter(None, [req, opt]))
                attendees = [a.strip() for a in combined.split(";") if a.strip()][:30]
            except Exception:
                pass

            # Teams join link (parse from plain-text body)
            teams_link = ""
            try:
                body  = item.Body or ""
                match = _TEAMS_RE.search(body)
                if match:
                    teams_link = match.group(0).rstrip(".,;)")
            except Exception:
                pass

            event = CalendarEvent(
                subject          = subject,
                start            = ev_date,
                start_dt         = start_dt,
                end_dt           = end_dt,
                is_all_day       = is_all_day,
                location         = getattr(item, "Location", "") or "",
                days_until       = days_until,
                duration_minutes = duration_minutes,
                is_cancelled     = is_cancelled,
                organizer        = organizer,
                is_recurring     = is_recurring,
                attendees        = attendees,
                teams_link       = teams_link,
            )

            if subject.lower().startswith(prefix_lower):
                client_name, task_label = _parse_deadline_subject(subject, deadline_prefix)
                event.is_deadline = True
                event.client_name = client_name
                event.task_label  = task_label or subject
                deadlines.append(event)
            else:
                others.append(event)

            count += 1
        except Exception as e:
            logger.debug(f"Skipped item: {e}")
            continue

    logger.info(f"Read {count} events from Outlook.")
    logger.info(f"  → {len(deadlines)} deadlines (DD:), {len(others)} other events.")

    deadlines.sort(key=lambda e: e.start)
    others.sort(key=lambda e: e.start)
    return deadlines, others
