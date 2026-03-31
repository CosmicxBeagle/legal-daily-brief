"""Render the daily brief as a self-contained interactive HTML file."""

import json
import dataclasses
from datetime import date, datetime
from pathlib import Path
from jinja2 import Environment, FileSystemLoader
from loguru import logger
from report.builder import Brief

TEMPLATE_DIR = Path(__file__).parent / "templates"


def _json_default(obj):
    if isinstance(obj, (datetime, date)):
        return obj.isoformat()
    raise TypeError(f"Not serializable: {type(obj)}")


def _brief_to_json(brief: Brief) -> str:
    """Flatten all events from Brief buckets into one JSON array."""
    from outlook_calendar.reader import CalendarEvent
    seen: set[int] = set()
    all_events: list[CalendarEvent] = []

    def add(events):
        for ev in events:
            if id(ev) not in seen:
                seen.add(id(ev))
                all_events.append(ev)

    add(brief.overdue)
    add(brief.due_today)
    add(brief.due_soon)
    for g in brief.due_30:
        add(g.events)
    add(brief.other_today)
    add(brief.other_soon)
    for g in brief.other_30:
        add(g.events)

    return json.dumps(
        [dataclasses.asdict(ev) for ev in all_events],
        default=_json_default,
    )


def render(
    brief: Brief,
    save_dir: Path,
    firm_name: str = "",
    your_name: str = "",
    lookahead_days: int = 30,
    todo_data: list = None,
    graph_token: str = "",
) -> Path:
    """Render brief → interactive HTML. Returns saved path."""
    save_dir.mkdir(parents=True, exist_ok=True)
    out_path = save_dir / f"{brief.report_date.isoformat()}.html"

    env      = Environment(loader=FileSystemLoader(str(TEMPLATE_DIR)), autoescape=False)
    template = env.get_template("brief.html")

    html = template.render(
        brief          = brief,
        brief_json     = _brief_to_json(brief),
        todo_json      = json.dumps(todo_data or [], default=_json_default),
        graph_token    = graph_token or "",
        firm_name      = firm_name,
        your_name      = your_name,
        generated_at   = datetime.now().strftime("%I:%M %p"),
        lookahead_days = lookahead_days,
    )

    out_path.write_text(html, encoding="utf-8")
    logger.info(f"Brief saved → {out_path}")
    return out_path
