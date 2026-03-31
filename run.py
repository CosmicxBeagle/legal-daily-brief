"""
Legal Daily Brief
─────────────────
Reads your Outlook calendar and generates a 30-day ahead work brief.

Usage:
  python run.py               → generate HTML and email it
  python run.py --preview     → generate HTML and open in browser (no email)
  python run.py --no-email    → generate HTML only, skip email
  python run.py --date 2026-04-01  → generate brief for a specific date
"""

import os
import sys
import argparse
import subprocess
from datetime import date
from pathlib import Path
from loguru import logger

logger.remove()
logger.add(sys.stdout, format="<green>{time:HH:mm:ss}</green> {level} {message}", level="INFO")
logger.add(
    Path(__file__).parent / "data" / "brief.log",
    rotation="1 week", retention="4 weeks",
    format="{time} {level} {message}", level="DEBUG",
    encoding="utf-8",
)


def main():
    parser = argparse.ArgumentParser(description="Legal Daily Brief Generator")
    parser.add_argument("--preview",  action="store_true", help="Open HTML in browser after generating")
    parser.add_argument("--no-email", action="store_true", help="Generate HTML but skip email")
    parser.add_argument("--date",     type=str, default=None, help="Date to generate for (YYYY-MM-DD)")
    args = parser.parse_args()

    # ── Config ─────────────────────────────────────────────────────────────
    from config import cfg
    missing = cfg.validate()
    if missing:
        print(f"\n❌  Missing required settings in .env: {', '.join(missing)}")
        print(f"    Copy .env.example → .env and fill in the values.\n")
        sys.exit(1)

    # ── Outlook Calendar (win32com — no Azure needed) ───────────────────────
    logger.info(f"Reading Outlook calendar — next {cfg.lookahead_days} days...")
    try:
        from outlook_calendar.reader import fetch_events
        deadlines, others = fetch_events(
            lookahead_days  = cfg.lookahead_days,
            deadline_prefix = cfg.deadline_prefix,
            calendar_name   = cfg.outlook_calendar_name,
        )
    except SystemExit:
        raise
    except Exception as e:
        logger.error(f"Calendar read failed: {e}")
        sys.exit(1)

    # ── Microsoft To-Do (optional — requires Azure app registration) ────────
    todo_data:    list = []
    graph_token:  str  = ""
    try:
        if cfg.azure_client_id and cfg.azure_tenant_id:
            logger.info("Fetching Microsoft To-Do tasks...")
            from auth.graph_auth import get_token
            graph_token = get_token()
            from todo_reader import fetch_tasks
            todo_data = fetch_tasks(graph_token, cfg.lookahead_days)
        else:
            logger.info(
                "To-Do sync skipped — Azure not configured. "
                "(Set AZURE_CLIENT_ID + AZURE_TENANT_ID in .env to enable.)"
            )
    except Exception as e:
        logger.info(f"To-Do sync skipped: {e}")

    # ── Build report object ─────────────────────────────────────────────────
    from report.builder import build
    report_date = date.today()
    if args.date:
        try:
            report_date = date.fromisoformat(args.date)
        except ValueError:
            logger.error(f"Invalid date: {args.date} — use YYYY-MM-DD.")
            sys.exit(1)

    brief = build(deadlines, others, report_date)
    logger.info(
        f"Brief for {brief.report_date_str}: "
        f"{len(brief.overdue)} overdue, "
        f"{len(brief.due_today)} today, "
        f"{len(brief.due_soon)} in 1-4 days, "
        f"{sum(len(g.events) for g in brief.due_30)} in 5-30 days"
    )

    # ── Render HTML ─────────────────────────────────────────────────────────
    logger.info("Generating brief...")
    cfg.report_save_path.mkdir(parents=True, exist_ok=True)
    from report.pdf import render
    html_path = render(
        brief         = brief,
        save_dir      = cfg.report_save_path,
        firm_name     = cfg.firm_name,
        your_name     = cfg.your_name,
        lookahead_days= cfg.lookahead_days,
        todo_data     = todo_data,
        graph_token   = graph_token,
    )

    # ── Email ──────────────────────────────────────────────────────────────
    if not args.no_email:
        logger.info(f"Emailing brief to {cfg.your_email}...")
        try:
            from report.emailer import send
            send(html_path, cfg.your_email, report_date, cfg.firm_name)
        except Exception as e:
            logger.warning(f"Email failed (brief was still saved): {e}")
    else:
        logger.info("Skipping email (--no-email).")

    # ── Preview ────────────────────────────────────────────────────────────
    if args.preview:
        logger.info("Opening brief in browser...")
        if sys.platform == "darwin":
            subprocess.run(["open", str(html_path)])
        elif sys.platform == "win32":
            os.startfile(str(html_path))
        else:
            subprocess.run(["xdg-open", str(html_path)])

    logger.info(f"Done ✓  →  {html_path}")


if __name__ == "__main__":
    main()
