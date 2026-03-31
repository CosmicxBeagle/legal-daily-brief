"""
Microsoft To-Do task reader via Graph API.

REQUIRES Azure app registration with Tasks.ReadWrite scope.
If not configured, run.py silently skips this and To-Do section
stays hidden in the brief.

Setup (one-time, ~5 min):
  1. portal.azure.com → App registrations → New registration → "Legal Daily Brief"
  2. Authentication → Add platform → Mobile and desktop → check http://localhost
  3. API permissions → Microsoft Graph → Delegated → Tasks.ReadWrite
  4. Copy Application ID → AZURE_CLIENT_ID in .env
  5. Copy Directory (tenant) ID → AZURE_TENANT_ID in .env
"""

from datetime import date, timedelta
from loguru import logger


def fetch_tasks(token: str, lookahead_days: int = 30) -> list[dict]:
    """
    Fetch incomplete To-Do tasks with due dates in the next `lookahead_days` days.
    Returns a list of task dicts, sorted by days_until.
    """
    try:
        import httpx
    except ImportError:
        logger.warning("httpx not installed — To-Do fetch skipped. Run: pip install httpx")
        return []

    headers     = {"Authorization": f"Bearer {token}"}
    today       = date.today()
    window_end  = today + timedelta(days=lookahead_days)
    tasks: list[dict] = []

    try:
        with httpx.Client(timeout=20) as client:

            # 1. Get all task lists
            r = client.get("https://graph.microsoft.com/v1.0/me/todo/lists", headers=headers)
            if r.status_code != 200:
                logger.warning(f"To-Do: could not fetch lists ({r.status_code})")
                return []
            lists = r.json().get("value", [])

            # 2. For each list, get incomplete tasks
            for lst in lists:
                list_id   = lst["id"]
                list_name = lst.get("displayName", "Tasks")

                resp = client.get(
                    f"https://graph.microsoft.com/v1.0/me/todo/lists/{list_id}/tasks",
                    headers=headers,
                    params={
                        "$filter": "status ne 'completed'",
                        "$top":    "100",
                        "$select": "id,displayName,status,importance,dueDateDateTime,body",
                    },
                )
                if resp.status_code != 200:
                    logger.debug(f"Skipped list '{list_name}': {resp.status_code}")
                    continue

                for task in resp.json().get("value", []):
                    due_raw = task.get("dueDateDateTime")
                    if not due_raw:
                        continue  # no due date → skip

                    try:
                        due_date = date.fromisoformat(due_raw["dateTime"][:10])
                    except Exception:
                        continue

                    if due_date > window_end:
                        continue  # beyond 30-day window

                    days_until = (due_date - today).days
                    body_text  = ""
                    if task.get("body"):
                        body_text = task["body"].get("content", "") or ""
                        # Strip HTML tags for display
                        import re
                        body_text = re.sub(r"<[^>]+>", "", body_text).strip()[:200]

                    tasks.append({
                        "id":         task["id"],
                        "list_id":    list_id,
                        "list_name":  list_name,
                        "title":      task.get("displayName", "(no title)"),
                        "due_date":   due_date.isoformat(),
                        "days_until": days_until,
                        "status":     task.get("status", "notStarted"),
                        "importance": task.get("importance", "normal"),
                        "body":       body_text,
                    })

        tasks.sort(key=lambda t: t["days_until"])
        logger.info(f"Fetched {len(tasks)} To-Do tasks with upcoming due dates.")
        return tasks

    except Exception as e:
        logger.warning(f"To-Do fetch error: {e}")
        return []
