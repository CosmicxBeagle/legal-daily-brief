"""Send the daily brief via Outlook (win32com — no Graph API or SMTP needed)."""

from datetime import date, datetime
from pathlib import Path
from loguru import logger


def send(html_path: Path, to_email: str, report_date: date, firm_name: str = "") -> bool:
    """
    Email the brief HTML to `to_email` using the locally installed Outlook.
    Returns True on success, False on failure.
    """
    try:
        import win32com.client
    except ImportError:
        logger.error("pywin32 not installed — cannot send email. Run: pip install pywin32")
        return False

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail    = outlook.CreateItem(0)   # 0 = olMailItem
        mail.To = to_email
        mail.Subject = f"Daily Work Brief — {report_date.strftime('%A, %B %d, %Y')}"
        mail.HTMLBody = f"""
        <p style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;">
          Good morning — your daily work brief for
          <b>{report_date.strftime('%A, %B %d, %Y')}</b> is attached.
        </p>
        <p style="font-family:Segoe UI,Arial,sans-serif;font-size:11px;color:#888;margin-top:16px;">
          Generated automatically at {datetime.now().strftime('%I:%M %p')}
          {(' &nbsp;·&nbsp; ' + firm_name) if firm_name else ''}.
        </p>
        """
        mail.Attachments.Add(str(html_path.resolve()))
        mail.Send()
        logger.info(f"Brief emailed to {to_email} via Outlook.")
        return True
    except Exception as e:
        logger.error(f"Email failed: {e}")
        return False
