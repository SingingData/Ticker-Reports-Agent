import smtplib
import ssl
import os
import time
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.utils import make_msgid

from settings_loader import get_env_setting

SENDER_EMAIL = get_env_setting('GMAIL_ADDRESS')
RECEIVER_EMAIL = get_env_setting('NOTIFICATION_EMAIL')
PASSWORD = (get_env_setting('GMAIL_APP_PASSWORD') or '').replace(' ', '')
ALLOWED_EMAIL_RECIPIENTS = get_env_setting('ALLOWED_EMAIL_RECIPIENTS')
# Email is enabled by default; set DISABLE_EMAIL=1 explicitly to suppress delivery.
DISABLE_EMAIL = str(get_env_setting('DISABLE_EMAIL', '0')).strip().lower() in {
    '1', 'true', 'yes', 'on',
}
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 465
SMTP_TIMEOUT_SECONDS = 30
SMTP_MAX_ATTEMPTS = 3
SMTP_RETRY_DELAY_SECONDS = 2


def parse_recipients(value):
    return [item.strip() for item in (value or '').split(',') if item.strip()]


def send_email(file_paths):
    """Send an email with one or more files attached.

    Accepts either a single path or a list of paths.
    Automatically determines subject and body based on the first filename.
    """
    if isinstance(file_paths, str):
        file_paths = [file_paths]
    if not file_paths:
        return {'status': 'skipped', 'attachments': []}

    filenames = [os.path.basename(path) for path in file_paths]
    filename = filenames[0]

    if DISABLE_EMAIL:
        print(f"Email disabled; not sending {', '.join(filenames)}.")
        return {'status': 'disabled', 'attachments': filenames}

    if filename.startswith('Key-Metrics-') and filename.endswith('.xlsx'):
        subject = 'My Ticker Metrics'
        body = 'Attached is the latest Ticker Metrics report.'
    elif filename.startswith(('Ticker-Metrics-', 'Transposed-Ticker-Metrics-')) and filename.endswith('.xlsx'):
        subject = 'My Ticker Metrics'
        body = 'Attached is the latest Ticker Metrics report.'
    elif filename.startswith('Portfolio_'):
        subject = 'Portfolio Report'
        body = 'Attached is the latest Portfolio report.'
    elif filename == 'Key_Financial_Metrics.xlsx':
        subject = 'Financial Metrics Report'
        body = 'Attached is the latest Key Financial Metrics report.'
    elif filename.startswith('Ratings Change Report') and filename.endswith('.docx'):
        subject = 'Ratings Change Report'
        body = 'Attached is the latest ratings change report.'
    else:
        subject = 'Portfolio Analysis Report'
        body = f'Attached is the report: {filename}'

    recipients = parse_recipients(RECEIVER_EMAIL)
    allowed_recipients = parse_recipients(ALLOWED_EMAIL_RECIPIENTS)
    if not all([SENDER_EMAIL, PASSWORD]) or not recipients:
        raise ValueError('Missing email credentials or notification recipients.')
    if not allowed_recipients:
        raise ValueError('Email delivery is denied because no recipient allowlist is configured.')
    allowed_keys = {recipient.casefold() for recipient in allowed_recipients}
    if any(recipient.casefold() not in allowed_keys for recipient in recipients):
        raise PermissionError('Email delivery is denied because a recipient is not allowlisted.')

    message = MIMEMultipart()
    message['From'] = SENDER_EMAIL
    message['To'] = ', '.join(recipients)
    message['Subject'] = subject
    message['Message-ID'] = make_msgid()
    message.attach(MIMEText(body, 'plain'))

    for path in file_paths:
        fname = os.path.basename(path)
        with open(path, 'rb') as attachment:
            part = MIMEApplication(attachment.read(), Name=fname)
            part['Content-Disposition'] = f'attachment; filename="{fname}"'
            message.attach(part)

    context = ssl.create_default_context()
    last_error = None
    for attempt in range(1, SMTP_MAX_ATTEMPTS + 1):
        try:
            with smtplib.SMTP_SSL(
                SMTP_SERVER,
                SMTP_PORT,
                context=context,
                timeout=SMTP_TIMEOUT_SECONDS,
            ) as server:
                server.login(SENDER_EMAIL, PASSWORD)
                refused = server.sendmail(SENDER_EMAIL, recipients, message.as_string())

            if refused:
                raise RuntimeError(
                    f'SMTP refused recipient(s): {len(refused)}'
                )

            print(
                f"Email sent successfully: {', '.join(filenames)} "
                f"(recipient_count={len(recipients)})"
            )
            return {'status': 'sent', 'attachments': filenames}
        except RuntimeError:
            # A refused recipient is an explicit delivery failure, not a
            # transient connection failure. Retrying could duplicate mail to
            # recipients whose delivery was already accepted.
            raise
        except (OSError, smtplib.SMTPException) as exc:
            last_error = exc
            if attempt == SMTP_MAX_ATTEMPTS:
                break
            time.sleep(SMTP_RETRY_DELAY_SECONDS * attempt)

    raise RuntimeError(
        f'SMTP delivery failed after {SMTP_MAX_ATTEMPTS} attempts'
    ) from last_error
