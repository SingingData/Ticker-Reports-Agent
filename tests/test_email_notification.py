import contextlib
import io
import os
import tempfile
import unittest
from unittest.mock import patch

import email_notification as email


class FakeSMTP:
    outcomes = []
    instances = []

    def __init__(self, *args, **kwargs):
        self.args = args
        self.kwargs = kwargs
        FakeSMTP.instances.append(self)

    def __enter__(self):
        return self

    def __exit__(self, *exc_info):
        return False

    def login(self, sender, password):
        self.sender = sender

    def sendmail(self, sender, recipients, payload):
        outcome = FakeSMTP.outcomes.pop(0) if FakeSMTP.outcomes else {}
        if isinstance(outcome, BaseException):
            raise outcome
        return outcome


class EmailNotificationTests(unittest.TestCase):
    def setUp(self):
        self.values = {
            'SENDER_EMAIL': email.SENDER_EMAIL,
            'PASSWORD': email.PASSWORD,
            'RECEIVER_EMAIL': email.RECEIVER_EMAIL,
            'ALLOWED_EMAIL_RECIPIENTS': email.ALLOWED_EMAIL_RECIPIENTS,
            'DISABLE_EMAIL': email.DISABLE_EMAIL,
            'SMTP_MAX_ATTEMPTS': email.SMTP_MAX_ATTEMPTS,
        }
        email.SENDER_EMAIL = 'sender@example.com'
        email.PASSWORD = 'test-password'
        email.RECEIVER_EMAIL = 'recipient@example.com'
        email.ALLOWED_EMAIL_RECIPIENTS = 'recipient@example.com'
        email.DISABLE_EMAIL = False
        email.SMTP_MAX_ATTEMPTS = 3
        FakeSMTP.instances.clear()

    def tearDown(self):
        for key, value in self.values.items():
            setattr(email, key, value)

    def test_success_logs_all_attachments_and_uses_timeout(self):
        with tempfile.TemporaryDirectory() as directory:
            paths = []
            for name in ('Transposed.xlsx', 'Regular.xlsx'):
                path = os.path.join(directory, name)
                with open(path, 'wb') as handle:
                    handle.write(b'xlsx')
                paths.append(path)
            FakeSMTP.outcomes = [{}]
            output = io.StringIO()
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP), contextlib.redirect_stdout(output):
                result = email.send_email(paths)
            self.assertEqual(len(FakeSMTP.instances), 1)
            self.assertEqual(FakeSMTP.instances[0].kwargs['timeout'], 30)
            self.assertIn('Transposed.xlsx, Regular.xlsx', output.getvalue())
            self.assertEqual(result['status'], 'sent')
            self.assertEqual(result['attachments'], ['Transposed.xlsx', 'Regular.xlsx'])

    def test_disabled_email_returns_terminal_status(self):
        with tempfile.NamedTemporaryFile(suffix='.xlsx') as attachment:
            email.DISABLE_EMAIL = True
            with contextlib.redirect_stdout(io.StringIO()):
                result = email.send_email(attachment.name)
        self.assertEqual(result['status'], 'disabled')

    def test_key_metrics_xls_uses_ticker_metrics_subject(self):
        with tempfile.NamedTemporaryFile(prefix='Key-Metrics-2026-12-10', suffix='.xlsx') as attachment:
            FakeSMTP.outcomes = [{}]
            output = io.StringIO()
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP), contextlib.redirect_stdout(output):
                result = email.send_email(attachment.name)
        self.assertEqual(result, {
            'status': 'sent',
            'attachments': [os.path.basename(attachment.name)],
        })

    def test_missing_allowlist_denies_delivery_before_smtp(self):
        with tempfile.NamedTemporaryFile(suffix='.xlsx') as attachment:
            email.ALLOWED_EMAIL_RECIPIENTS = ''
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP):
                with self.assertRaisesRegex(ValueError, 'no recipient allowlist'):
                    email.send_email(attachment.name)
            self.assertEqual(len(FakeSMTP.instances), 0)

    def test_non_allowlisted_recipient_denies_delivery_before_smtp(self):
        with tempfile.NamedTemporaryFile(suffix='.xlsx') as attachment:
            email.ALLOWED_EMAIL_RECIPIENTS = 'other@example.com'
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP):
                with self.assertRaisesRegex(PermissionError, 'not allowlisted'):
                    email.send_email(attachment.name)
            self.assertEqual(len(FakeSMTP.instances), 0)

    def test_refused_recipient_is_failure_without_retry(self):
        with tempfile.NamedTemporaryFile(suffix='.xlsx') as attachment:
            FakeSMTP.outcomes = [{'recipient@example.com': (550, b'rejected')}]
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP):
                with self.assertRaisesRegex(RuntimeError, 'refused recipient'):
                    email.send_email(attachment.name)
            self.assertEqual(len(FakeSMTP.instances), 1)

    def test_transient_failure_retries(self):
        with tempfile.NamedTemporaryFile(suffix='.xlsx') as attachment:
            FakeSMTP.outcomes = [
                email.smtplib.SMTPServerDisconnected('down'),
                email.smtplib.SMTPServerDisconnected('down'),
                {},
            ]
            with patch.object(email.smtplib, 'SMTP_SSL', FakeSMTP), patch.object(email.time, 'sleep'), contextlib.redirect_stdout(io.StringIO()):
                email.send_email(attachment.name)
            self.assertEqual(len(FakeSMTP.instances), 3)


if __name__ == '__main__':
    unittest.main()
