import os
import smtplib
from email.message import EmailMessage


class Mailer:
    """Optional zero-dependency SMTP mailer for password resets and SaaS firm onboarding emails."""

    def __init__(self):
        self.host = os.environ.get('SMTP_HOST', '').strip()
        self.port = int(os.environ.get('SMTP_PORT', '587') or '587')
        self.user = os.environ.get('SMTP_USER', '').strip()
        self.password = os.environ.get('SMTP_PASS', '').strip()
        self.sender = os.environ.get('SMTP_FROM', '').strip() or self.user
        self.use_tls = os.environ.get('SMTP_USE_TLS', 'true').strip().lower() in ('1', 'true', 'yes', 'on')

    def is_configured(self) -> bool:
        return bool(self.host and self.sender)

    def send_email(self, to_email: str, subject: str, body_text: str, body_html: str = None) -> tuple:
        target = (to_email or '').strip()
        if not target or '@' not in target:
            return False, 'Recipient email address is missing or invalid.'
        if not self.is_configured():
            return False, 'SMTP email is not configured on this server (set SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS, SMTP_FROM).'

        msg = EmailMessage()
        msg['Subject'] = subject
        msg['From'] = self.sender
        msg['To'] = target
        msg.set_content(body_text)
        if body_html:
            msg.add_alternative(body_html, subtype='html')

        try:
            if self.port == 465 and not self.use_tls:
                with smtplib.SMTP_SSL(self.host, self.port, timeout=15) as server:
                    if self.user and self.password:
                        server.login(self.user, self.password)
                    server.send_message(msg)
            else:
                with smtplib.SMTP(self.host, self.port, timeout=15) as server:
                    server.ehlo()
                    if self.use_tls:
                        server.starttls()
                        server.ehlo()
                    if self.user and self.password:
                        server.login(self.user, self.password)
                    server.send_message(msg)
            return True, f'Email sent to {target}'
        except Exception as e:
            return False, f'SMTP send failed: {str(e)}'
