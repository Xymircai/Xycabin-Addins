import logging
from smtplib import SMTPException

from django.core.exceptions import ValidationError
from django.core.mail import EmailMessage
from django.db import transaction
from django.utils import timezone

from .mail_settings import registration_mail_connection
from .models import User
from .services import system_settings

logger = logging.getLogger(__name__)


@transaction.atomic
def send_approval_notice(identity, login_url):
    users = User.objects.filter(pk=identity, is_superuser=False, is_active=True,
                               registration_status=User.RegistrationStatus.APPROVED,
                               registration_reviewed_at__isnull=False, approval_email_sent_at__isnull=True)
    # A conditional write serializes sends for the same account on SQLite and PostgreSQL.
    if not users.update(approval_email_sent_at=None):
        return User.objects.filter(pk=identity, approval_email_sent_at__isnull=False).exists()
    user = users.get()
    try:
        connection, sender = registration_mail_connection()
        title = system_settings()['site_title']
        subject = f'{title} 注册审核通过'
        body = f'{user.username}，你好。你的 {title} 注册申请已通过。\n\n登录：{login_url}'
        with connection:
            if EmailMessage(subject, body, sender, [user.email], connection=connection).send() != 1:
                raise SMTPException('SMTP did not accept the message')
    except (ValidationError, SMTPException, OSError, ValueError):
        logger.warning('Could not send registration approval notice for user %s', identity)
        return False
    users.update(approval_email_sent_at=timezone.now())
    return True
