from getpass import getpass
from re import fullmatch

from django.contrib.auth.password_validation import validate_password
from django.core.exceptions import ValidationError
from django.core.management.base import BaseCommand, CommandError
from django.db import transaction

from xyserver.models import User


class Command(BaseCommand):
    help = 'Set the named superuser and administrator, demote other superusers to administrators, and enter passwords privately.'

    def add_arguments(self, parser):
        parser.add_argument('--superadmin', required=True)
        parser.add_argument('--admin', required=True)

    def handle(self, *args, superadmin, admin, **options):
        superadmin, admin = superadmin.strip(), admin.strip()
        if (superadmin.casefold() == admin.casefold() or
                any(not fullmatch(r'[A-Za-z0-9_\u3400-\u9fff]{3,64}', name) for name in (superadmin, admin))):
            raise CommandError('请指定两个不同且有效的用户名。')
        operators = ((superadmin, True), (admin, False))
        passwords = {}
        for username, _ in operators:
            password = getpass(f'{username} 的新密码：')
            if password != getpass('再次输入：'):
                raise CommandError('两次密码不一致，账号未更改。')
            try:
                validate_password(password, User(username=username))
            except ValidationError as exc:
                raise CommandError(' '.join(exc.messages)) from exc
            passwords[username] = password

        with transaction.atomic():
            for username, superuser in operators:
                user = User.objects.select_for_update().filter(username_key=username.casefold()).first()
                if user is None:
                    user = User(username=username)
                user.username = username
                user.is_active = user.is_staff = True
                user.is_superuser = superuser
                user.registration_status = User.RegistrationStatus.APPROVED
                if not user.check_password(passwords[username]):
                    user.set_password(passwords[username])
                user.save()
            User.objects.filter(is_superuser=True).exclude(username_key=superadmin.casefold()).update(
                is_superuser=False, is_staff=True,
            )
        self.stdout.write(self.style.SUCCESS(f'已配置唯一超级管理员 {superadmin}，{admin} 为管理员。'))
