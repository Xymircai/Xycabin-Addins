"""Password policy for new credentials only. Keep in sync with site_auth.js."""
from unicodedata import category

from django.core.exceptions import ValidationError


class NewPasswordValidator:
    def validate(self, password, user=None):
        if not 8 <= len(password) <= 64:
            raise ValidationError('密码需要 8–64 个字符', code='password_length')
        if not any(char.isdecimal() for char in password):
            raise ValidationError('密码需要包含数字', code='password_digit')
        if not any(category(char)[0] in ('P', 'S') for char in password):
            raise ValidationError('密码需要包含符号，例如 !、@ 或中文标点。', code='password_symbol')

    def get_help_text(self):
        return '密码需要 8–64 个字符，包含数字和符号。'
