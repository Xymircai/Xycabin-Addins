"""Self-service changes use the current session, never administrative grants."""
import re
from unittest.mock import patch

from django.core import mail
from django.test import Client, TestCase, override_settings
from django.utils import timezone

from .models import EmailVerification, User


@override_settings(PASSWORD_HASHERS=['django.contrib.auth.hashers.MD5PasswordHasher'])
class ProfileTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user('member', email='old@example.test', password='test-original',
                                             email_verified=True)
        self.peer = User.objects.create_user('other', email='taken@example.test')
        self.client.force_login(self.user)
        sender = patch('xyserver.mail_verification.mail_connection', return_value=(
            mail.get_connection('django.core.mail.backends.locmem.EmailBackend'), 'site@example.test'))
        sender.start()
        self.addCleanup(sender.stop)

    def post(self, action, client=None, **data):
        return (client or self.client).post('/api/auth/profile/' + action + '/',
            {'account': self.user.pk, **data}, content_type='application/json')

    def test_session_and_csrf(self):
        guest = Client()
        self.assertEqual(self.post('nickname', guest, nickname='A').status_code, 401)
        guarded = Client(enforce_csrf_checks=True)
        guarded.force_login(self.user)
        self.assertEqual(self.post('nickname', guarded, nickname='A').status_code, 403)
        self.assertEqual(self.post('nickname', account=self.peer.pk, nickname='A').status_code, 403)
        self.assertEqual(self.client.get('/api/auth/profile/nickname/').status_code, 405)
        self.assertEqual(self.post('role', is_staff=True).status_code, 404)

    def test_nickname_never_renames_account(self):
        for value in ['x'*25, 'A\u202eB', 'A\nB', 123, None]:
            self.assertEqual(self.post('nickname', nickname=value).status_code, 400)
        response = self.post('nickname', nickname='  风铃  ', username='other', is_staff=True, email='else@example.test')
        self.assertEqual(response.json()['user']['nickname'], '风铃')
        self.user.refresh_from_db()
        self.assertEqual((self.user.username, self.user.email, self.user.is_staff), ('member', 'old@example.test', False))
        self.assertEqual(self.client.get('/api/auth/session/').json()['user']['nickname'], '风铃')
        self.assertEqual(self.post('nickname', nickname='').json()['user']['nickname'], '')

    def test_password_validation_and_session_rotation(self):
        other = Client()
        other.force_login(self.user)
        for current, new, repeat in [('wrong', 'new-test-password', 'new-test-password'),
                                     ('test-original', 'short', 'short'),
                                     ('test-original', 'test-original', 'test-original'),
                                     ('test-original', 'new-test-password', 'other-text')]:
            self.assertEqual(self.post('password', current=current, password=new, confirm=repeat).status_code, 400)
        self.assertEqual(self.post('password', current='test-original', password='next-password1',
                                   confirm='next-password1').status_code, 200)
        self.user.refresh_from_db()
        self.assertTrue(self.user.check_password('next-password1'))
        self.assertFalse(self.user.check_password('test-original'))
        self.assertIsNone(other.get('/api/auth/session/').json()['user'])
        self.assertEqual(self.client.get('/api/auth/session/').json()['user']['id'], self.user.pk)

    def send(self):
        response = self.post('email-code', current='test-original', email='New@example.test')
        self.assertEqual(response.status_code, 200)
        self.assertEqual(mail.outbox[-1].to, ['new@example.test'])
        return re.search(r'[0-9]{6}', mail.outbox[-1].body)[0]

    def test_email_verified_only_in_requesting_session(self):
        for email in ('wrong', 'taken@EXAMPLE.test', 'old@example.test'):
            self.assertEqual(self.post('email-code', current='test-original', email=email).status_code, 400)
        self.assertEqual(self.post('email-code', current='wrong', email='new@example.test').status_code, 400)
        self.assertFalse(mail.outbox)
        code = self.send()
        other = Client()
        other.force_login(self.user)
        preview = '/api/auth/verify-email-code/'
        payload = dict(account=self.user.pk, email='new@example.test', code=code, purpose='profile')
        self.assertFalse(other.post(preview, payload, content_type='application/json').json()['verified'])
        self.assertEqual(self.client.post(preview, dict(payload, account=self.peer.pk), content_type='application/json').status_code, 403)
        self.assertTrue(self.client.post(preview, payload, content_type='application/json').json()['verified'])
        self.assertFalse(EmailVerification.objects.get().consumed)
        data = dict(current='test-original', email='new@example.test', code=code)
        self.assertEqual(self.post('email', other, **data).status_code, 400)
        self.assertEqual(self.post('email', **{**data, 'email':'else@example.test'}).status_code, 400)
        self.assertEqual(self.post('email', **{**data, 'current':'wrong'}).status_code, 400)
        self.user.refresh_from_db()
        self.assertEqual(self.user.email, 'old@example.test')
        self.assertEqual(self.post('email', **data).status_code, 200)
        self.assertEqual(self.post('email', **data).status_code, 400)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.user.refresh_from_db()
        self.assertTrue(self.user.email_verified)
        self.assertEqual(self.user.email_key, 'new@example.test')

    def test_email_attempts_and_cooldown(self):
        code = self.send()
        data = dict(current='test-original', email='new@example.test')
        self.assertEqual(self.post('email-code', **data).status_code, 429)
        for _ in range(5):
            self.assertEqual(self.post('email', code='wrong', **data).status_code, 400)
        self.assertEqual(EmailVerification.objects.get().attempts, 5)
        self.assertEqual(self.post('email', code=code, **data).status_code, 400)

    def test_email_expired(self):
        code = self.send()
        EmailVerification.objects.update(expires_at=timezone.now())
        self.assertEqual(self.post('email', current='test-original', email='new@example.test', code=code).status_code, 400)
