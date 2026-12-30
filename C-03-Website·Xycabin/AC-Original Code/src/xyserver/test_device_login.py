"""Superuser sign-in uses real Django sessions and an in-memory mail outbox."""
import re
import secrets
import time
from datetime import timedelta
from unittest.mock import patch

from django.conf import settings
from django.core import mail
from django.core.exceptions import ValidationError
from django.test import Client, TestCase, override_settings
from django.utils import timezone

from . import device_login as devices
from .models import EmailVerification, SiteSettings, Throttle, User

DEVICE = '/api/auth/device/'
LOGIN = '/api/auth/login/'
SESSION = '/api/auth/session/'
LOGOUT = '/api/auth/logout/'


@override_settings(PASSWORD_HASHERS=['django.contrib.auth.hashers.MD5PasswordHasher'])
class DeviceLoginTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.owner = User.objects.create_superuser('owner', 'owner@example.test', '123456', email_verified=True)
        cls.staff = User.objects.create_user('staff', password='staff-123', is_staff=True)
        cls.member = User.objects.create_user('member', password='user-123')
        SiteSettings.objects.update_or_create(key='main', defaults={'data': {
            'registration_enabled': False, 'email_verification_enabled': False, 'session_hours': 7}})

    def setUp(self):
        self.client = Client(enforce_csrf_checks=True)
        self.enterContext(patch('xyserver.mail_verification.registration_mail_connection',
            return_value=(mail.get_connection('django.core.mail.backends.locmem.EmailBackend'), 'site@example.test')))

    def post(self, url, data, browser=None):
        browser = browser or self.client
        if settings.CSRF_COOKIE_NAME not in browser.cookies:
            browser.get(SESSION)
        return browser.post(url, data, content_type='application/json',
                            HTTP_X_CSRFTOKEN=browser.cookies[settings.CSRF_COOKIE_NAME].value)

    def login(self, browser=None, username='owner', password='123456', captcha='AAAA', **extra):
        browser = browser or self.client
        with patch('xyserver.services.secrets', wraps=secrets) as rng:
            rng.choice.return_value = 'A'
            image = browser.get('/api/auth/captcha/?purpose=login').json()
        return self.post(LOGIN, dict(username=username, password=password, captcha=captcha,
                                     captcha_id=image['id'], **extra), browser)

    def code(self):
        return re.search(r'：([0-9]{6})\n', mail.outbox[-1].body)[1]

    def verify(self):
        self.assertTrue(self.login().json()['device_required'])
        result = self.post(DEVICE, {'code': self.code()})
        self.assertEqual(result.status_code, 200, result.content)
        self.assertEqual(result.json()['user']['id'], self.owner.pk)
        return result

    def test_superuser_requires_a_nonempty_password_even_if_provisioned_with_blank(self):
        self.owner.set_password('')
        self.owner.save(update_fields=['password'])
        self.assertEqual(self.login(password='').status_code, 401)
        self.assertFalse(mail.outbox)
        self.assertIsNone(self.client.get(SESSION).json()['user'])

    def test_only_verified_email_and_valid_first_factor_can_start(self):
        self.assertEqual(self.login(password='wrong').status_code, 401)
        self.assertEqual(self.login(captcha='wrong').status_code, 400)
        for email, verified in [('', False), ('wrong', True), ('owner@example.test', False)]:
            self.owner.email, self.owner.email_verified = email, verified
            self.owner.save()
            self.assertEqual(self.login(email='attacker@example.test').status_code, 403)
        self.assertFalse(mail.outbox)
        self.assertEqual(self.post(DEVICE, {'send': True}).status_code, 409)
        self.assertIsNone(self.client.get(SESSION).json()['user'])

    def test_no_login_until_challenge_consumed_preserves_existing_sessions(self):
        signed_in = Client()
        signed_in.force_login(self.owner)
        result = self.login(email='someone@example.test', device_required=False)
        self.assertEqual(result.status_code, 200)
        body = result.json()
        self.assertTrue(body['device_required'])
        self.assertEqual(body['masked_email'], 'o***@example.test')
        self.assertTrue(body['csrf_token'])
        self.assertNotIn('user', body)
        self.assertNotIn(self.owner.email, result.content.decode())
        self.assertEqual((body['retry_after'], body['expires_in']), (60, 600))
        self.assertNotIn(devices.COOKIE, result.cookies)
        self.assertEqual(mail.outbox[0].to, [self.owner.email])
        self.assertIn('新设备登录', mail.outbox[0].subject)
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        self.assertEqual(self.client.get('/api/admin/users/').status_code, 401)
        before = self.client.session.session_key
        code = self.code()
        self.assertEqual(self.client.post(DEVICE, {'code':code}, content_type='application/json').status_code, 403)
        self.assertEqual(self.post(DEVICE, {'code':code}, Client()).status_code, 409)
        self.assertEqual(self.post(DEVICE, {'code':code, 'email':'other@example.test'}).status_code, 400)
        self.assertEqual(self.post(DEVICE, {'send':True, 'email':'other@example.test'}).status_code, 400)
        self.assertEqual(self.post('/api/auth/verify-email-code/', {
            'code':code, 'purpose':'device', 'email':self.owner.email}).status_code, 400)
        self.assertFalse(EmailVerification.objects.get().consumed)
        result = self.post(DEVICE, {'code':code})
        self.assertEqual(result.json()['user']['id'], self.owner.pk)
        cookie = result.cookies[devices.COOKIE]
        self.assertTrue(cookie['httponly'] and cookie['secure'])
        self.assertEqual((cookie['path'], cookie['domain'], cookie['samesite']), ('/', '', 'Strict'))
        self.assertEqual(cookie['max-age'], 30 * 24 * 3600)
        self.assertNotIn(self.owner.email, cookie.value)
        self.assertNotEqual(before, self.client.session.session_key)
        self.assertEqual(self.client.session.get_expiry_age(), 7 * 3600)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(self.post(DEVICE, {'code':code}).status_code, 409)
        self.assertEqual(signed_in.get(SESSION).json()['user']['id'], self.owner.pk)
        self.assertEqual(self.post(LOGOUT, {}).status_code, 200)
        self.assertEqual(self.post(DEVICE, {'code':code}).status_code, 409)
        self.assertEqual(self.login(password='wrong').status_code, 401)
        self.assertEqual(self.login(captcha='wrong').status_code, 400)
        self.assertEqual(self.login().json()['user']['id'], self.owner.pk)
        self.assertEqual(len(mail.outbox), 1)
        self.assertEqual(self.login(Client()).status_code, 429)
        Throttle.objects.update(expires_at=timezone.now())
        self.assertTrue(self.login(Client()).json()['device_required'])

    def test_five_attempts_expiry_and_throttled_resend(self):
        with patch('xyserver.mail_verification.secrets.randbelow', return_value=123):
            self.assertTrue(self.login().json()['device_required'])
        self.assertEqual(self.code(), '000123')
        cooldown = self.post(DEVICE, {'send':True})
        self.assertEqual(cooldown.status_code, 429)
        self.assertEqual(cooldown.json()['retry_after'], 60)
        self.assertEqual(cooldown['Retry-After'], '60')
        self.assertEqual(len(mail.outbox), 1)
        for left in reversed(range(5)):
            response = self.post(DEVICE, {'code':'000000'})
            self.assertEqual(response.status_code, 400)
            self.assertEqual(response.json()['remaining'], left)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(self.post(DEVICE, {'code':self.code()}).status_code, 400)
        Throttle.objects.update(expires_at=timezone.now())
        with patch('xyserver.mail_verification.secrets.randbelow', return_value=456):
            sent = self.post(DEVICE, {'send':True})
        self.assertTrue(sent.json()['device_required'])
        self.assertEqual(self.code(), '000456')
        self.assertEqual(self.post(DEVICE, {'code':'000123'}).json()['remaining'], 4)
        EmailVerification.objects.update(expires_at=timezone.now())
        self.assertEqual(self.post(DEVICE, {'code':self.code()}).status_code, 400)
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        Throttle.objects.update(expires_at=timezone.now())
        self.assertEqual(self.post(DEVICE, {'send':True}).status_code, 200)
        self.assertTrue(self.post(DEVICE, {'code':self.code()}).json()['user']['is_superuser'])

    def test_challenge_is_bound_to_session_account_status_and_credentials(self):
        self.login()
        pending = self.client.session[devices.PENDING]
        clone = Client()
        session = clone.session
        session[devices.PENDING] = pending
        session.save()
        self.assertEqual(self.post(DEVICE, {'code': self.code()}, clone).status_code, 409)
        for name, value in [('email','new@example.test'), ('email_verified',False), ('password','changed'),
                            ('session_epoch',1), ('is_staff',False), ('is_superuser',False), ('is_active',False),
                            ('registration_status','rejected'), ('removed_at',timezone.now()), ('activation_due',timezone.now())]:
            with self.subTest(name=name):
                row = User.objects.filter(pk=self.owner.pk)
                row.update(**{name:value})
                self.assertEqual(self.post(DEVICE, {'code':self.code()}).status_code, 409)
                self.assertEqual(self.post(DEVICE, {'send':True}).status_code, 409)
                row.update(**{name:getattr(self.owner,name)})
        session = self.client.session
        session[devices.PENDING] = dict(pending, started=timezone.now().timestamp() - 1201)
        session.save()
        self.assertEqual(self.post(DEVICE, {'code':self.code()}).status_code, 409)
        self.assertEqual(self.post(DEVICE, {'send':True}).status_code, 409)
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        self.assertEqual(len(mail.outbox), 1)

    def test_cookie_tampering_age_account_password_email_and_revocation(self):
        value = self.verify().cookies[devices.COOKIE].value
        self.post(LOGOUT, {})
        self.client.cookies[devices.COOKIE] = value + 'x'
        Throttle.objects.update(expires_at=timezone.now())
        self.assertTrue(self.login().json()['device_required'])
        self.client.cookies[devices.COOKIE] = value
        Throttle.objects.update(expires_at=timezone.now())
        with patch('django.core.signing.time.time', return_value=time.time() + devices.MAX_AGE + 4):
            self.assertTrue(self.login().json()['device_required'])
        User.objects.create_superuser('other', 'other@example.test', '123456', email_verified=True)
        self.assertTrue(self.login(username='other').json()['device_required'])
        self.assertEqual(mail.outbox[-1].to, ['other@example.test'])
        for field, changed in [('session_epoch', 2), ('email', 'new@example.test'), ('password', 'alternate')]:
            self.owner.refresh_from_db()
            if field == 'password':
                self.owner.set_password(changed)
            else:
                setattr(self.owner, field, changed)
            self.owner.save()
            Throttle.objects.update(expires_at=timezone.now())
            self.assertTrue(self.login(password=changed if field == 'password' else '123456').json()['device_required'])
            # Obtain new trust for the next independent revocation check.
            self.assertEqual(self.post(DEVICE, {'code': self.code()}).status_code, 200)
            self.post(LOGOUT, {})

    def test_smtp_failure_and_non_superuser_paths(self):
        with patch('xyserver.mail_verification.registration_mail_connection', side_effect=ValidationError('private')):
            failure = self.login()
        self.assertEqual(failure.status_code, 503)
        self.assertNotIn('private', failure.content.decode())
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        self.assertEqual(self.post(DEVICE, {'send': True}).status_code, 409)
        for name, password in [('staff','staff-123'), ('member','user-123')]:
            self.assertEqual(self.login(Client(), name, password).json()['user']['username'], name)
        self.assertFalse(mail.outbox)
        self.owner.activation_due = timezone.now() + timedelta(minutes=15)
        self.owner.save()
        self.assertEqual(self.login().status_code, 403)
        self.assertNotIn('pending_activation', self.client.session)

    def test_authenticated_user_must_sign_out_even_with_trusted_owner_cookie(self):
        self.verify()
        self.post(LOGOUT, {})
        self.assertEqual(self.login(username='member', password='user-123').status_code, 200)
        for remembered in (True, False):
            if not remembered:
                del self.client.cookies[devices.COOKIE]
            self.assertEqual(self.login().status_code, 409)
            self.assertEqual(self.client.get(SESSION).json()['user']['id'], self.member.pk)
            self.assertNotIn(devices.PENDING, self.client.session)
        self.assertEqual(len(mail.outbox), 1)

    def test_delivery_failure_preserves_guest_and_successful_send_rotates_session(self):
        self.assertEqual(self.post('/api/guest/', {}).status_code, 200)
        original = self.client.session.session_key
        with patch('xyserver.mail_verification.EmailMessage.send', side_effect=OSError('private')):
            failure = self.login()
        self.assertEqual(failure.status_code, 503)
        self.assertNotIn('private', failure.content.decode())
        self.assertEqual(failure.json()['retry_after'], 60)
        self.assertEqual(failure['Retry-After'], '60')
        self.assertNotIn(devices.PENDING, self.client.session)
        self.assertNotIn(devices.COOKIE, failure.cookies)
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        self.assertTrue(self.client.session['guest'])
        self.assertEqual(self.client.session.session_key, original)
        self.assertEqual(self.login().status_code, 429)
        Throttle.objects.update(expires_at=timezone.now())
        config = SiteSettings.objects.get(key='main')
        config.data['site_title'] = 'FinAxis\r\n团队\n站点'
        config.save()
        self.assertTrue(self.login().json()['device_required'])
        self.assertEqual(mail.outbox[-1].subject, 'FinAxis 团队 站点 新设备登录验证码')
        self.assertNotEqual(self.client.session.session_key, original)
        self.assertNotIn('guest', self.client.session)
        self.assertEqual(self.post(DEVICE, {'code': self.code()}).status_code, 200)

    def test_failed_resend_retires_old_code_and_allows_retry(self):
        self.assertTrue(self.login().json()['device_required'])
        previous = self.code()
        Throttle.objects.update(expires_at=timezone.now())
        with patch('xyserver.mail_verification.EmailMessage.send', return_value=0):
            failure = self.post(DEVICE, {'send': True})
        self.assertEqual(failure.status_code, 503)
        self.assertEqual(failure.json()['remaining'], 0)
        self.assertIn('旧验证码已失效', failure.json()['message'])
        self.assertEqual(failure['Retry-After'], '60')
        self.assertEqual(failure.json()['retry_after'], 60)
        self.assertEqual(self.post(DEVICE, {'code': previous}).json()['remaining'], 0)
        self.assertEqual(self.post(DEVICE, {'send': True}).status_code, 429)
        self.assertIsNone(self.client.get(SESSION).json()['user'])
        self.assertEqual(EmailVerification.objects.get().code_digest, '')
        Throttle.objects.update(expires_at=timezone.now())
        self.assertTrue(self.post(DEVICE, {'send': True}).json()['device_required'])
        self.assertEqual(self.post(DEVICE, {'code': self.code()}).json()['user']['id'], self.owner.pk)

    def test_only_verified_profile_change_can_replace_owner_email(self):
        self.verify()
        self.client.get(SESSION)
        edit = f'/api/admin/users/{self.owner.pk}/'
        for email in ('', 'other@example.test'):
            response = self.client.patch(edit, {'username':'owner', 'email':email}, content_type='application/json',
                                         HTTP_X_CSRFTOKEN=self.client.cookies[settings.CSRF_COOKIE_NAME].value)
            self.assertEqual(response.status_code, 400)
            self.assertIn('email', response.json()['errors'])
        data = {'account': self.owner.pk, 'current':'123456', 'email':'next@example.test'}
        self.assertEqual(self.post('/api/auth/profile/email-code/', data).status_code, 200)
        self.assertEqual(self.post('/api/auth/profile/email/', dict(data, code=self.code())).status_code, 200)
        self.owner.refresh_from_db()
        self.assertEqual(self.owner.email, 'next@example.test')
        self.assertTrue(self.owner.email_verified)
        self.assertEqual(self.owner.session_epoch, 1)
        self.assertTrue(self.client.get(SESSION).json()['user']['is_superuser'])
        self.post(LOGOUT, {})
        Throttle.objects.update(expires_at=timezone.now())
        self.assertTrue(self.login().json()['device_required'])
        self.assertEqual(mail.outbox[-1].to, ['next@example.test'])
