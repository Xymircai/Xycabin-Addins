"""Native sign-in has its own device proof, distinct from website authentication."""
import re
from datetime import timedelta
from unittest.mock import patch

from django.conf import settings
from django.core import mail
from django.test import Client, TestCase, override_settings
from django.utils import timezone

from . import console, visits
from .models import AddinDevice, AuditEvent, BrowserAlias, EmailVerification, SiteVisit, Throttle, User

MINE = '/api/auth/devices/'


@override_settings(PASSWORD_HASHERS=['django.contrib.auth.hashers.MD5PasswordHasher'])
class AddinLoginTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.owner = User.objects.create_superuser('owner', 'owner@example.test', 'admin-password')
        cls.manager = User.objects.create_user('manager', 'manager@example.test', 'admin-password',
                                               is_staff=True, grants=['users', 'state'])
        cls.member = User.objects.create_user('reader', 'reader@example.test', 'example-password', first_name='测试成员')
        cls.other = User.objects.create_user('other', 'other@example.test', 'other-password')

    def setUp(self):
        self.enterContext(patch('xyserver.mail_verification.registration_mail_connection',
            return_value=(mail.get_connection('django.core.mail.backends.locmem.EmailBackend'), 'server@example.test')))
        self.host = Client(enforce_csrf_checks=True)
        self.machine = dict(machine_id='a' * 64, device_key='d' * 64, device_name='向宇', system='Windows 11',
                            client='word', version='1.0.8')

    def native(self, action, status=200, **fields):
        data = dict(self.machine, **fields)
        response = self.host.post('/api/addin/' + action + '/', data, content_type='application/json')
        self.assertEqual(response.status_code, status, response.content)
        self.assertNotIn(settings.SESSION_COOKIE_NAME, response.cookies)
        self.assertIn('no-store', response['Cache-Control'])
        return response.json()

    def login(self, name='reader', password='example-password', **fields):
        return self.native('login', identifier=name, password=password, **fields)

    def challenge(self, *args):
        result = self.login(*args)
        self.assertTrue(result['device_required'])
        self.assertNotIn('token', result)
        self.assertEqual(result['expires_in'], 600)
        self.assertIn('加载项新设备登录', mail.outbox[-1].subject)
        return dict(challenge=result['challenge'], code=re.search(r'：([0-9]{6})\n', mail.outbox[-1].body)[1])

    def sign_in(self, *args):
        return self.native('verify', **self.challenge(*args))['token']

    def admin(self, user):
        return f'/api/admin/accounts/{user.pk}/devices/'

    def test_all_roles_shared_trust_and_no_website_session(self):
        for user, password in ((self.owner, 'admin-password'), (self.manager, 'admin-password'),
                               (self.member, 'example-password')):
            with self.subTest(user=user.pk):
                values = self.challenge(user.email.upper(), password)
                self.assertEqual(mail.outbox[-1].to, [user.email])
                self.assertFalse(user.email_verified)
                session = self.native('verify', **values)
                user.refresh_from_db()
                self.assertTrue(user.email_verified)
                self.assertEqual(session['username'], user.username)
                self.assertEqual(session['nickname'], user.first_name)
                self.assertEqual(session['user_id'], user.pk)
                self.native('verify', status=409, **values)
                device = AddinDevice.objects.get(user=user)
                self.assertNotEqual(device.machine_key, self.machine['machine_id'])
                self.assertNotEqual(device.proof_digest, self.machine['device_key'])
                self.assertNotEqual(device.session_digest, session['token'])
                self.assertLess(abs((device.trust_until - device.login_at).total_seconds() - 45 * 86400), 5)
                result = self.native('check', event='startup', client='excel', version='1.2.2', token=session['token'])
                self.assertNotIn('token', result)
                self.assertEqual(result['user_id'], user.pk)
                self.assertEqual(self.login(user.username.upper(), password)['trust_until'], session['trust_until'])
        self.assertEqual(len(mail.outbox), 3)
        self.assertIsNone(self.host.get('/api/auth/session/').json()['user'])
        self.assertEqual(AddinDevice.objects.count(), 3)

    def test_binding_wrong_code_attempt_limit_and_expiry(self):
        proof = self.challenge()
        self.native('verify', **proof, machine_id='b' * 64, status=409)
        self.native('verify', **proof, device_key='b' * 64, status=409)
        self.native('verify', challenge=proof['challenge'] + 'z', code=proof['code'], status=409)
        for n in range(5):
            wrong = str((int(proof['code']) + 1) % 1000000).zfill(6)
            result = self.native('verify', challenge=proof['challenge'], code=wrong, status=400)
            self.assertEqual(result['remaining'], 4 - n)
        self.native('verify', **proof, status=400)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(self.login(status=429)['retry_after'], 60)
        Throttle.objects.all().delete()
        proof = self.challenge()
        EmailVerification.objects.update(expires_at=timezone.now() - timedelta(seconds=1))
        self.native('verify', **proof, status=400)
        self.assertFalse(AddinDevice.objects.exists())

    def test_challenge_invalidated_by_password_change(self):
        proof = self.challenge()
        self.member.set_password('changed')
        self.member.save()
        self.native('verify', **proof, status=409)
        self.assertFalse(AddinDevice.objects.exists())

    def test_gate_and_limits(self):
        self.login('unknown', status=401)
        self.login(password='wrong', status=401)
        self.assertIn('官网', self.login(password='', status=400)['message'])
        for changes in (dict(is_active=False), dict(removed_at=timezone.now()), dict(registration_status='pending'),
                        dict(registration_status='rejected'), dict(activation_due=timezone.now()),
                        dict(email=''), dict(email='bad')):
            user = User.objects.get(pk=self.member.pk)
            for key, value in changes.items():
                setattr(user, key, value)
            user.save()
            self.login(status=403)
            self.member.save()
        self.member.set_password('')
        self.member.save()
        self.assertIn('官网', self.login(status=401)['message'])
        self.member.set_unusable_password()
        self.member.save()
        for name in ('reader', self.member.email, 'Reader'):
            self.login(name, status=401)
        self.assertEqual(self.login(status=429)['retry_after'], 600)
        self.assertFalse(mail.outbox)
        self.assertFalse(AddinDevice.objects.exists())

    def test_native_request_validation_and_csrf_isolation(self):
        for changes in (dict(machine_id='short'), dict(device_key='x' * 64), dict(device_name='恶\n意'),
                        dict(version='1.2.3.4'), dict(client='web')):
            self.login(status=400, **changes)
        self.assertEqual(self.host.post('/api/addin/login/', self.machine).status_code, 403)
        self.host.force_login(self.member)
        self.assertEqual(self.host.post('/api/addin/login/', self.machine, content_type='application/json',
                                       HTTP_ORIGIN='https://example.test').status_code, 403)
        self.assertEqual(self.host.post(MINE, {'action': 'alias', 'alias': 'A', 'account': self.member.pk},
                                       content_type='application/json').status_code, 403)
        self.assertFalse(BrowserAlias.objects.exists())
        self.assertFalse(mail.outbox)

    def test_repeated_startup_only_and_local_logout_relogin(self):
        token = self.sign_in()
        now = timezone.now()
        for event in ('startup', 'startup', 'refresh', 'refresh'):
            self.native('check', token=token, event=event, client='excel', version='1.2.2')
        self.assertGreaterEqual(AddinDevice.objects.get().last_seen, now)
        self.assertCountEqual(SiteVisit.objects.values_list('event', flat=True), ['login', 'startup', 'startup'])
        self.assertEqual(visits.summary({})['total'], 0)
        self.native('check', token=token, event='refresh', machine_id='b' * 64, status=401)
        self.native('check', token=token, event='startup', device_key='a' * 64, status=401)
        self.native('logout', token=token)
        self.native('check', token=token, event='startup', status=401)
        renewed = self.login()
        self.assertNotEqual(renewed['token'], token)
        self.native('logout', token=token, status=401)
        self.native('check', event='refresh', token=renewed['token'])
        self.assertEqual(len(mail.outbox), 1)
        Throttle.objects.all().delete()
        self.assertTrue(self.login(device_key='a' * 64)['device_required'])
        self.assertEqual(len(mail.outbox), 2)

    def test_relogin_after_trust_deadline(self):
        token = self.sign_in()
        AddinDevice.objects.update(trust_until=timezone.now() - timedelta(seconds=1))
        self.native('check', token=token, event='refresh')
        self.native('logout', token=token)
        Throttle.objects.all().delete()
        self.assertTrue(self.login()['device_required'])

    def test_fourth_machine_retires_earliest_login_not_least_recent(self):
        tokens = []
        for i in range(4):
            Throttle.objects.all().delete()
            self.machine.update(machine_id=str(i) * 64, device_name=f'PC-{i}')
            if i == 3:
                self.native('check', token=tokens[0], event='refresh', machine_id='0' * 64)
            tokens.append(self.sign_in())
        self.assertEqual(AddinDevice.objects.exclude(session_digest=None).count(), 3)
        self.native('check', token=tokens[0], event='refresh', machine_id='0' * 64, status=401)
        for i in range(1, 4):
            self.native('check', token=tokens[i], event='refresh', machine_id=str(i) * 64)

    def test_disable_reenable_archive_and_password_revoke_trust(self):
        for change in ('disable', 'remove', 'password'):
            with self.subTest(change=change):
                Throttle.objects.all().delete()
                token = self.sign_in()
                self.member.refresh_from_db()
                if change == 'password':
                    self.member.set_password('example-password-new')
                elif change == 'disable':
                    console.disable(self.member)
                else:
                    console.remove(self.member, self.owner)
                self.member.save()
                self.member.is_active, self.member.removed_at = True, None
                self.member.save()
                self.native('check', token=token, event='refresh', status=401)
                Throttle.objects.all().delete()
                pwd = 'example-password-new' if change == 'password' else 'example-password'
                self.assertTrue(self.login(password=pwd)['device_required'])

    def test_personal_revoke_stale_account_and_browser_alias(self):
        token = self.sign_in()
        self.client.force_login(self.member)
        devices = self.client.get(MINE).json()['devices']
        self.assertEqual(len(devices), 1)
        self.assertTrue(devices[0]['active'])
        self.assertEqual(devices[0]['device_name'], '向宇')
        self.assertNotIn('session_digest', devices[0])
        self.assertNotIn('proof_digest', devices[0])
        body = dict(action='revoke', id=devices[0]['id'], account=self.member.pk)
        def submit(**payload):
            return self.client.post(MINE, payload, content_type='application/json')
        self.assertEqual(submit(**dict(body, account=self.other.pk)).status_code, 403)
        self.assertEqual(submit(action='alias', account=self.member.pk, alias='桌面浏览器').json()['alias'], '桌面浏览器')
        self.assertEqual(self.client.get(MINE).json()['alias'], '桌面浏览器')
        self.assertEqual(submit(action='alias', account=self.member.pk, alias='').json()['alias'], '')
        self.assertEqual(submit(**body).json()['devices'], [])
        self.native('check', token=token, event='refresh', status=401)
        Throttle.objects.all().delete()
        self.assertTrue(self.login()['device_required'])
        self.assertTrue(AuditEvent.objects.filter(action='addin.revoke', actor=self.member).exists())

    def test_admin_permissions_and_object_scope(self):
        token = self.sign_in()
        target = self.admin(self.member)
        body = dict(action='revoke', id=AddinDevice.objects.get().pk)
        self.assertEqual(self.client.get(target).status_code, 401)
        for grants in (['state'], ['users'], ['users', 'state']):
            self.manager.grants = grants
            self.manager.save()
            self.client.force_login(self.manager)
            self.assertEqual(self.client.get(target).status_code, 200 if len(grants)==2 else 403)
            for user in (self.owner, self.manager):
                self.assertEqual(self.client.get(self.admin(user)).status_code, 403)
            forbidden = self.other if len(grants) == 2 else self.member
            self.assertEqual(self.client.post(self.admin(forbidden), body, content_type='application/json').status_code, 403)
        self.assertFalse(self.client.get(target).json()['alias'])
        self.assertEqual(self.client.post(target, body, content_type='application/json').json()['devices'], [])
        self.native('check', token=token, event='refresh', status=401)
        token = self.sign_in('manager', 'admin-password')
        self.native('logout', token=token)
        self.client.force_login(self.owner)
        d = self.client.get(self.admin(self.manager)).json()['devices'][0]
        self.assertFalse(d['active'])
        body.update(id=d['id'])
        self.assertEqual(self.client.post(self.admin(self.manager), body, content_type='application/json').status_code, 200)
        self.assertFalse(AddinDevice.objects.exists())

    def test_peer_owner_is_only_offered_for_device_control(self):
        peer = User.objects.create_superuser('second-owner', 'peer@example.test', 'peer-password')
        self.client.force_login(self.manager)
        self.assertEqual(self.client.get('/api/admin/accounts/').status_code, 403)
        self.client.force_login(self.owner)
        matrix = self.client.get('/api/admin/accounts/').json()
        self.assertEqual(matrix['device_owners'], [{'id': peer.pk, 'username': peer.username}])
        self.assertNotIn(peer.pk, self.client.get('/api/admin/users/?ids=1').json()['ids'])
        self.assertEqual(self.client.get(self.admin(peer)).status_code, 200)
