"""Regression tests for the website admin console."""
from datetime import timedelta
from io import BytesIO
from unittest.mock import patch
import importlib
import json
import re
import secrets

from django.apps import apps
from django.core import mail
from django.core.management import call_command
from django.db import connection
from django.test import Client, TestCase, override_settings
from django.utils import timezone
from django.core.files.uploadedfile import SimpleUploadedFile
from openpyxl import Workbook, load_workbook

from . import visits, console
from .models import User, SiteVisit, VisitDay, VisitMark, SiteSettings

API = '/api/admin/accounts/'
USERS = '/api/admin/users/'
EXCEL = API+'excel/'


@override_settings(PASSWORD_HASHERS=['django.contrib.auth.hashers.MD5PasswordHasher'])
class ConsoleTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.admin = User.objects.create_user(username='staff', is_staff=True)
        cls.member = User.objects.create_user(username='member')
        cls.owner = User.objects.create_superuser(username='owner')
        cls.peer = User.objects.create_user(username='peer', is_staff=True)

    def setUp(self):
        self.client.force_login(self.admin)

    def post(self, data, path=API, client=None):
        return (client or self.client).post(path, data, content_type='application/json')

    def change(self, action, users, **kwargs):
        data = {'ids':[u.pk for u in users], 'action':action, **kwargs}
        planned = self.post(data)
        self.assertEqual(planned.status_code, 200, planned.content)
        return {'token':planned.json()['token'], 'action':action}

    def test_visit_visibility_before_filter_sort_activity_and_pagination(self):
        url = '/api/admin/visits/'
        now = timezone.now()
        other = User.objects.create_superuser('Étoile')
        for i, (account, name) in enumerate([(self.owner.pk, 'renamed'), (None, 'OwNeR'),
                                             (None, 'ÉTOILE'), (other.pk, 'old-name')] +
                                            [(self.member.pk, 'member')] * 31 + [(None, '游客')]):
            SiteVisit.objects.create(day=timezone.localdate(now), interval=i, entered_at=now,
                                     account_id=account, username=name, browser_key=f'{i:02x}', session_key=str(i),
                                     device='private-platform' if i < 4 else 'common',
                                     ip='192.0.2.1' if i < 4 else '192.0.2.2')
        for params in ({}, {'sort':'activity'}, {'sort':'role'}, {'sort':'username', 'page':2}):
            data = self.client.get(url, params).json()
            self.assertEqual((data['total'], data['page_count']), (32, 2))
            self.assertTrue(all(item['username'] in ('member', '游客') for item in data['items']))
        for sort in ('activity', 'role', 'device'):
            data = self.client.get(url, {'sort':sort, 'multi_device':1}).json()
            self.assertEqual(data['total'], 31)
            self.assertEqual(data['items'][0]['device_count'], 31)
        empty = self.client.get(url, {'person':'7654321'}).json()
        for params in ({'person':self.owner.pk}, {'person':'legacy','exact':'OwNeR'}, {'account':'owner'},
                       {'ip':'192.0.2.1'}, {'system':'private-platform'}, {'browser_id':'00'},
                       {'session_id':'0'}, {'role':'removed'}):
            self.assertEqual(self.client.get(url, params).json(), empty)
        a = self.client.get(url, {'role':'superadmin'})
        self.assertEqual(a.status_code, 400)
        self.assertEqual(a.json(), self.client.get(url, {'role':'bogus'}).json())
        by_id, by_name = visits.activity_maps(visits.visible_entries(self.admin))
        self.assertEqual(set(by_id), {self.member.pk})
        self.assertEqual(set(by_name), {'游客'})
        self.client.force_login(self.member)
        self.assertEqual(self.client.get(url).status_code, 403)
        self.client.force_login(self.owner)
        self.assertEqual(self.client.get(url).json()['total'], 36)
        self.assertEqual(self.client.get(url, {'role':'superadmin'}).json()['total'], 2)
        self.assertEqual(self.client.get(url, {'person':self.owner.pk}).json()['total'], 1)
        self.assertEqual(self.client.get(url, {'person':'legacy','exact':'OwNeR'}).json()['total'], 1)

    def test_stale_low_and_high_risk_lists(self):
        rows = [User(username='person'+str(i),username_key='person'+str(i)) for i in range(225)]
        User.objects.bulk_create(rows)
        self.assertEqual(self.client.get(USERS, {'q':'person','page':9}).json()['items'][-1]['id'], rows[-1].pk)
        low = self.change('disable', rows[:105])
        high = self.change('delete', rows[:105])
        User.objects.filter(pk__in=[rows[0].pk,rows[1].pk]).update(is_staff=True)
        User.objects.filter(pk=rows[2].pk).update(is_active=False)
        more = User.objects.create_user('personNew')
        self.assertEqual(self.post(high).status_code,409)
        self.assertFalse(User.objects.filter(removed_at__isnull=False).exists())
        result = self.post(low).json()
        self.assertEqual((result['done'],len(result['skipped'])),(102,3))
        self.assertEqual(self.post(low).status_code,400)
        more.refresh_from_db()
        self.assertTrue(more.is_active)

    def test_permission_change_and_peer(self):
        plan = self.change('disable',[self.member])
        self.assertEqual(self.client.delete(USERS+str(self.peer.pk)+'/').status_code,403)
        User.objects.filter(pk=self.admin.pk).update(grants=['music'])
        self.assertEqual(self.post(plan).status_code,403)
        self.assertEqual(self.client.get(USERS).status_code,403)
        self.assertEqual(self.client.get('/api/admin/music/').status_code,200)
        self.assertEqual(self.client.delete('/api/admin/music/track/').status_code,403)
        self.assertEqual(self.client.get('/api/admin/resources/').status_code,403)
        User.objects.filter(pk=self.admin.pk).update(grants=['users','email'])
        data = {'username':'member','email':'good@example.com','active':True}
        path = USERS+str(self.member.pk)+'/'
        for key,value in [('active',False),('role','admin'),('password','bad-change'),('username','changed')]:
            self.assertEqual(self.client.patch(path,{**data,key:value},content_type='application/json').status_code,403)
        self.assertEqual(self.client.patch(path,data,content_type='application/json').status_code,200)

    def test_recycle_sessions_history_purge(self):
        self.client.force_login(self.owner)
        other = Client()
        other.force_login(self.peer)
        SiteSettings.objects.create(key='daybook:'+str(self.peer.pk),data={'sample':1})
        for action in ['delete','restore','enable']:
            self.assertEqual(self.post(self.change(action,[self.peer])).json()['done'],1)
        self.peer.refresh_from_db()
        self.assertFalse(self.peer.is_staff)
        self.assertTrue(self.peer.previous_grant['permissions'])
        self.assertIsNone(other.get('/api/auth/session/').json()['user'])
        self.post(self.change('delete',[self.peer]))
        User.objects.filter(pk=self.peer.pk).update(removed_at=timezone.now()-timedelta(days=31))
        self.assertEqual(console.expire_accounts(),1)
        self.assertFalse(SiteSettings.objects.filter(key='daybook:'+str(self.peer.pk)).exists())

    def test_targeted_template(self):
        self.client.force_login(self.owner)
        spec={'action':'template','name':'editors','permissions':['music','visits']}
        self.post(spec)
        for user in [self.admin,self.peer]:
            user.grants=['music','email']
            user.grant_source={'name':'editors','base':spec['permissions'],'add':['email'],'remove':['visits']}
            user.save()
        self.post({**spec,'base':spec['permissions'],'permissions':['visits','users']})
        self.assertEqual(self.post(self.change('sync',[self.admin],template='editors')).json()['done'],1)
        self.admin.refresh_from_db()
        self.peer.refresh_from_db()
        self.assertEqual(self.admin.grants,['email','users'])
        self.assertEqual(self.peer.grants,['music','email'])

    def test_independent_settings(self):
        path='/api/admin/settings/'
        current=self.client.get(path).json()['item']
        patch={'session_hours':36,'previous':{'session_hours':current['session_hours']}}
        self.assertEqual(self.client.patch(path,patch,content_type='application/json').status_code,200)
        self.assertEqual(self.client.patch(path,patch,content_type='application/json').status_code,409)
        User.objects.filter(pk=self.admin.pk).update(grants=['site'])
        self.assertNotIn('session_hours',self.client.get(path).json()['item'])
        self.assertEqual(self.client.patch(path,patch,content_type='application/json').status_code,403)

    def test_xlsx_120(self):
        book=Workbook()
        sheet=book.active
        sheet.append(['账号编号','用户名','邮箱'])
        for i in range(85):
            sheet.append(['','new'+str(i),''])
        for i in range(25):
            u=User.objects.create_user('old'+str(i))
            sheet.append([u.pk,u.username,'' if i<15 else 'old%d@example.com'%i])
        for i in range(6):
            sheet.append(['/','conflict'+str(i),''])
        for i in range(4):
            u=User.objects.create_user('removed'+str(i),removed_at=timezone.now())
            sheet.append([u.pk,u.username,''])
        out=BytesIO()
        book.save(out)
        preview=self.client.post(EXCEL,{'file':SimpleUploadedFile('sample.xlsx',out.getvalue())}).json()
        picks={str(r['line']):r['fields'] for r in preview['rows'] if r['fields'] and r['line']<=104}
        data={'token':preview['token'],'picked':picks,'password':'12345678!'}
        self.assertEqual(self.post(data,EXCEL).json(),{'created':85,'updated':3,'skipped':32})
        self.assertEqual(self.post(data,EXCEL).status_code,400)
        u=User.objects.create_user('=1+1')
        response=self.client.get(EXCEL,{'ids':u.pk})
        self.assertIn('FinAxis-users.xlsx',response['Content-Disposition'])
        exported=load_workbook(BytesIO(response.content))
        self.assertEqual(exported.active['B2'].data_type,'s')

    def test_two_activation_sessions(self):
        console.temporary(self.member,'12345678!',actor=self.admin)
        self.member.save()
        first,second=Client(),Client()
        for browser in [first,second]:
            with patch('xyserver.services.secrets',wraps=secrets) as rng:
                rng.choice.return_value='A'
                challenge=browser.get('/api/auth/captcha/',{'purpose':'login'}).json()
            login=self.post({'username':'member','password':'12345678!','captcha':'AAAA','captcha_id':challenge['id']},
                            '/api/auth/login/',browser)
            self.assertTrue(login.json()['activation'])
            self.assertIsNone(browser.get('/api/auth/session/').json()['user'])
            self.assertEqual(browser.get('/api/visits/summary/').status_code,401)
        path='/api/auth/activate/'
        email='first@example.com'
        with patch('xyserver.mail_verification.mail_connection',return_value=(mail.get_connection(),'test@example.com')):
            self.assertEqual(self.post({'email':email,'send':True},path,first).status_code,200)
        self.assertEqual(mail.outbox[-1].subject,'FinAxis 首次登录验证码')
        code=re.search(r'[0-9]{6}',mail.outbox[-1].body).group()
        preview={'email':email,'purpose':'activate','code':code}
        self.assertFalse(self.post(preview,'/api/auth/verify-email-code/',second).json()['verified'])
        self.assertTrue(self.post(preview,'/api/auth/verify-email-code/',first).json()['verified'])
        data={'email':email,'password':'strong-new1','confirm':'strong-new1','code':code}
        self.assertEqual(self.post({**data,'code':'bad'},path,first).status_code,400)
        self.assertEqual(self.post(data,path,first).status_code,200)
        self.assertEqual(self.post(data,path,second).status_code,400)
        self.member.refresh_from_db()
        self.assertTrue(self.member.email_verified and self.member.check_password('strong-new1'))
        self.assertFalse(self.member.check_password('12345678!'))

    def test_migration_stops_on_mismatched_summary(self):
        from types import SimpleNamespace
        migration=importlib.import_module('xyserver.migrations.0023_admin_console')
        VisitDay.objects.create(day=timezone.localdate()-timedelta(days=2),visits=2,browsers=1)
        SiteVisit.objects.create(day=timezone.localdate(),interval=0,entered_at=timezone.now(),username='history',
                                 browser_key='b',session_key='s')
        with self.assertRaisesRegex(RuntimeError, '访问汇总'):
            migration.initialize(apps,SimpleNamespace(connection=connection))
        self.assertEqual(SiteVisit.objects.count(),1)

    def test_migration_overflow_and_retry(self):
        now=timezone.now()
        bucket=int(now.timestamp())//1800
        today=timezone.localdate(now)
        SiteVisit.objects.bulk_create([SiteVisit(day=today,interval=bucket,entered_at=now,username='history',
                                                 browser_key=f'{i:064x}',session_key=f'{i:064x}') for i in range(18000)])
        migration=importlib.import_module('xyserver.migrations.0023_admin_console')
        from types import SimpleNamespace
        migration.initialize(apps,SimpleNamespace(connection=connection))
        self.assertEqual(SiteVisit.objects.count(),15000)
        self.assertEqual(VisitMark.objects.count(),36000)
        zero='0'*64
        self.assertFalse(visits.record_visit(now,zero,zero,username='history'))
        self.assertEqual(self.client.get('/api/admin/visits/',{'page':500}).json()['page'],500)
        self.assertEqual(visits.summary({})['total'],18000)
        if (bucket+16)%48!=47:
            visits.record_visit(now+timedelta(minutes=30),zero,zero,username='history')
            self.assertEqual((visits.summary({})['total'],visits.summary({})['peak']),(18001,18000))
        visits.record_visit(now+timedelta(days=1),zero,zero,username='history')
        tomorrow=VisitDay.objects.get(day=today+timedelta(days=1))
        self.assertEqual((tomorrow.visits,tomorrow.browsers),(1,1))
        self.assertEqual(SiteVisit.objects.count(),15000)

    def test_account_password_exemption_belongs_to_operator_and_console_only(self):
        owner = Client()
        owner.force_login(self.owner)
        path = f'{USERS}{self.member.pk}/'
        for value in ('1', 'onlyletters', '   ', '密码🙂', 'a' * 66 + '7!', ' 长' * 550 + '末尾 '):
            data = {'username': 'member', 'password': value, 'is_superuser': True}
            self.assertEqual(self.client.patch(path, data, content_type='application/json').status_code, 400)
            saved = owner.patch(path, data, content_type='application/json')
            self.assertEqual(saved.status_code, 200, saved.content)
            self.member.refresh_from_db()
            self.assertFalse(self.member.is_superuser)
            self.assertTrue(self.member.check_password(value))
        for bad in (None, 123456, [], {}):
            data = {'username': 'member', 'password': bad}
            self.assertEqual(owner.patch(path, data, content_type='application/json').status_code, 400)
        browser = Client()
        login = '/api/auth/login/'
        with patch('xyserver.views.consume_captcha'):
            self.assertEqual(self.post({'username':'member', 'password':value[:-1]}, login, browser).status_code, 401)
            self.assertEqual(self.post({'username':'member', 'password':value}, login, browser).status_code, 200)
        profile = '/api/auth/profile/password/'
        data = {'account': self.member.pk, 'current':value, 'password':'123456', 'confirm':'123456'}
        self.assertEqual(self.post(data, profile, browser).status_code, 400)
        data.update(password='MyNext123!', confirm='MyNext123!')
        self.assertEqual(self.post(data, profile, browser).status_code, 200)
        self.assertEqual(self.post({'username':'shortnew','password':'123456'}, USERS, owner).status_code, 201)
        self.assertTrue(User.objects.get(username='shortnew').check_password('123456'))

    def test_import_and_temporary_password_use_current_operator(self):
        book = Workbook()
        book.active.append(['账号编号','用户名','邮箱'])
        book.active.append(['','imported',''])
        out = BytesIO()
        book.save(out)
        def preview():
            row = self.client.post(EXCEL, {'file':SimpleUploadedFile('users.xlsx', out.getvalue())}).json()
            return {'token':row['token'], 'picked':{'2':['new']}, 'password':'123456'}
        self.assertEqual(self.post(preview(), EXCEL).status_code, 400)
        self.assertFalse(User.objects.filter(username='imported').exists())
        self.client.force_login(self.owner)
        payload = preview()
        # Recheck the actor after hashing outside the write lock.
        changed = User.objects.get(pk=self.owner.pk)
        changed.is_superuser = False
        changed.grants = ['users', 'bulk', 'import', 'create']
        with patch('xyserver.console.lock_actor', return_value=changed):
            self.assertEqual(self.post(payload, EXCEL).status_code, 400)
        self.assertFalse(User.objects.filter(username='imported').exists())
        self.assertEqual(self.post(payload, EXCEL).status_code, 200)
        imported = User.objects.get(username='imported')
        self.assertTrue(imported.check_password('123456'))
        self.assertIsNotNone(imported.activation_due)
        self.client.force_login(self.admin)
        reset = self.change('temporary', [imported])
        self.assertEqual(self.post(dict(reset, password='123456')).status_code, 400)
        self.client.force_login(self.owner)
        reset = self.change('temporary', [imported])
        self.assertEqual(self.post(dict(reset, password='')).status_code, 400)
        value = '临时' * 100
        self.assertEqual(self.post(dict(reset, password=value)).status_code, 200)
        with patch('xyserver.views.consume_captcha'):
            response = self.post({'username':'imported','password':value}, '/api/auth/login/', Client())
        self.assertTrue(response.json()['activation'])

    def test_superuser_short_and_empty_password_policy_and_login(self):
        # Regular admin with password/create caps still cannot set <8 chars or empty password
        self.admin.grants = ['users', 'create', 'password']
        self.admin.save(update_fields=['grants'])
        res_short = self.client.patch(f'{USERS}{self.member.pk}/',
                                      {'username': self.member.username, 'email': '', 'active': True, 'role': 'user', 'password': '123'},
                                      content_type='application/json')
        self.assertEqual(res_short.status_code, 400)
        res_clear = self.client.patch(f'{USERS}{self.member.pk}/',
                                      {'username': self.member.username, 'email': '', 'active': True, 'role': 'user', 'password': '', 'clear_password': True},
                                      content_type='application/json')
        self.assertEqual(res_clear.status_code, 403)
        res_new_empty = self.client.post(USERS, {'username': 'nopwd_admin', 'email': '', 'active': True, 'role': 'user', 'password': ''},
                                         content_type='application/json')
        self.assertEqual(res_new_empty.status_code, 400)

        # A superuser can choose a short password for self, but cannot clear it.
        owner_client = Client()
        self.owner.email, self.owner.email_verified = 'owner@example.test', True
        self.owner.set_password('original-test-password')
        self.owner.save()
        with patch('xyserver.services.secrets', wraps=secrets) as rng:
            rng.choice.return_value = 'A'
            captcha = owner_client.get('/api/auth/captcha/?purpose=login').json()
        with patch('xyserver.mail_verification.mail_connection', return_value=(mail.get_connection(), 'site@example.test')):
            challenge = self.post({'username': 'owner', 'password': 'original-test-password',
                                   'captcha': 'AAAA', 'captcha_id': captcha['id']}, '/api/auth/login/', owner_client)
        self.assertTrue(challenge.json()['device_required'])
        code = re.search(r'[0-9]{6}', mail.outbox[-1].body).group()
        self.assertTrue(self.post({'code': code}, '/api/auth/device/', owner_client).json()['user']['is_superuser'])
        self_short = owner_client.patch(f'{USERS}{self.owner.pk}/',
                                        {'username': self.owner.username, 'email': self.owner.email, 'active': True, 'role': 'superadmin', 'password': '123456'},
                                        content_type='application/json')
        self.assertEqual(self_short.status_code, 200, self_short.content)
        self.assertEqual(owner_client.get(USERS).status_code, 200)
        keep = owner_client.patch(f'{USERS}{self.owner.pk}/', {'username': 'owner', 'password': ''},
                                  content_type='application/json')
        self.assertEqual(keep.status_code, 200)
        self.owner.refresh_from_db()
        self.assertTrue(self.owner.check_password('123456'))
        self_clear = owner_client.patch(f'{USERS}{self.owner.pk}/',
                                        {'username': self.owner.username, 'email': self.owner.email, 'active': True, 'role': 'superadmin', 'password': '', 'clear_password': True},
                                        content_type='application/json')
        self.assertEqual(self_clear.status_code, 403)

        # Superuser sets short password on admin peer
        ok_peer = owner_client.patch(f'{USERS}{self.peer.pk}/',
                                     {'username': self.peer.username, 'email': '', 'active': True, 'role': 'admin', 'password': '123'},
                                     content_type='application/json')
        self.assertEqual(ok_peer.status_code, 200, ok_peer.content)
        self.peer.refresh_from_db()
        self.assertTrue(self.peer.check_password('123'))

        # Superuser sets empty password on member via clear_password=True, and creates new user with empty password
        ok_clear = owner_client.patch(f'{USERS}{self.member.pk}/',
                                      {'username': self.member.username, 'email': '', 'active': True, 'role': 'user', 'password': '', 'clear_password': True},
                                      content_type='application/json')
        self.assertEqual(ok_clear.status_code, 200, ok_clear.content)
        self.member.refresh_from_db()
        self.assertTrue(self.member.check_password(''))

        ok_new_empty = owner_client.post(USERS, {'username': 'empty_user', 'email': '', 'active': True, 'role': 'user', 'password': ''},
                                         content_type='application/json')
        self.assertEqual(ok_new_empty.status_code, 201, ok_new_empty.content)

        # Passwordless login works ONLY for empty-password user; normal user still fails with empty password
        anon = Client()
        with patch('xyserver.views.consume_captcha', return_value=None):
            good = anon.post('/api/auth/login/', {'username': 'empty_user', 'password': '', 'captcha': 'TEST'},
                             content_type='application/json')
            self.assertEqual(good.status_code, 200, good.content)
            anon2 = Client()
            bad = anon2.post('/api/auth/login/', {'username': self.peer.username, 'password': '', 'captcha': 'TEST'},
                             content_type='application/json')
            self.assertEqual(bad.status_code, 401)
            ok_short_login = anon2.post('/api/auth/login/', {'username': self.peer.username, 'password': '123', 'captcha': 'TEST'},
                                        content_type='application/json')
            self.assertEqual(ok_short_login.status_code, 200, ok_short_login.content)

    def test_admin_submission_and_shared_upload_clear_single_and_batch(self):
        import tempfile
        from pathlib import Path
        from .models import Category, LearningItem, UploadSubmission
        from .learning import learning_path
        from .submissions import storage_path

        owner_client = Client()
        owner_client.force_login(self.owner)
        with tempfile.TemporaryDirectory() as tmpdir, override_settings(RUNTIME_ROOT=Path(tmpdir)):
            cat = Category.objects.create(slug='tools', name='效率工具', visible=True)
            # Create 1 rejected, 1 pending, 1 approved submission
            rej = UploadSubmission.objects.create(uploader=self.member, uploader_name='member', category=cat,
                                                  category_name='效率工具', title='坏工具', description='d', version='1.0.0',
                                                  filename='bad.py', size=5, status='rejected', review_note='X')
            pend = UploadSubmission.objects.create(uploader=self.member, uploader_name='member', category=cat,
                                                   category_name='效率工具', title='待审工具', description='d', version='1.0.0',
                                                   filename='pend.py', size=5, status='pending')
            appr = UploadSubmission.objects.create(uploader=self.member, uploader_name='member', category=cat,
                                                   category_name='效率工具', title='好工具', description='d', version='1.0.0',
                                                   filename='good.py', size=11, status='pending')
            for sub, content in ((rej, b'bad01'), (pend, b'pnd01'), (appr, b'print("ok")')):
                p = storage_path(sub)
                p.parent.mkdir(parents=True, exist_ok=True)
                p.write_bytes(content)
            # Approve appr so it creates a published Resource
            ap_res = owner_client.patch(f'/api/admin/uploads/{appr.pk}/', {'status': 'approved', 'review_note': ''},
                                        content_type='application/json')
            self.assertEqual(ap_res.status_code, 200, ap_res.content)
            appr.refresh_from_db()
            pub_slug = appr.resource.slug

            # Single DELETE on rejected deletes DB row and disk blob
            del_rej = owner_client.delete(f'/api/admin/uploads/{rej.pk}/')
            self.assertEqual(del_rej.status_code, 200)
            self.assertEqual(del_rej.json()['mode'], 'deleted')
            self.assertFalse(UploadSubmission.objects.filter(pk=rej.pk).exists())
            self.assertFalse(storage_path(rej).exists())

            # Batch clear pending + approved: pending physically deleted, approved hidden while published download still 200!
            batch = owner_client.post('/api/admin/uploads/clear/', {'ids': [str(pend.pk), str(appr.pk)]},
                                      content_type='application/json')
            self.assertEqual(batch.status_code, 200, batch.content)
            self.assertEqual(batch.json(), {'cleared': 2, 'deleted': 1, 'hidden': 1})
            self.assertFalse(UploadSubmission.objects.filter(pk=pend.pk).exists())
            self.assertFalse(storage_path(pend).exists())
            self.assertTrue(UploadSubmission.objects.filter(pk=appr.pk).exists())
            self.assertTrue(storage_path(appr).exists())
            self.assertEqual(owner_client.get('/api/admin/uploads/?status=approved').json()['items'], [])
            dl = owner_client.get(f'/downloads/resources/{pub_slug}')
            self.assertEqual(dl.status_code, 200)
            self.assertEqual(b''.join(dl.streaming_content), b'print("ok")')

            # Shared uploads (LearningItem): rejected deleted, approved hidden while learning item stays active
            rej_l = LearningItem.objects.create(name='rej.txt', name_key='rej.txt', kind='file', owner=self.member,
                                                review_status='rejected', size=3)
            ok_l = LearningItem.objects.create(name='ok.txt', name_key='ok.txt', kind='file', owner=self.member,
                                               review_status='approved', size=3)
            for li in (rej_l, ok_l):
                lp = learning_path(li)
                lp.parent.mkdir(parents=True, exist_ok=True)
                lp.write_bytes(b'abc')
            s_batch = owner_client.post('/api/admin/shared-uploads/clear/',
                                        {'items': [{'kind': 'learning', 'id': str(rej_l.pk)}, {'kind': 'learning', 'id': str(ok_l.pk)}]},
                                        content_type='application/json')
            self.assertEqual(s_batch.status_code, 200, s_batch.content)
            self.assertEqual(s_batch.json(), {'cleared': 2, 'deleted': 1, 'hidden': 1})
            self.assertFalse(LearningItem.objects.filter(pk=rej_l.pk).exists())
            self.assertFalse(learning_path(rej_l).exists())
            self.assertTrue(LearningItem.objects.filter(pk=ok_l.pk).exists())
            self.assertEqual(owner_client.get('/api/admin/shared-uploads/?status=approved').json()['items'], [])

    def test_all_admin_table_sorting_endpoints(self):
        from .models import LearningItem
        owner_client = Client()
        owner_client.force_login(self.owner)
        # Users default order (no sort param) MUST be role desc: 超级管理员 -> 管理员 -> 普通用户
        default_roles = [u['role'] for u in owner_client.get(USERS).json()['items']]
        self.assertEqual(default_roles[0], 'superadmin')
        self.assertEqual(default_roles[-1], 'user')
        self.assertLess(default_roles.index('admin'), default_roles.index('user'))
        # Users role desc: 超级管理员 -> 管理员 -> 普通用户
        desc_roles = [u['role'] for u in owner_client.get(USERS, {'sort': 'role', 'direction': 'desc'}).json()['items']]
        self.assertEqual(desc_roles[0], 'superadmin')
        self.assertEqual(desc_roles[-1], 'user')
        self.assertLess(desc_roles.index('admin'), desc_roles.index('user'))
        asc_roles = [u['role'] for u in owner_client.get(USERS, {'sort': 'role', 'direction': 'asc'}).json()['items']]
        self.assertEqual(asc_roles[0], 'user')
        self.assertEqual(asc_roles[-1], 'superadmin')
        # Account & state & date sort all return 200
        for col in ('account', 'state', 'date'):
            for d in ('asc', 'desc'):
                self.assertEqual(owner_client.get(USERS, {'sort': col, 'direction': d}).status_code, 200)
        # Visits sort & r11 role/activity enrichment and filters
        now = timezone.now()
        SiteVisit.objects.create(day=timezone.localdate(now), interval=1, entered_at=now, account_id=self.owner.pk, username='zeta', ip='1.1.1.1', browser_key='aaa', session_key='111')
        SiteVisit.objects.create(day=timezone.localdate(now), interval=2, entered_at=now, account_id=self.member.pk, username='alpha', ip='2.2.2.2', browser_key='bbb', session_key='222')
        SiteVisit.objects.create(day=timezone.localdate(now), interval=3, entered_at=now, account_id=self.member.pk, username='alpha', ip='2.2.2.3', browser_key='ccc', session_key='333')
        SiteVisit.objects.create(day=timezone.localdate(now), interval=4, entered_at=now, account_id=None, username='ghost', ip='3.3.3.3', browser_key='ddd', session_key='444')
        v_asc = [r['username'] for r in owner_client.get('/api/admin/visits/', {'sort': 'username', 'direction': 'asc'}).json()['items']]
        v_desc = [r['username'] for r in owner_client.get('/api/admin/visits/', {'sort': 'username', 'direction': 'desc'}).json()['items']]
        self.assertEqual(v_asc, ['alpha', 'alpha', 'ghost', 'zeta'])
        self.assertEqual(v_desc, ['zeta', 'ghost', 'alpha', 'alpha'])
        v_role_desc = [r['role'] for r in owner_client.get('/api/admin/visits/', {'sort': 'role', 'direction': 'desc'}).json()['items']]
        self.assertEqual(v_role_desc, ['superadmin', 'user', 'user', 'removed'])
        v_role_asc = [r['role'] for r in owner_client.get('/api/admin/visits/', {'sort': 'role', 'direction': 'asc'}).json()['items']]
        self.assertEqual(v_role_asc, ['removed', 'user', 'user', 'superadmin'])
        v_act_desc = owner_client.get('/api/admin/visits/', {'sort': 'activity', 'direction': 'desc'}).json()['items']
        self.assertEqual((v_act_desc[0]['username'], v_act_desc[0]['visit_count'], v_act_desc[0]['device_count'], v_act_desc[0]['multi_device']), ('alpha', 2, 2, True))
        v_multi = owner_client.get('/api/admin/visits/', {'multi_device': '1'}).json()['items']
        self.assertTrue(v_multi and all(r['multi_device'] for r in v_multi))
        v_single = owner_client.get('/api/admin/visits/', {'multi_device': '0'}).json()['items']
        self.assertTrue(v_single and all(not r['multi_device'] for r in v_single))
        v_only_super = owner_client.get('/api/admin/visits/', {'role': 'superadmin'}).json()['items']
        self.assertEqual([r['username'] for r in v_only_super], ['zeta'])
        v_only_removed = owner_client.get('/api/admin/visits/', {'role': 'removed'}).json()['items']
        self.assertEqual([r['username'] for r in v_only_removed], ['ghost'])
        # Recycle sort
        LearningItem.objects.create(name='Z_doc.pdf', name_key='z_doc.pdf', kind='file', owner=self.owner,
                                    trashed_at=now, purge_at=now + timedelta(days=7))
        LearningItem.objects.create(name='A_doc.pdf', name_key='a_doc.pdf', kind='file', owner=self.owner,
                                    trashed_at=now, purge_at=now + timedelta(days=7))
        r_asc = [r['name'] for r in owner_client.get('/api/admin/recycle/', {'sort': 'name', 'direction': 'asc'}).json()['items']]
        r_desc = [r['name'] for r in owner_client.get('/api/admin/recycle/', {'sort': 'name', 'direction': 'desc'}).json()['items']]
        self.assertEqual(r_asc, ['A_doc.pdf', 'Z_doc.pdf'])
        self.assertEqual(r_desc, ['Z_doc.pdf', 'A_doc.pdf'])
        # Learning visibility sort
        LearningItem.objects.create(name='pub.pdf', name_key='pub.pdf', kind='file', owner=self.owner, audience='all')
        LearningItem.objects.create(name='adm.pdf', name_key='adm.pdf', kind='file', owner=self.owner, audience='admin')
        l_desc = [r['name'] for r in owner_client.get('/api/learning/', {'sort': 'visibility', 'direction': 'desc'}).json()['items']]
        self.assertEqual(l_desc[0], 'adm.pdf')
