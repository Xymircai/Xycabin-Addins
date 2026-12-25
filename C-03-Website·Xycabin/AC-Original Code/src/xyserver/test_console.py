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
        data={'token':preview['token'],'picked':picks,'password':'12345678'}
        self.assertEqual(self.post(data,EXCEL).json(),{'created':85,'updated':3,'skipped':32})
        self.assertEqual(self.post(data,EXCEL).status_code,400)
        u=User.objects.create_user('=1+1')
        exported=load_workbook(BytesIO(self.client.get(EXCEL,{'ids':u.pk}).content))
        self.assertEqual(exported.active['B2'].data_type,'s')

    def test_two_activation_sessions(self):
        console.temporary(self.member,'12345678')
        self.member.save()
        first,second=Client(),Client()
        for browser in [first,second]:
            with patch('xyserver.services.secrets',wraps=secrets) as rng:
                rng.choice.return_value='A'
                challenge=browser.get('/api/auth/captcha/',{'purpose':'login'}).json()
            login=self.post({'username':'member','password':'12345678','captcha':'AAAA','captcha_id':challenge['id']},
                            '/api/auth/login/',browser)
            self.assertTrue(login.json()['activation'])
            self.assertIsNone(browser.get('/api/auth/session/').json()['user'])
            self.assertEqual(browser.get('/api/visits/summary/').status_code,401)
        path='/api/auth/activate/'
        email='first@example.com'
        with patch('xyserver.mail_verification.mail_connection',return_value=(mail.get_connection(),'test@example.com')):
            self.assertEqual(self.post({'email':email,'send':True},path,first).status_code,200)
        code=re.search(r'[0-9]{6}',mail.outbox[-1].body).group()
        data={'email':email,'password':'strong-new','confirm':'strong-new','code':code}
        self.assertEqual(self.post({**data,'code':'bad'},path,first).status_code,400)
        self.assertEqual(self.post(data,path,first).status_code,200)
        self.assertEqual(self.post(data,path,second).status_code,400)
        self.member.refresh_from_db()
        self.assertTrue(self.member.email_verified and self.member.check_password('strong-new'))
        self.assertFalse(self.member.check_password('12345678'))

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
