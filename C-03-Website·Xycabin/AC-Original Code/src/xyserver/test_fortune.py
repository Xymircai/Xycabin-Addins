from datetime import date, timedelta
from random import Random
from unittest.mock import patch
from uuid import uuid4

from django.test import Client, TestCase

from . import daily, almanac, life
from .models import LifeRoute, LifeAction, User

BASE = '/api/daybook/'
LIFE = BASE+'life/'
PERIOD = BASE+'period/?period=week&offset=480'
PROFILE = BASE+'reading/'


class FortuneTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user('fortune')
        self.client.force_login(self.user)
        self.second = Client()
        self.second.force_login(self.user)

    def send(self, url=LIFE, method='post', client=None, **data):
        if url == LIFE:
            data.setdefault('token',uuid4().hex)
        return getattr(client or self.client,method)(url, data, content_type='application/json')

    def test_privacy(self):
        self.assertFalse(self.client.get(PERIOD).json()['configured'])
        self.assertEqual(self.send(PERIOD, personal=True).status_code,400)
        self.send(PROFILE,birthday='1992-01-13')
        with patch('xyserver.daily.reading',side_effect=AssertionError):
            base = self.client.get(PERIOD).json()
        self.assertFalse(base['personal'])
        enabled = self.send(PERIOD,personal=True).json()
        self.assertTrue(enabled['personal'])
        self.assertNotEqual(base['title'],enabled['title'])
        self.assertEqual(self.second.get(PERIOD).json(),enabled)
        self.assertNotIn('1992',str(enabled))
        self.assertEqual(self.send(PERIOD,personal=False).json(),base)
        self.send(PERIOD, personal=True)
        self.client.delete(PROFILE)
        self.assertFalse(self.second.get(PERIOD).json()['personal'])
        self.send(PROFILE,pillars='甲子乙丑甲子乙丑')
        self.assertFalse(self.client.get(PERIOD).json()['personal'])

    def test_calendar(self):
        for d in (date(2024,2,29),date(2025,2,28),date(2023,12,31),date(2024,1,1),date(2026,5,21)):
            for period in ('week','month'):
                data = almanac.build(d,period)
                points = data['points']
                self.assertTrue(points[data['current']]['start']<=d<=points[data['current']]['end'])
                self.assertEqual(len(points),7 if period=='week' else 3)
                self.assertEqual(len(data['signs']),6)
                self.assertEqual(points[-1]['end'],data['end'])
                self.assertEqual(data['signs'],almanac.build(data['end'],period)['signs'])
                self.assertNotEqual(data['title'],almanac.build(data['end']+timedelta(days=1),period)['title'])
        for offset in ('-721','841','a'):
            self.assertEqual(self.client.get(PERIOD.replace('480',offset)).status_code,400)

    def test_daily_pool(self):
        self.send(PROFILE,birthday='1992-01-13')
        answers = []
        for i in range(30):
            with patch.object(daily,'local_day',return_value=date(2026,4,1)+timedelta(days=i)):
                answers.append(daily.reading(self.user,480)['advice'])
        self.assertEqual(len(set(answers)),30)
        with patch.object(daily,'local_day',return_value=date(2026,1,13)):
            self.assertEqual(daily.reading(self.user,480)['title'],'生日快乐')

    def test_retry_fork_delete(self):
        key=uuid4().hex
        start=dict(token=key,op='start',mode='normal',wishes=[0,1,6],note='给未来 <b>不解析</b>')
        row=self.send(**start).json()
        self.assertNotIn('给未来',LifeRoute.objects.get().payload)
        self.assertEqual(row,self.send(client=self.second,**start).json())
        click=dict(op='choose',token=uuid4().hex,id=row['id'],index=0,pick=0)
        a=self.send(**click).json()
        self.assertEqual(self.send(**click).json(),a)
        b=self.send(client=self.second,**dict(click,pick=1,token=uuid4().hex)).json()
        self.assertNotEqual(a['id'],b['id'])
        self.assertNotEqual(a['now']['text'],b['now']['text'])
        self.assertEqual(self.second.get(LIFE+'?id='+a['id']).json(),a)
        self.send(method='delete',id=a['id'])
        self.assertEqual(self.send(**click).status_code,400)
        self.assertEqual(self.send(**start).status_code,400)
        self.client.delete(PROFILE)
        self.assertEqual(self.second.get(LIFE+'?id='+b['id']).json(),b)
        self.user.delete()
        self.assertFalse(LifeRoute.objects.exists())
        self.assertFalse(LifeAction.objects.exists())

    def test_permissions(self):
        row=self.send(op='start',mode='deep',wishes=[3]).json()
        self.second.force_login(User.objects.create_user('outsider',is_staff=True))
        for url in (PERIOD,LIFE):
            self.assertEqual(Client().get(url).status_code,401)
            strict=Client(enforce_csrf_checks=True)
            strict.force_login(self.user)
            self.assertEqual(strict.post(url).status_code,403)
        self.assertEqual(self.second.get(LIFE).json()['count'],0)
        self.assertEqual(self.second.get(LIFE+'?id='+row['id']).status_code,400)
        self.assertEqual(self.send(client=self.second,op='choose',index=0,id=row['id'],pick=1).status_code,400)
        self.assertEqual(self.send(method='delete',client=self.second,id=row['id']).status_code,400)
        self.send(method='delete',client=self.second,all=True)
        self.assertEqual(self.client.get(LIFE).json()['count'],1)

    def test_bad_input(self):
        for values in ([],[0,0],[99],[True],['3'],None):
            self.assertEqual(self.send(op='start',wishes=values,mode='short').status_code,400)
        self.assertEqual(self.send(op='start',wishes=[0],mode='deep',note='字'*301).status_code,400)
        self.assertEqual(LifeAction.objects.count(),0)

    def test_replay_library(self):
        ends,seen = set(),set()
        for mode,(_,length,_) in life.MODES.items():
            for i in range(120):
                rng=Random(i)
                req=dict(mode=mode,wishes=[i%12,(i+1)%12,(i+4)%12])
                seed=rng.getrandbits(30)
                row=life.start(req,seed)
                compare=life.start(dict(req,note='想养猫'),seed)
                self.assertEqual(row['now'],compare['now'])
                for step in range(length):
                    node=row['now']
                    self.assertIn(len(node['options']),[2,3])
                    pick=i//12 if i<24 else rng.randrange(len(node['options']))
                    row,_=life.choose(row,step,pick)
                    compare,_=life.choose(compare,step,pick)
                    self.assertEqual(row.get('now'),compare.get('now'))
                    seen.add(node['key'])
                self.assertEqual(len(set(x['key'] for x in row['steps'])),length)
                self.assertIn(row['steps'][0]['picked'],row['end']['letter'])
                self.assertNotIn('now',row)
                ends.add(row['end']['title'])
        self.assertEqual(len(ends),12)
        self.assertEqual(len(seen),84)

    def test_completed_branches(self):
        r=self.send(op='start',mode='short',wishes=[0,3]).json()
        for step in range(6):
            r=self.send(op='choose',id=r['id'],index=step,pick=0).json()
        self.assertEqual(r['title'],'沿海书车')
        b=self.send(op='choose',id=r['id'],index=1,pick=1).json()
        self.assertEqual(b['steps'][0],r['steps'][0])
        self.assertEqual(b['count'],2)
        self.assertEqual(self.second.get(LIFE+'?id='+r['id']).json(),r)
        self.send(method='delete',all=True)
        self.assertEqual(self.client.get(LIFE).json()['count'],0)
