"""Regression tests for the shared activity console and web-only public trend."""
from types import SimpleNamespace
from unittest.mock import patch

from django.test import RequestFactory, TestCase, override_settings
from django.utils import timezone

from . import visits
from .models import BrowserAlias, SiteVisit, User, VisitDay, VisitMark

URL = '/api/admin/visits/'


@override_settings(PASSWORD_HASHERS=['django.contrib.auth.hashers.MD5PasswordHasher'])
class AddinVisitTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.owner = User.objects.create_superuser('test-owner')
        cls.admin = User.objects.create_user('test-manager', is_staff=True, grants=['visits'])
        cls.user = User.objects.create_user('test-user')

    def setUp(self):
        self.client.force_login(self.admin)
        self.request = RequestFactory().post('/', REMOTE_ADDR='192.0.2.44', HTTP_X_FORWARDED_FOR='192.0.2.33')

    def query(self, **filters):
        response = self.client.get(URL, filters)
        self.assertEqual(response.status_code, 200, response.content)
        return response.json()

    def launch(self, key='f', product='word', event='startup', user=None, name='向宇'):
        device = SimpleNamespace(
            machine_key=key * 64, device_name=name, client=product,
            version='1.0.8' if product == 'word' else '1.2.2', system='Windows 10.0',
        )
        return visits.record_addin(self.request, user or self.user, device, event)

    def web(self, session='session', key='a', user=None):
        user = user or self.user
        return visits.record_visit(timezone.now(), session, key * 64, username=user.username,
                                   account_id=user.pk, device='Windows · Edge', user_agent='UA')

    def test_login_and_startup_are_individual_but_not_public(self):
        empty = visits.summary({})
        self.assertTrue(self.launch(event='login'))
        self.assertTrue(self.launch())
        self.assertTrue(self.launch())
        self.assertFalse(self.launch(event='heartbeat'))
        self.assertFalse(VisitDay.objects.exists())
        self.assertFalse(VisitMark.objects.exists())
        self.assertEqual(visits.summary({}), empty)
        self.assertTrue(self.web())
        self.assertFalse(self.web())
        original = {p: visits.summary({'period': p}) for p in ('day', 'week', 'month', 'year')}
        self.assertEqual(original['day']['total'], 1)
        self.launch(product='excel')
        for period, summary in original.items():
            self.assertEqual(visits.summary({'period': period}), summary)
        rows = self.query(source='addin', client='word', device_name='宇')['items']
        self.assertCountEqual([r['event'] for r in rows], ['login', 'startup', 'startup'])
        self.assertEqual(len({r['session'] for r in rows}), 3)
        for row in rows:
            self.assertEqual(row['browser'], 'f' * 12)
            self.assertEqual(row['ip'], '192.0.2.44')
            self.assertEqual(row['device'], '向宇 · Windows')
            self.assertEqual(row['user_agent'], 'Windows 10.0')
            self.assertEqual(row['version'], '1.0.8')
        self.assertEqual(self.query(client='excel')['items'][0]['version'], '1.2.2')
        self.assertEqual(self.query(source='web', client='word')['total'], 0)
        for params in ({'client': 'wps'}, {'source': 'unknown'}, {'device_name': 'x' * 129}):
            self.assertEqual(self.client.get(URL, params).status_code, 400)

    def test_alias_follows_account_and_browser_only(self):
        self.web()
        self.web('other', user=self.admin)
        self.web('second', key='b')
        self.launch(key='a')
        self.assertFalse(self.query(device_name='工位')['items'])
        alias = BrowserAlias.objects.create(user=self.user, browser_key='a' * 64, alias='工位电脑')
        self.web('next')
        rows = self.query(device_name='工位', sort='device', multi_device='1')['items']
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(r['device'] == '工位电脑 · Windows · Edge' for r in rows))
        self.assertEqual(self.query(person=self.admin.pk)['items'][0]['device'], 'Windows · Edge')
        self.assertEqual(self.query(source='addin')['items'][0]['device'], '向宇 · Windows')
        alias.alias = '新别名'
        alias.save()
        self.assertEqual(self.query(device_name='工位')['total'], 0)
        self.assertEqual(self.query(device_name='新别名')['total'], 2)
        alias.delete()
        self.assertEqual(self.query(device_name='新别名')['total'], 0)

    def test_source_scopes_count_browsers_and_computers_separately(self):
        self.web()
        self.launch()
        self.launch(product='excel')
        self.assertEqual(self.query(multi_device='1')['total'], 0)
        self.assertEqual(self.query(multi_device='0')['total'], 3)
        self.launch(key='c', product='excel')
        for source, expected in [('web', (1, 1, 0, False)), ('addin', (3, 0, 2, True)), ('all', (4, 1, 2, True))]:
            rows = self.query(source=source, sort='activity')['items']
            self.assertEqual(len(rows), expected[0])
            for row in rows:
                self.assertEqual((row['visit_count'], row['browser_count'], row['computer_count'],
                                  row['multi_device']), expected)
        self.assertEqual(self.query(source='web', multi_device=1)['total'], 0)
        self.assertEqual(self.query(source='addin', sort='client', multi_device=1)['total'], 3)

    def test_owner_hidden_from_all_ordinary_admin_queries(self):
        self.launch(user=self.owner, name='private')
        self.launch(key='d', user=self.owner, name='private')
        self.launch()
        hidden = self.query(person=self.owner.pk)
        self.assertEqual(hidden['total'], 0)
        for query in ({'device_name': 'private'}, {'source': 'addin', 'multi_device': '1'},
                      {'client': 'word', 'person': self.owner.pk, 'sort': 'activity'}):
            self.assertEqual(self.query(**query), hidden)
        self.assertEqual(self.query(source='addin')['total'], 1)
        self.client.force_login(self.owner)
        self.assertEqual(self.query(source='addin', role='superadmin')['total'], 2)

    @patch.object(visits, 'DETAIL_LIMIT', 2)
    def test_mixed_pruning_only_marks_days_that_lost_web_entries(self):
        self.launch()
        self.web()
        self.launch()
        self.assertFalse(VisitDay.objects.get().trimmed)
        self.launch()
        self.assertTrue(VisitDay.objects.get().trimmed)
        self.assertEqual(SiteVisit.objects.count(), 2)
        summary = visits.summary({})
        self.assertEqual((summary['mode'], summary['total'], summary['peak']), ('aggregate', 1, 1))
