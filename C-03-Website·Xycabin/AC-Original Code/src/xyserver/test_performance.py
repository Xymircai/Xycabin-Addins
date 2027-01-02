"""Budgets for repeat visits and data isolation. No timing assertions in CI."""
import io
from datetime import timedelta
from unittest.mock import patch

from django.core.management import call_command
from django.db import connection
from django.test import TestCase
from django.test.utils import CaptureQueriesContext
from django.utils import timezone

from . import services, visits
from .models import AuditEvent, Category, Resource, SiteVisit, User, VisitDay, VisitMark


class HomePerformanceTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.member = User.objects.create_user('performance')

    def setUp(self):
        self.client.force_login(self.member)

    def test_repeat_page_has_no_write_and_bounded_queries(self):
        self.client.get('/')
        with CaptureQueriesContext(connection) as queries:
            response = self.client.get('/')
        self.assertEqual(response.status_code, 200)
        sql = [row['sql'] for row in queries]
        self.assertLessEqual(len(sql), 15, sql)
        for model in (AuditEvent, services.SiteSettings):
            self.assertEqual(sum(model._meta.db_table in statement for statement in sql), 1, sql)
        self.assertFalse(any(statement.startswith(('INSERT', 'UPDATE', 'DELETE')) for statement in sql))
        self.assertContains(response, 'id="site-bootstrap"')
        self.assertIn('no-store', response['Cache-Control'])

    def test_template_never_reuses_account_or_role(self):
        admin = User.objects.create_user('perf_admin', is_staff=True, first_name='<Admin>')
        self.client.force_login(admin)
        self.assertContains(self.client.get('/'), 'class="account-name">&lt;Admin&gt;</span>')
        self.client.force_login(self.member)
        response = self.client.get('/')
        self.assertNotContains(response, '&lt;Admin&gt;')
        self.assertContains(response, 'data-role="user"')
        self.assertContains(response, 'class="account-name">performance</span>')

    def test_combined_session_preserves_contract(self):
        endpoint = '/api/auth/session/'
        plain = self.client.get(endpoint).json()
        combined = self.client.get(endpoint + '?music=1').json()
        self.assertEqual(plain['user'], combined['user'])
        self.assertNotIn('music_defaults', plain)
        self.assertEqual(combined['music_defaults'], self.client.get('/api/music/preferences/').json())
        self.client.logout()
        self.assertNotIn('music_defaults', self.client.get(endpoint + '?music=1').json())

    def test_edited_resources_match_detail_and_are_not_cached_across_requests(self):
        resource = Resource.objects.get(slug='word')
        category = Category.objects.get(slug='addins')
        for action in ('category.update', 'resource.content.update', 'resource.update'):
            AuditEvent.objects.create(target=resource.slug, action=action)
            AuditEvent.objects.create(target=category.slug, action=action)
            edits = services.catalog_edits(services.defaults())
            self.assertEqual(services.resource_data(resource, public=True),
                             services.resource_data(resource, public=True, edits=edits))
            self.assertEqual(services.category_data(category), services.category_data(category, edits=edits))
        resource.audience = resource.Audience.SELECTED
        resource.save()
        self.assertNotIn('word', services.public_site(user=self.member)['downloads'])
        resource.permitted_users.add(self.member)
        self.assertIn('word', services.public_site(user=self.member)['downloads'])
        self.assertNotIn('word', services.public_site(user=User.objects.create_user('other'))['downloads'])

    def test_static_tutorials_are_immutable_and_rechecked(self):
        def listing(root, resource):
            resource['guides'][0]['tutorials'] = [{'kind': 'image', 'src': '/test.png'}]
        resource = {'id': 'probe', 'category': 'tools', 'guides': [{'id': '01', 'title': 'A'}]}
        with patch.object(services, 'attach_tutorials', side_effect=listing) as lookup, \
                patch.object(services, 'monotonic', side_effect=[0, 29, 30]):
            services.attach_catalog_tutorials(resource)
            guide = resource['guides'][0]
            guide['tutorials'][0]['src'] = 'changed'
            guide['title'] = 'B'
            services.attach_catalog_tutorials(resource)
            self.assertEqual(guide['tutorials'], [{'kind': 'image', 'src': '/test.png', 'alt': 'B'}])
            self.assertEqual(lookup.call_count, 1)
            services.attach_catalog_tutorials(resource)
            self.assertEqual(lookup.call_count, 2)

    def test_expired_mark_renewal_without_global_cleanup(self):
        now = timezone.localtime().replace(hour=23, minute=55)
        VisitMark.objects.create(key='unrelated', expires=0)
        self.assertTrue(visits.record_visit(now, 's', 'b', username='member'))
        self.assertFalse(visits.record_visit(now, 's', 'b', username='member'))
        self.assertTrue(visits.record_visit(now + timedelta(minutes=10), 's', 'b', username='member'))
        self.assertTrue(visits.record_visit(now + timedelta(minutes=11), 's2', 'b', username='member'))
        self.assertTrue(VisitMark.objects.filter(key='unrelated').exists())
        self.assertEqual(SiteVisit.objects.count(), 3)
        self.assertEqual(list(VisitDay.objects.order_by('day').values_list('visits', 'browsers')), [(1, 1), (2, 1)])

    def test_gate_budget_and_controls(self):
        self.client.logout()
        page = self.client.get('/')
        # Gate includes the LiquidGlass slide-to-enter control and 5-column 3D date reel,
        # while excluding the signed-in WebGL2 wave shader and workspace modules.
        self.assertLess(len(page.content), 160 * 1024)
        for token in ('#auth-dialog', '.auth-field', '.activation-dialog', 'id="login-form"',
                      'id="register-form"', 'id="reset-form"', 'id="gate-data"',
                      'createCabinGlassSlider(', 'createCabinDateReel('):
            self.assertContains(page, token)
        self.assertNotContains(page, 'id="site-data"')
        self.assertNotContains(page, 'createCabinAdmin(')
        self.assertNotContains(page, 'createCabinGlassSweep(')
        self.assertNotContains(page, '.cabin-row-menu')
        self.assertNotContains(page, '.footer-actions')
        self.assertContains(page, '@keyframes auth-wave')
