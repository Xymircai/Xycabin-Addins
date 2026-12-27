"""Online code split, browser caching and identity boundaries."""
import gzip
import hashlib
import io

from django.core.management import call_command
from django.test import TestCase

from . import site_bundles, views
from .models import User


class BundleTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.member = User.objects.create_user('sample_bundle_member')
        cls.staff = User.objects.create_user('sample_bundle_staff', is_staff=True)

    def setUp(self):
        self.client.force_login(self.member)
        self.page = views.delivery_parts()[0]
        _, self.assets = site_bundles.bundles(self.page)
        self.assertEqual(set(self.assets), {'food', 'travel', 'admin', 'core', 'style', 'library'})

    def test_only_code_is_cached(self):
        response = self.client.get('/')
        self.assertIn('no-store', response['Cache-Control'])
        self.assertContains(response, self.member.username)
        self.assertNotContains(response, self.staff.username)
        self.assertNotContains(response, "script-src 'unsafe-inline'")
        self.assertContains(response, 'id="site-bootstrap"')
        for key, asset in self.assets.items():
            self.assertContains(response, asset.integrity)
            self.assertContains(response, asset.url)
            self.assertEqual(asset.url.rsplit('/', 1)[1], hashlib.sha256(asset.content).hexdigest())
            self.assertNotIn(self.member.username.encode(), asset.content)
            self.assertNotIn(self.staff.username.encode(), asset.content)
            self.assertNotIn(b'id="site-data"', asset.content)
            self.assertNotIn(b'id="installer-assets"', asset.content)
            if key not in ('core', 'style'):
                self.assertNotIn(f'src="{asset.url}"', response.content.decode())
        for token in (b'const dishes=', b'const places=', b'/api/admin/rail-counts/'):
            self.assertNotIn(token, self.assets['core'].content)
        self.client.force_login(self.staff)
        page = self.client.get('/')
        self.assertNotContains(page, self.member.username)
        self.assertContains(page, self.staff.username)
        self.assertContains(page, self.assets['core'].url)
        self.assertContains(page, 'data-role="admin"')

    def test_library_and_configuration_split(self):
        response = self.client.get('/')
        self.assertEqual(response['X-AuditCabin-Architecture'], 'r25')
        self.assertNotIn(b'function cabinInvoiceDesk(doc,win,api)', self.assets['core'].content)
        self.assertIn(b'function invoiceHeaderFilters(', self.assets['library'].content)
        self.assertIn(b'function createCabinLearning(', self.assets['library'].content)
        self.assertNotIn(b'"icons":', response.content.split(b'id="site-data"')[1].split(b'</script>')[0])
        self.assertIn(b'"icons":', self.assets['core'].content)
        self.assertEqual(self.client.get(self.assets['library'].url).status_code, 200)

    def test_content_negotiation_and_revalidation(self):
        self.client.force_login(self.staff)
        for name, asset in self.assets.items():
            res = self.client.get(asset.url, HTTP_ACCEPT_ENCODING='br, gzip')
            self.assertEqual(res.status_code, 200)
            self.assertEqual(res['Content-Encoding'], 'gzip')
            self.assertEqual(gzip.decompress(res.content), asset.content)
            self.assertEqual(res['Content-Type'], asset.mime)
            self.assertIn('immutable', res['Cache-Control'])
            self.assertIn('private', res['Cache-Control'])
            self.assertIn('Cookie', res['Vary'])
            self.assertIn('Accept-Encoding', res['Vary'])
            head = self.client.head(asset.url, HTTP_ACCEPT_ENCODING='gzip')
            self.assertEqual(int(head['Content-Length']), len(res.content))
            self.assertEqual(head.content, b'')
            headers = dict(HTTP_IF_NONE_MATCH='W/' + res['ETag'])
            fresh = self.client.get(asset.url, HTTP_ACCEPT_ENCODING='gzip;q=1', **headers)
            self.assertEqual(fresh.status_code, 304)
            self.assertEqual(fresh.content, b'')
            identity = self.client.get(asset.url, HTTP_ACCEPT_ENCODING='gzip;q=0, identity', **headers)
            self.assertEqual(identity.content, asset.content)
            self.assertNotEqual(identity['ETag'], res['ETag'])

    def test_access_and_compatibility(self):
        self.assertEqual(self.client.get(self.assets['admin'].url).status_code, 404)
        core = self.assets['core'].url
        self.assertEqual(self.client.post(core).status_code, 405)
        self.assertEqual(self.client.get(core + '0').status_code, 404)
        inline = self.client.get('/?cabin_inline=1')
        self.assertContains(inline, 'function createCabinAdmin(')
        self.assertNotContains(inline, site_bundles.PREFIX)
        self.assertIn('no-store', inline['Cache-Control'])
        self.client.logout()
        self.assertContains(self.client.get('/'), 'id="login-gate"')
        self.assertNotContains(self.client.get('/'), site_bundles.PREFIX)
        for asset in self.assets.values():
            denied = self.client.get(asset.url, HTTP_IF_NONE_MATCH='*')
            self.assertEqual(denied.status_code, 404)
            self.assertIn('no-store', denied['Cache-Control'])

    def test_isolated_invalidation_and_unknown_release(self):
        source = self.page.replace('const dishes=`', 'const dishes=`new', 1)
        _, assets = site_bundles.compile_snapshot(source)
        changed = {key for key in assets if assets[key].url != self.assets[key].url}
        self.assertEqual(changed, {'food'})
        unknown = self.page.replace('function travelView(body)', 'function otherTool(body)', 1)
        with self.assertLogs('xyserver.site_bundles', level='WARNING'):
            self.assertEqual(site_bundles.bundles(unknown), (unknown, {}))
        with self.assertRaises(ValueError):
            site_bundles.compile_snapshot(self.page + '<script id="site-bootstrap"></script>')
