"""Integration checks for the public gate and community features."""
import io
from pathlib import Path
from tempfile import TemporaryDirectory

from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, TestCase, override_settings
from PIL import Image

from .models import LearningItem, Resource, SiteVisit, User, VisitDay
from .services import directory_groups
from django.core.exceptions import ValidationError


class CommunityTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.author = User.objects.create_user('author', first_name='初夏')
        cls.owner = User.objects.create_user('owner', is_superuser=True, is_staff=True)
        cls.peer = User.objects.create_user('peer', is_staff=True, grants=[])
        cls.link = dict(name='示例', group='新标签', badge='例', url='EXAMPLE.org:443', description='学习材料')

    def session(self, person=None):
        client = Client()
        if person:
            client.force_login(person)
        else:
            self.assertEqual(client.post('/api/guest/').status_code, 200)
        return client

    def test_visibility_and_guarded_actions(self):
        resource = Resource.objects.get(slug='excel')
        resource.audience = 'selected'
        resource.save()
        resource.permitted_users.add(self.author)
        folder = LearningItem.objects.create(name='隐藏', name_key='隐藏', kind='folder', audience='admin', owner=self.owner)
        LearningItem.objects.create(name='内部', name_key='内部', kind='file', parent=folder, owner=self.author)
        LearningItem.objects.create(name='待审', name_key='待审', kind='file', review_status='pending')
        shared = LearningItem.objects.create(name='公开.png', name_key='公开.png', kind='file', owner=self.author)
        self.assertEqual(self.client.get('/api/learning/').status_code, 401)
        guest = self.session()
        self.assertTrue(guest.session.get_expire_at_browser_close())
        self.assertNotIn('excel', guest.get('/api/bootstrap/').json()['public']['downloads'])
        self.assertIn('excel', self.session(self.author).get('/api/bootstrap/').json()['public']['downloads'])
        self.assertEqual(guest.get('/api/learning/', {'parent': folder.pk}).status_code, 404)
        data = guest.get('/api/learning/').json()
        self.assertEqual([x['name'] for x in data['items']], ['公开.png'])
        self.assertFalse(data['items'][0]['can_manage'])
        self.assertNotIn('invoice_policy', data)
        self.assertEqual(guest.get('/api/visits/summary/').status_code, 200)
        for path in ('/api/links/', '/api/uploads/', '/api/admin/visits/', '/api/daybook/reading/',
                     '/api/daybook/life/', '/api/daybook/period/', '/api/download-access/resource/word/',
                     '/downloads/resources/word', f'/media/learning/{shared.pk}', f'/downloads/learning/{shared.pk}'):
            self.assertEqual(guest.get(path).status_code, 401, path)
        for path in ('/api/avatar/', '/api/learning/', '/api/catalog/skills/', '/api/uploads/', '/api/links/'):
            self.assertEqual(guest.post(path).status_code, 401, path)
        self.assertIn(guest.post('/api/invoices/list/', {}, content_type='application/json').status_code, (401, 403))

    def test_guest_visit_deduplicates_after_login(self):
        self.client.get('/')
        self.assertFalse(SiteVisit.objects.exists())
        guest = self.session()
        for suffix in ('', '?cabin_inline=1'):
            page = guest.get('/' + suffix)
            self.assertContains(page, 'data-role="guest"')
            self.assertNotContains(page, 'id="login-gate"')
        self.assertEqual(SiteVisit.objects.get().username, '游客')
        guest.force_login(self.author)
        guest.get('/')
        self.assertEqual(VisitDay.objects.get().browsers, 1)
        self.assertEqual(SiteVisit.objects.values('browser_key').distinct().count(), 1)

    def test_submission_lifecycle(self):
        author, peer, reviewer = [self.session(user) for user in (self.author, self.peer, self.owner)]
        endpoint = '/api/links/'
        post = lambda account, **kwargs: account.post(endpoint, {**self.link, **kwargs}, content_type='application/json')
        first = post(author).json()
        self.assertEqual(first['item']['status'], 'pending')
        self.assertEqual(first['item']['url'], 'https://example.org/')
        self.assertNotIn('新标签', [g['name'] for g in first['groups']])
        self.assertEqual(post(peer, url='https://example.org/').status_code, 400)
        self.assertEqual(peer.get(endpoint+'?review=1').status_code, 403)
        self.assertFalse(peer.get(endpoint).json()['items'])
        self.assertEqual(reviewer.get('/api/admin/rail-counts/').json()['uploads'], 1)
        route = endpoint + first['item']['id'] + '/'
        self.assertEqual(peer.delete(route).status_code, 404)
        self.assertEqual(author.patch(route, {'status': 'approved'}, content_type='application/json').status_code, 403)
        self.assertEqual(author.delete(route).json()['item']['status'], 'withdrawn')
        self.assertEqual(author.delete(route).status_code, 409)
        route = endpoint + post(author).json()['item']['id'] + '/'
        self.assertEqual(reviewer.patch(route, {'status': 'rejected'}, content_type='application/json').status_code, 400)
        reviewer.patch(route, {'status': 'rejected', 'note': '请补充'}, content_type='application/json')
        self.assertEqual(author.get(endpoint).json()['items'][0]['note'], '请补充')
        route = endpoint + post(author).json()['item']['id'] + '/'
        result = reviewer.patch(route, dict(status='approved', group='学习资源', name='审核后'), content_type='application/json')
        self.assertEqual(result.json()['item']['name'], '审核后')
        public = self.session().get('/api/bootstrap/').json()['public']['web_directory']
        self.assertEqual(public[-1]['name'], '学习资源')
        self.assertEqual(public[-1]['links'][0]['badge'], '例')
        self.assertEqual(post(author).status_code, 400)
        self.assertEqual(post(reviewer, url='http://other.test').json()['item']['status'], 'approved')
        self.assertEqual(reviewer.get('/api/admin/rail-counts/').json()['uploads'], 0)

    def test_directory_validation_and_limits(self):
        links = [{**self.link, 'url': f'example.org/{i}'} for i in range(500)]
        self.assertEqual(len(directory_groups([dict(name='资料', links=links)])[0]['links']), 500)
        with self.assertRaises(ValidationError):
            directory_groups([dict(name='资料', links=links + [self.link])])
        for url in ('javascript:alert(1)', 'data:text/plain,hello', 'https://user@example.org',
                    'https://example.org:90000', 'ftp://example.org', 'https://bad name'):
            with self.assertRaises(ValidationError, msg=url):
                directory_groups([dict(name='资料', links=[{**self.link, 'url': url}])])

    def test_avatar_ownership_metadata_and_history(self):
        author = self.session(self.author)
        guest = self.session()
        LearningItem.objects.create(name='资料', name_key='资料', kind='folder', owner=self.author)
        def person():
            return guest.get('/api/learning/').json()['items'][0]['person']
        with TemporaryDirectory() as tmp, override_settings(RUNTIME_ROOT=Path(tmp)):
            self.assertEqual(author.post('/api/avatar/', {'account': self.owner.pk}).status_code, 403)
            self.assertEqual(author.post('/api/avatar/', {'account': self.author.pk,
                'avatar': SimpleUploadedFile('bad.png', b'bad')}).status_code, 400)
            buf = io.BytesIO()
            Image.new('RGB', (320, 270), 'blue').save(buf, 'JPEG', exif=b'Exif\x00\x00')
            data = author.post('/api/avatar/', {'account': self.author.pk,
                'avatar': SimpleUploadedFile('ok.jpg', buf.getvalue())}).json()
            url = data['user']['avatar']
            self.assertEqual(person(), dict(name='初夏', id=self.author.pk, avatar=url))
            response = guest.get(url)
            self.assertIn('immutable', response['Cache-Control'])
            image = Image.open(io.BytesIO(b''.join(response.streaming_content)))
            self.assertEqual(image.size, (256, 256))
            self.assertEqual(image.format, 'PNG')
            self.assertNotIn('exif', image.info)
            self.author.first_name = ''
            self.author.save()
            self.assertEqual(person()['name'], 'author')
            author.delete('/api/avatar/', {'account': self.author.pk}, content_type='application/json')
            self.assertFalse(person()['avatar'])
            self.assertEqual(guest.get(url).status_code, 404)
