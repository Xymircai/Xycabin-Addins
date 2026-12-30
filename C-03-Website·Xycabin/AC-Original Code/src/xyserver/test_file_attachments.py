"""Companion files share the complete parent policy and lifecycle."""
from contextlib import closing
from datetime import timedelta
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from django.contrib.auth.hashers import make_password
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, TestCase, override_settings
from django.utils import timezone

from . import file_attachments as fa, recycle, release_assets, resource_index
from .learning import insert_item
from .models import AuditEvent, Category, InvoiceDocument, Resource, SiteSettings, UploadSubmission, User
from .submissions import publish_submission, storage_path


class FileAttachmentTests(TestCase):
    formats = '/api/admin/submission-formats/'
    archive = '/downloads/library/learning/archive'

    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=StringIO())
        cls.admin = User.objects.create_user('att_admin', is_staff=True, is_superuser=True)
        cls.owner = User.objects.create_user('att_owner', first_name='上传者')
        cls.other = User.objects.create_user('att_reader')
        cls.limited = User.objects.create_user('att_visitor', is_staff=True, grants=['visits'])

    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.enterContext(override_settings(RUNTIME_ROOT=self.root))
        self.client.force_login(self.owner)
        self.folder = insert_item(self.owner, None, '课程')
        self.main = insert_item(self.owner, self.folder, '示例.txt', SimpleUploadedFile('示例.txt', b'hello'))
        self.main.review_status = 'approved'
        self.main.save()
        self.endpoint = f'/api/file-attachments/learning/{self.main.pk}/'

    def add(self, name='了解.md', data=b'# heading', *, url=None, code=201, **fields):
        result = self.client.post(url or self.endpoint, {**fields, 'file': SimpleUploadedFile(name, data)})
        self.assertEqual(result.status_code, code, result.content)
        return result.json()['item'] if code == 201 else None

    def listed(self):
        return self.client.get('/api/learning/', {'parent': self.folder.pk}).json()['items'][0]

    def head(self, url):
        with closing(self.client.head(url)) as response:
            self.assertEqual(response.status_code, 200)
            return response.headers

    def test_lifecycle_metadata_permission_audit(self):
        item = self.add(tag='入门', note='使用说明')
        self.assertEqual(item['preview'], 'markdown')
        self.assertEqual(self.listed()['attachments'][0]['person']['name'], '上传者')
        self.assertTrue(self.listed()['can_manage_attachments'])
        url = self.endpoint + item['id'] + '/'
        self.add(url=f'/api/file-attachments/learning/{self.folder.pk}/', code=404)
        self.add(url=f'/api/file-attachments/learning-folder/{self.folder.pk}/', code=404)
        self.assertEqual(Client().get(item['preview_url']).status_code, 401)
        self.assertEqual(Client().post(self.endpoint).status_code, 401)
        for user in (self.other, self.limited):
            self.client.force_login(user)
            self.assertFalse(self.listed()['can_manage_attachments'])
            self.add(code=403)
            self.assertEqual(self.client.patch(url, {'name': 'x'}, content_type='application/json').status_code, 403)
            self.assertEqual(self.client.delete(url).status_code, 403)
            self.assertEqual(b''.join(self.client.get(item['download_url']).streaming_content), b'# heading')
        self.client.force_login(self.admin)
        self.assertEqual(self.client.patch(url, {'name': '../x'}, content_type='application/json').status_code, 400)
        result = self.client.patch(url, {'name': '新名.txt'}, content_type='application/json').json()['item']
        self.assertEqual((result['preview'], result['note'], result['tag']), ('text', '使用说明', '入门'))
        with self.captureOnCommitCallbacks(execute=True):
            self.assertEqual(self.client.delete(url).status_code, 200)
            self.assertTrue(fa.blob(item['id']).exists())
        self.assertFalse(fa.blob(item['id']).exists())
        self.assertEqual(self.client.get(item['download_url']).status_code, 404)
        self.assertEqual(self.listed()['attachments'], [])
        self.assertEqual(set(AuditEvent.objects.filter(action__startswith='file_attachment.').values_list(
            'action', flat=True)), {'file_attachment.add', 'file_attachment.rename', 'file_attachment.delete'})

    def test_preview_signatures_range_and_safety(self):
        for name, data, mode, mime in [
            ('v.mp4', b'\0\0\0\x10ftypisom', 'video', 'video/mp4'),
            ('s.wav', b'RIFF----WAVEfmt ', 'audio', 'audio/wav'),
            ('i.png', b'\x89PNG\r\n\x1a\n', 'image', 'image/png'),
            ('x.pdf', b'%PDF-1.7', 'pdf', 'application/pdf'),
            ('i.js', b'document.cookie', 'text', 'text/plain; charset=utf-8'),
            ('a.md', b'<script>bad()</script>', 'markdown', 'text/plain; charset=utf-8'),
        ]:
            with self.subTest(name=name):
                entry = self.add(name, data)
                self.assertEqual(entry['preview'], mode)
                response = self.client.get(entry['preview_url'], HTTP_RANGE='bytes=2-5')
                self.assertEqual(response.status_code, 206)
                self.assertEqual(response['Content-Type'], mime)
                self.assertEqual(response['X-Frame-Options'], 'SAMEORIGIN')
                self.assertIn('no-store', response['Cache-Control'])
                self.assertEqual(response['X-Content-Type-Options'], 'nosniff')
                self.assertEqual(b''.join(response.streaming_content), data[2:6])
                self.head(entry['download_url'])
        for name in ['file', 'archive.exe', 'evil.svg', 'bad.pdf', 'evil.html.png', 'text.js.mp4', 'x.zip']:
            item = self.add(name, b'<script>bad()</script>')
            self.assertFalse(item['preview'])
            self.assertEqual(self.client.get(item['download_url'].replace('/downloads/', '/media/')).status_code, 404)
            self.assertIn('attachment', self.head(item['download_url'])['Content-Disposition'])
        edit = self.client.patch(self.endpoint + item['id'] + '/', {'name': 'a.pdf'}, content_type='application/json')
        self.assertFalse(edit.json()['item']['preview'])
        self.assertFalse(self.add('large.txt', b'x' * (2 * 1024**2 + 1))['preview'])

    def test_inherited_access_password_and_invoice(self):
        item = self.add()
        self.folder.download_password = make_password('secret')
        self.folder.save()
        self.add(code=423)
        self.assertEqual(self.client.delete(self.endpoint + item['id'] + '/').status_code, 423)
        self.client.force_login(self.other)
        params = {'item': self.main.pk, 'include_attachments': '1'}
        self.assertEqual(self.client.get(self.archive, params).status_code, 423)
        for url in [item['download_url'], item['preview_url']]:
            self.assertEqual(self.client.get(url).status_code, 423)
        access = f'/api/download-access/learning/{self.main.pk}/'
        self.assertEqual(self.client.post(access, {'password': 'secret'}, content_type='application/json').status_code, 200)
        self.head(item['download_url'])
        self.folder.audience = 'selected'
        self.folder.save()
        self.assertEqual(self.client.get(item['download_url']).status_code, 404)
        self.assertEqual(self.client.get(self.archive, params).status_code, 404)
        self.folder.permitted_users.add(self.other)
        self.head(item['preview_url'])
        InvoiceDocument.objects.create(folder=self.folder, published=f'file:{self.main.pk}', stage='pending')
        self.assertEqual(self.client.get(item['preview_url']).status_code, 403)
        self.assertEqual(self.client.get(self.archive, params).status_code, 403)

    def test_archive_directory_collisions_and_cleanup(self):
        self.add('a.md', b'first')
        item = self.add('a.md', b'second')
        insert_item(self.owner, self.folder, '示例-附件')
        for params, path in [({'item': self.main.pk, 'include_attachments': 1}, '示例-附件/'),
                             ({'folder': self.folder.pk}, '课程/示例-附件 (2)/')]:
            plan = self.client.get(self.archive, dict(params, inspect=1)).json()
            self.assertEqual(plan['files'], 3)
            raw = b''.join(self.client.get(self.archive, params).streaming_content)
            self.assertEqual(plan['bytes'], len(raw))
            with ZipFile(BytesIO(raw)) as z:
                self.assertEqual(z.read(path + 'a.md'), b'first')
                self.assertEqual(z.read(path + 'a (2).md'), b'second')
        self.assertEqual(b''.join(self.client.get(f'/downloads/learning/{self.main.pk}').streaming_content), b'hello')
        rows, sizes, _ = resource_index.build_index()
        self.assertEqual(sizes['learning'], 16)
        self.assertEqual([r['trail'] for r in rows if r['status'] == '文件附件'], [['启学指南', '课程']] * 2)
        recycle.trash(self.main, self.owner)
        self.assertEqual(self.client.get(item['download_url']).status_code, 404)
        self.assertEqual(resource_index.build_index()[1]['learning'], 0)
        recycle.restore(self.main)
        self.head(item['download_url'])
        recycle.trash(self.main, self.owner)
        with self.captureOnCommitCallbacks(execute=True):
            self.assertTrue(recycle.purge_learning_item(self.main.pk, timezone.now() + timedelta(days=366)))
        self.assertFalse(list((self.root / 'file-attachments').iterdir()))
        self.assertFalse(SiteSettings.objects.filter(key__startswith='fidx:').exists())

    def test_resource_author_and_archive(self):
        cat = Category.objects.get(slug='skills')
        upload = UploadSubmission.objects.create(uploader=self.owner, uploader_name=self.other.username, category=cat,
            filename='工具.zip', title='示例', version='1.0.0', size=2, status='approved')
        storage_path(upload).parent.mkdir(exist_ok=True)
        storage_path(upload).write_bytes(b'PK')
        row = publish_submission(upload, cat)
        upload.resource = row
        upload.save()
        url = '/api/file-attachments/resource/' + row.slug + '/'
        item = self.add(url=url)
        listed = self.client.get('/api/catalog/skills/').json()['items']
        result = next(x for x in listed if x.get('resource') == row.slug)
        self.assertTrue(result['can_manage_attachments'])
        self.assertEqual(result['attachments'][0]['id'], item['id'])
        self.client.force_login(self.other)
        self.add(url=url, code=403)
        archive = '/downloads/library/skills/archive'
        params = {'item': 'resource-' + row.slug, 'include_attachments': 1}
        with ZipFile(BytesIO(b''.join(self.client.get(archive, params).streaming_content))) as z:
            self.assertEqual(z.read('工具.zip'), b'PK')
            self.assertEqual(z.read('工具-附件/了解.md'), b'# heading')
        self.client.force_login(self.admin)
        self.add(url=url)
        admin_rows = self.client.get('/api/admin/resources/').json()['items']
        self.assertEqual(len(next(x for x in admin_rows if x['id'] == row.slug)['attachments']), 2)
        row.visible = False
        row.save()
        self.client.force_login(self.owner)
        self.assertEqual(self.client.get(item['download_url']).status_code, 404)
        self.add(url=url, code=404)
        recycle.trash(row, self.admin)
        with self.captureOnCommitCallbacks(execute=True):
            self.assertTrue(recycle.purge_resource(row.pk, timezone.now() + timedelta(days=366)))
        self.assertFalse(fa.blob(item['id']).exists())

    def test_release_owner_is_current_version_uploader_not_last_event_actor(self):
        for actor, version in [(self.owner, '1.0.2'), (self.other, '1.0.1')]:
            release_assets.replace_release('word', SimpleUploadedFile('word.exe', version.encode()), version, actor)
        url = '/api/file-attachments/resource/word/'
        self.client.force_login(self.other)
        self.add(url=url, code=403)
        self.client.force_login(self.owner)
        self.add(url=url)
        with ZipFile(BytesIO(b''.join(self.client.get('/downloads/library/addins/archive',
                {'item': 'resource-word', 'include_attachments': 1}).streaming_content))) as z:
            self.assertEqual(z.read('word.exe'), b'1.0.2')
            self.assertEqual(z.read('word-附件/了解.md'), b'# heading')
        legacy = release_assets.registry()
        legacy['word'].pop('uploader_id')
        SiteSettings.objects.filter(key=release_assets.REGISTRY_KEY).update(data=legacy)
        self.add(url=url, code=403)
        self.client.force_login(self.admin)
        self.add(url=url)

    def test_custom_library_external_link_and_visibility(self):
        self.client.force_login(self.admin)
        category = Category.objects.create(slug='shared', name='共享库')
        resource = Resource.objects.create(slug='example', category=category,
            data=dict(name='外链资料', guides=[], filename='资料.zip', download_url='https://example.com/share'))
        item = self.add(url='/api/file-attachments/resource/example/')
        self.client.force_login(self.other)
        row = self.client.get('/api/catalog/shared/').json()['items'][0]
        self.assertEqual(row['attachments'][0]['name'], '了解.md')
        params = {'item': row['id'], 'include_attachments': 1}
        url = '/downloads/library/shared/archive'
        plan = self.client.get(url, dict(params, inspect=1)).json()
        self.assertEqual(plan['external'], [{'name': '外链资料', 'url': '/downloads/resources/example'}])
        self.assertEqual(plan['files'], 1)
        with ZipFile(BytesIO(b''.join(self.client.get(url, params).streaming_content))) as z:
            self.assertEqual(z.namelist(), ['资料-附件/了解.md'])
        rows, sizes, _ = resource_index.build_index()
        self.assertEqual(sizes['shared'], len(b'# heading'))
        self.assertEqual(next(r['trail'] for r in rows if r['category'] == 'shared'), ['共享库'])
        resource.download_password = make_password('secret')
        resource.save()
        self.assertEqual(self.client.get(item['download_url']).status_code, 423)
        self.assertEqual(self.client.get(url, params).status_code, 423)
        category.visible = False
        category.save()
        self.assertEqual(self.client.get(item['download_url']).status_code, 404)
        self.assertEqual(self.client.get(url, params).status_code, 404)

    def test_page_attachment_queries_do_not_scale_with_file_count(self):
        self.add()
        items = [{'id': str(self.main.pk), 'owner_id': self.owner.pk}]
        for i in range(10):
            obj = insert_item(self.owner, self.folder, f'{i}.txt', SimpleUploadedFile('a.txt', b'ok'))
            self.add(url=f'/api/file-attachments/learning/{obj.pk}/')
            items.append({'id': str(obj.pk), 'owner_id': self.owner.pk})
        with self.assertNumQueries(4):
            fa.enrich(items, self.owner)
        self.assertTrue(all(row['attachments'][0]['person']['name'] == '上传者' for row in items))

    def test_limits_are_independent_and_legacy_clients_preserve_limit(self):
        self.client.force_login(self.admin)
        formats = self.client.get(self.formats).json()['item']
        self.assertEqual(formats.pop('attachment_max_mb'), 250)
        for value in [True, -1, '1', 5.5, None, 1, 0]:
            res = self.client.patch(self.formats, dict(formats, attachment_max_mb=value), content_type='application/json')
            if type(value) is not int or value < 0:
                self.assertEqual(res.status_code, 400)
                continue
            self.assertEqual(res.json()['item']['attachment_max_mb'], value)
            self.client.patch(self.formats, formats, content_type='application/json')
            self.assertEqual(self.listed()['attachment_max_mb'], value)
            self.add('data.any', b'x' * (1024**2 + 1), code=400 if value else 201)
        self.add(tag='x' * 33, code=400)
        self.add(note='x' * 301, code=400)
        self.add(data=b'', code=400)

    def test_failed_index_write_releases_blob(self):
        with patch.object(AuditEvent.objects, 'create', side_effect=RuntimeError('test failure')):
            with self.assertRaises(RuntimeError):
                self.add()
        self.assertFalse(list((self.root / 'file-attachments').iterdir()))
        self.assertFalse(SiteSettings.objects.filter(key__startswith='fidx:').exists())
