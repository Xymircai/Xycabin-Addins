"""Business files, version rotation, and independent download authorization."""
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import TestCase, override_settings

from . import music_library, release_assets, server_files
from .learning import learning_path
from .models import Category, LearningItem, Resource, SiteSettings, UploadSubmission, User
from .submissions import storage_path


class VersionDeskTests(TestCase):
    desk = '/api/admin/server-files/'
    release = '/api/admin/release-downloads/'

    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=StringIO())
        cls.owner = User.objects.create_user('test_root', is_staff=True, is_superuser=True)
        cls.publisher = User.objects.create_user('test_publish', is_staff=True, grants=['resources', 'publish'])
        cls.member = User.objects.create_user('test_member')

    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.enterContext(override_settings(RUNTIME_ROOT=self.root))
        self.client.force_login(self.owner)

    def post(self, op='index', **data):
        return self.client.post(self.desk, dict(data, op=op), content_type='application/json')

    def upload(self, version, body=None, slug='word', status=200, notes='发布说明', target=''):
        data = dict(version=version, release_notes=notes, target=target,
                    file=SimpleUploadedFile('fixture.zip', body or version.encode()))
        with self.captureOnCommitCallbacks(execute=True):
            response = self.client.post(self.release + slug + '/', data)
        self.assertEqual(response.status_code, status, response.content)
        return response.json().get('item')

    def releases(self, slug='word'):
        result = self.client.get(self.release).json()
        return next(v['versions'] for v in result['items'] if v['id'] == slug)

    def public(self):
        site = self.client.get('/api/bootstrap/').json()['public']
        return next(row for row in site['products'] if row['id'] == 'word')

    def test_authorized_all_five(self):
        self.client.force_login(self.publisher)
        for slug in release_assets.RELEASE_ASSETS:
            self.upload('1.0.0', slug=slug, notes='必填' if slug in ('word', 'excel') else '')
            self.assertEqual(self.releases(slug)[0]['version'], '1.0.0')
        self.upload('1.0.2', status=400, notes='')
        self.upload('1.0.2.1', status=400)
        for op in ('index', 'index_download', 'index_zip', 'index_preview'):
            self.assertEqual(self.post(op).status_code, 403)
        self.client.force_login(self.member)
        self.upload('2.0.0', status=403)
        self.assertEqual(self.client.delete(self.release+'word/').status_code, 403)

    def test_rotation_numeric_order_reuse_and_history(self):
        first = self.upload('1.2.1', b'same')
        self.upload('1.2.10')
        self.upload('1.2.9', b'same')
        self.upload('1.2.7')
        shared = release_assets.release_file('word', first)
        self.assertTrue(shared.exists())
        self.assertEqual([v['version'] for v in self.releases()], ['1.2.10', '1.2.9', '1.2.7'])
        self.upload('1.2.2', status=400)
        self.upload('1.2.9', b'new')
        self.assertFalse(shared.exists())
        self.assertEqual(len(list(self.root.rglob('fixture.zip'))), 3)
        self.assertIn('1.2.1', [v['version'] for v in self.public()['versions']])
        self.assertEqual(self.public()['download_version'], '1.2.10')
        self.assertEqual(self.client.get('/updates/word.json').json()['version'], '1.2.10')

    def test_existing_single_release_edits_deletes_and_stale_links(self):
        first = self.upload('1.0.0')
        first.pop('notes', None)
        SiteSettings.objects.filter(key=release_assets.REGISTRY_KEY).update(data={'word': first})
        self.assertEqual(len(self.public()['download_versions']), 1)
        self.upload('1.0.1')
        head, older = self.releases()
        old_url = self.public()['download_versions'][1]['url']
        self.assertEqual(b''.join(self.client.get(old_url).streaming_content), b'1.0.0')
        url = self.release + 'word/'
        self.assertEqual(self.client.patch(url, {'target': older['id'], 'release_notes': '新说明'},
                                           content_type='application/json').status_code, 200)
        self.assertEqual(self.public()['download_versions'][1]['notes'], '新说明')
        self.upload('1.0.0', target=older['id'], status=400)
        self.upload('1.0.0', b'modified', target=self.releases()[1]['id'])
        self.assertEqual(self.client.get(old_url).status_code, 404)
        with self.captureOnCommitCallbacks(execute=True):
            self.assertEqual(self.client.delete(url, {'target': head['id']}, content_type='application/json').status_code, 200)
        self.assertEqual(b''.join(self.client.get('/downloads/resources/word').streaming_content), b'modified')
        self.assertEqual(self.public()['download_version'], '1.0.0')
        self.assertIn('1.0.1', [v['version'] for v in self.public()['versions']])
        self.assertEqual(self.client.delete(url, {'target': self.releases()[0]['id']},
                                            content_type='application/json').status_code, 200)
        self.assertEqual(self.client.get('/downloads/resources/word').status_code, 404)

    def test_version_policy(self):
        self.upload('1.0.1')
        self.upload('1.0.2')
        item = self.public()['download_versions'][1]
        self.assertFalse({'sha256', 'path', 'uploader'} & item.keys())
        self.client.logout()
        self.assertEqual(self.client.get(item['url']).status_code, 401)
        self.client.force_login(self.member)
        Resource.objects.filter(slug='word').update(download_password='protected')
        self.assertEqual(self.client.get(item['url']).status_code, 423)
        Resource.objects.filter(slug='word').update(audience='admin')
        self.assertEqual(self.client.get(item['url']).status_code, 404)

    def test_index_hierarchy_pending_music_and_limits(self):
        self.enterContext(patch.object(server_files, 'exchange', side_effect=AssertionError('broker used')))
        folder = LearningItem.objects.create(kind='folder', name='手册', name_key='手册', owner=self.owner)
        demo = LearningItem.objects.create(kind='file', name='示例.txt', name_key='示例.txt', parent=folder)
        path = learning_path(demo)
        path.parent.mkdir()
        path.write_bytes(b'hello')
        pending = UploadSubmission.objects.create(uploader=self.member, uploader_name='投稿',
            category=Category.objects.get(slug='skills'), title='测试', filename='skill.zip', size=5)
        storage_path(pending).parent.mkdir()
        storage_path(pending).write_bytes(b'skill')
        music = dict(name='曲目', id='demo', file_key='a'*32, filename='demo.mp3', enabled=True)
        self.enterContext(patch.object(music_library, 'music_entries', return_value=[music]))
        track = music_library.music_path(music['file_key'])
        track.parent.mkdir()
        track.write_bytes(b'audio')
        self.upload('1.0.0')
        self.upload('1.0.1')
        result = self.post().json()
        self.assertEqual(len(result['categories']), 5)
        self.assertEqual(result['sizes']['learning'], 5)
        self.assertEqual(sum(x['status'] == '历史版本' for x in result['items']), 1)
        rows = {x['name']: x for x in result['items']}
        self.assertEqual(rows['skill.zip']['status'], '待审核')
        self.assertEqual(rows['demo.mp3']['category'], 'music')
        key = rows['示例.txt']['id']
        self.assertEqual(self.post('index_preview', ids=[key]).content, b'hello')
        self.assertEqual(b''.join(self.post('index_download', ids=[key]).streaming_content), b'hello')
        response = self.post('index_zip', ids=[key, rows['skill.zip']['id']])
        with ZipFile(BytesIO(b''.join(response.streaming_content))) as archive:
            self.assertEqual(archive.read('启学指南/手册/示例.txt'), b'hello')
            self.assertEqual(archive.read('Skill 仓库/skill.zip'), b'skill')
        for invalid in [[str(path)], [key, key], ['../'], [rows['手册']['id']]]:
            self.assertEqual(self.post('index_zip', ids=invalid).status_code, 400)
        path.write_bytes(b'modified')
        self.assertEqual(self.post('index_download', ids=[key]).status_code, 400)
        with path.open('wb') as stream:
            stream.truncate(8*1024**2+1)
        key = next(r['id'] for r in self.post().json()['items'] if r['name'] == '示例.txt')
        self.assertEqual(self.post('index_preview', ids=[key]).status_code, 400)

    def test_registered_packages_of_recycled_resource_are_never_orphans(self):
        from django.utils import timezone
        from . import resource_index
        from django.core.exceptions import ValidationError
        first = self.upload('1.0.0')
        self.upload('1.0.1')
        Resource.objects.filter(slug='word').update(trashed_at=timezone.now())
        self.assertFalse(any(r['status'] == '未上架旧包' for r in self.post().json()['items']))
        path = release_assets.release_file('word', first)
        # Even a stale index that missed the registry must recheck under lock.
        with patch.object(resource_index, 'registry', return_value={}):
            rows, _, sources = resource_index.build_index()
        entry = next(r for r in rows if r.get('path') == str(path))
        with self.assertRaises(ValidationError):
            resource_index.delete_unlisted(entry, sources[entry['id']])
        self.assertTrue(path.is_file())

    def test_index_delete_unlisted_only_and_guards(self):
        from .models import AuditEvent
        self.upload('1.1.9', b'active-excel', slug='excel')
        orphan_dir = self.root / 'release-downloads' / 'excel' / ('1' * 64)
        orphan_dir.mkdir(parents=True)
        orphan = orphan_dir / 'Excel_Iterate_Setup.exe'
        orphan.write_bytes(b'old-unlisted-binary')
        items = self.post().json()['items']
        active_row = next(r for r in items if r['status'] == '已发布' and r['title'] == 'Excel-Iterate')
        orphan_row = next(r for r in items if r['status'] == '未上架旧包')
        self.assertFalse(active_row['deletable'])
        self.assertTrue(orphan_row['deletable'])
        # Non-superuser cannot delete.
        self.client.force_login(self.publisher)
        self.assertEqual(self.post('index_delete', ids=[orphan_row['id']]).status_code, 403)
        self.assertTrue(orphan.exists())
        # Superuser cannot delete active/published packages via index_delete.
        self.client.force_login(self.owner)
        self.assertEqual(self.post('index_delete', ids=[active_row['id']]).status_code, 400)
        self.assertEqual(self.post('index_delete', ids=[orphan_row['id'], active_row['id']]).status_code, 400)
        # Fingerprint mismatch rejects deletion.
        orphan.write_bytes(b'changed-after-index')
        self.assertEqual(self.post('index_delete', ids=[orphan_row['id']]).status_code, 400)
        # Fresh index id deletes unlisted orphan cleanly and removes empty hash dir.
        orphan_row = next(r for r in self.post().json()['items'] if r['status'] == '未上架旧包')
        resp = self.post('index_delete', ids=[orphan_row['id']])
        self.assertEqual(resp.status_code, 200, resp.content)
        self.assertTrue(resp.json()['deleted'])
        self.assertFalse(orphan.exists())
        self.assertFalse(orphan_dir.exists())
        self.assertTrue(AuditEvent.objects.filter(action='server.files.index_delete', target='excel/Excel_Iterate_Setup.exe').exists())
        # Active package remains intact.
        self.assertEqual(b''.join(self.client.get('/downloads/resources/excel').streaming_content), b'active-excel')
