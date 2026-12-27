from io import BytesIO
import json
from pathlib import Path
from zipfile import ZipFile
from tempfile import TemporaryDirectory
from datetime import timedelta

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, TestCase, override_settings
from django.utils import timezone

from .models import Category, FolderRule, LearningItem, Resource, SiteSettings, UploadSubmission, User
from .recycle import purge_expired


class LearningLibraryTests(TestCase):
    endpoint = '/api/learning/'

    @classmethod
    def setUpTestData(cls):
        cls.owner = User.objects.create_user('learning_author')
        cls.reader = User.objects.create_user('learning_reader')
        cls.admin = User.objects.create_user('learning_admin', is_staff=True)

    def setUp(self):
        storage = TemporaryDirectory()
        self.addCleanup(storage.cleanup)
        self.blobs = Path(storage.name) / 'learning'
        limits = override_settings(RUNTIME_ROOT=Path(storage.name), SUBMISSION_MAX_BYTES=1024)
        limits.enable()
        self.addCleanup(limits.disable)
        self.client = Client(enforce_csrf_checks=True)
        self.client.force_login(self.owner)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']

    def folder(self, name, parent=''):
        return self.client.post(self.endpoint, {'name': name, 'parent': parent}, content_type='application/json',
                                HTTP_X_CSRFTOKEN=self.csrf)

    def upload(self, name, content, folder='', **fields):
        data = {'parent': folder, 'file': SimpleUploadedFile(name, content), **fields}
        return self.client.post(self.endpoint, data, HTTP_X_CSRFTOKEN=self.csrf)

    def test_folder_totals_follow_visibility_moves_and_size_sort(self):
        root = self.folder('Z-folder').json()['item']['id']
        empty = self.folder('A-empty').json()['item']['id']
        child = self.folder('child', root).json()['item']['id']
        hidden = self.folder('hidden', child).json()['item']['id']
        self.upload('root.txt', b'1234', root)
        payload = self.upload('child.txt', b'123456', child).json()['item']['id']
        self.upload('hidden.txt', b'X' * 20, hidden)
        LearningItem.objects.filter(pk=hidden).update(audience='admin')
        LearningItem.objects.filter(kind='file').update(review_status='approved')
        reader = Client()
        reader.force_login(self.reader)
        admin = Client()
        admin.force_login(self.admin)
        sort = {'sort': 'size', 'direction': 'desc'}
        listed = reader.get(self.endpoint, sort).json()['items']
        self.assertEqual([(row['id'], row['size']) for row in listed], [(root, 10), (empty, 0)])
        self.assertEqual(admin.get(self.endpoint).json()['items'][1]['size'], 30)
        self.assertEqual(admin.post(f'{self.endpoint}{payload}/move/', {'parent': empty},
                                    content_type='application/json').status_code, 200)
        listed = reader.get(self.endpoint, sort).json()['items']
        self.assertEqual([(row['id'], row['size']) for row in listed], [(empty, 6), (root, 4)])
        self.assertEqual(admin.delete(f'{self.endpoint}{payload}/').status_code, 200)
        self.assertEqual(reader.get(self.endpoint, {'q': 'A-empty'}).json()['items'][0]['size'], 0)

    def test_uploads_accept_arbitrary_types_and_ignore_prior_size_limits(self):
        SiteSettings.objects.create(key='learning_upload_limit', data={'max_file_size_mb': 1})
        content = b'x' * (1024 * 1024 + 1)
        large = self.upload('sample.custom', content)
        self.assertEqual(large.status_code, 201)
        identity = large.json()['item']['id']
        response = self.client.get('/downloads/learning/' + identity)
        self.assertEqual(b''.join(response.streaming_content), content)
        response.close()
        self.assertEqual(self.upload('empty', b'').status_code, 201)
        self.assertNotIn('max_file_size', self.client.get(self.endpoint).json())
        self.assertEqual(self.client.get('/api/uploads/').json()['max_file_size'], 1024)

    def test_upload_metadata_is_required_only_for_exe_zip_and_md(self):
        cases = (('tool.exe', b'MZ'), ('pack.zip', b'PK'), ('guide.md', b'# Guide'))
        for name, content in cases:
            with self.subTest(missing=name):
                response = self.client.post(self.endpoint, {'parent': '', 'file': SimpleUploadedFile(name, content)},
                                            HTTP_X_CSRFTOKEN=self.csrf)
                self.assertEqual(response.status_code, 400, response.content)
        for name, content in cases:
            with self.subTest(complete=name):
                response = self.client.post(self.endpoint, {
                    'parent': '', 'file': SimpleUploadedFile(name, content), 'version': '1.0.0',
                    'index_number': 'A-01', 'description': '用于测试上传资料。'}, HTTP_X_CSRFTOKEN=self.csrf)
                self.assertEqual(response.status_code, 201, response.content)
                item = response.json()['item']
                self.assertEqual((item['version'], item['index_number'], item['description']),
                                 ('1.0.0', 'A-01', '用于测试上传资料。'))
        response = self.client.post(self.endpoint, {'parent': '', 'file': SimpleUploadedFile('notes.pdf', b'pdf')},
                                    HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(response.status_code, 201, response.content)
        item = response.json()['item']
        self.assertEqual((item['version'], item['index_number'], item['description']), ('', '', ''))

    def test_download_password_prefers_file_then_nearest_folder_and_revokes_old_grants(self):
        parent = self.folder('底稿').json()['item']['id']
        child = self.folder('借款', parent).json()['item']['id']
        sibling = self.upload('父级.txt', b'root', parent).json()['item']['id']
        file_id = self.upload('明细.png', b'file-bytes', child).json()['item']['id']
        admin = Client()
        admin.force_login(self.admin)
        for identity, password in ((parent, '123456'), (child, '456789'), (file_id, '8888888')):
            response = admin.patch(f'/api/admin/download-policy/learning/{identity}/', {'password': password},
                                   content_type='application/json')
            self.assertEqual(response.status_code, 200)
            self.assertNotIn(password, response.content.decode())
            self.assertEqual(response.json()['download_status'], 'direct')
        root = admin.get(self.endpoint).json()
        self.assertEqual(root['total'], 1)
        self.assertEqual(admin.get('/api/admin/resources/').json()['learning_root_count'], 1)
        self.assertEqual(root['items'][0]['download_status'], 'direct')
        inside = {item['id']: item for item in self.client.get(self.endpoint, {'parent': parent}).json()['items']}
        self.assertEqual(inside[sibling]['download_status'], 'inherited')
        self.assertEqual(inside[child]['download_status'], 'direct')
        download = f'/downloads/learning/{file_id}'
        unlock = f'/api/download-access/learning/{file_id}/'
        media = f'/media/learning/{file_id}'
        self.assertEqual(self.client.get(download, HTTP_RANGE='bytes=0-2').status_code, 423)
        self.assertEqual(self.client.head(download).status_code, 423)
        self.assertEqual(self.client.get(media).status_code, 423)

        def attempt(url, password):
            return self.client.post(url, {'password': password}, content_type='application/json',
                                    HTTP_X_CSRFTOKEN=self.csrf)

        self.assertEqual(attempt(unlock, '123456').status_code, 400)
        self.assertEqual(attempt(unlock, '456789').status_code, 400)
        self.assertEqual(attempt(unlock, '8888888').status_code, 200)
        response = self.client.get(download, HTTP_RANGE='bytes=0-2')
        self.assertEqual(response.status_code, 206)
        self.assertEqual(b''.join(response.streaming_content), b'fil')
        response.close()
        self.assertEqual(self.client.get(f'/downloads/learning/{sibling}').status_code, 423)

        def clear(identity):
            return admin.patch(f'/api/admin/download-policy/learning/{identity}/', {'password': ''},
                               content_type='application/json')

        self.assertEqual(clear(file_id).json()['download_status'], 'inherited')
        self.assertEqual(self.client.get(download).status_code, 423)
        self.assertEqual(attempt(unlock, '456789').status_code, 200)
        self.assertEqual(clear(child).status_code, 200)
        self.assertEqual(self.client.get(download).status_code, 423)
        self.assertEqual(attempt(unlock, '123456').status_code, 200)
        response = self.client.head(f'/downloads/learning/{sibling}')
        self.assertEqual(response.status_code, 200)
        response.close()

    def test_folder_visibility_filters_children_and_prevents_owner_reparenting(self):
        folder = self.folder('限制资料').json()['item']['id']
        identity = self.upload('私密资料.txt', b'test', folder).json()['item']['id']
        admin = Client()
        admin.force_login(self.admin)
        policy = f'/api/admin/download-policy/learning/{folder}/'
        set_access = {'audience': 'selected', 'users': [self.reader.username]}
        self.assertEqual(self.client.patch(policy, set_access, content_type='application/json',
                                           HTTP_X_CSRFTOKEN=self.csrf).status_code, 403)
        self.assertEqual(admin.patch(policy, set_access, content_type='application/json').status_code, 200)
        self.assertNotIn(folder, [item['id'] for item in self.client.get(self.endpoint).json()['items']])
        self.assertEqual(self.client.get(self.endpoint, {'parent': folder}).status_code, 404)
        self.assertEqual(self.client.get(f'/downloads/learning/{identity}').status_code, 404)
        reader = Client()
        reader.force_login(self.reader)
        self.assertEqual(reader.get(self.endpoint, {'parent': folder}).status_code, 200)
        self.assertEqual(reader.get(f'/downloads/learning/{identity}').status_code, 404)  # Pending review.
        LearningItem.objects.filter(pk=identity).update(review_status=UploadSubmission.Status.APPROVED)
        entry = reader.get(self.endpoint, {'parent': folder}).json()['items'][0]
        self.assertEqual(entry['id'], identity)
        self.assertEqual(entry['visibility_status'], 'inherited')
        self.assertNotIn('users', entry)
        self.assertEqual(self.client.post(f'{self.endpoint}{folder}/move/', {'parent': ''},
                                          content_type='application/json',
                                          HTTP_X_CSRFTOKEN=self.csrf).status_code, 403)

    def test_folders_search_and_share(self):
        self.assertEqual(Client().get(self.endpoint).status_code, 401)
        self.assertEqual(self.client.post(self.endpoint, {'name': 'blocked'}, content_type='application/json').status_code, 403)
        response = self.folder('资料')
        self.assertEqual(response.status_code, 201)
        folder = response.json()['item']['id']
        self.assertEqual(self.folder('资料').status_code, 409)
        self.assertEqual(self.folder('nested/name', folder).status_code, 400)
        self.assertEqual(self.folder('bad', 'invalid').status_code, 400)
        self.assertEqual(self.folder('bad', '00000000-0000-0000-0000-000000000001').status_code, 404)
        child = self.folder('WPS 教学', folder).json()['item']['id']
        self.assertEqual(self.folder('WPS 教学').status_code, 201)
        self.assertEqual(self.folder('wps 教学', folder).status_code, 409)
        reader = Client()
        reader.force_login(self.reader)
        result = reader.get(self.endpoint, {'parent': folder, 'q': 'wps'}).json()
        self.assertEqual(result['trail'], [{'id': folder, 'name': '资料'}])
        self.assertEqual([entry['id'] for entry in result['items']], [child])
        self.assertFalse(result['items'][0]['can_manage'])
        path = self.endpoint + child + '/'
        self.assertEqual(reader.delete(path).status_code, 403)
        self.assertEqual(self.client.delete(self.endpoint + folder + '/', HTTP_X_CSRFTOKEN=self.csrf).status_code, 409)
        admin = Client()
        admin.force_login(self.admin)
        self.assertEqual(admin.patch(path, {'name': '表格课程'}, content_type='application/json').status_code, 200)
        self.assertEqual(admin.delete(path).status_code, 200)
        self.assertEqual(admin.delete(self.endpoint + folder + '/').status_code, 200)
        self.assertFalse(LearningItem.active().filter(pk=folder).exists())
        restore = '/api/admin/recycle/learning/'
        self.assertEqual(admin.post(restore + child + '/restore/').status_code, 400)
        self.assertEqual(admin.post(restore + folder + '/restore/').status_code, 200)
        self.assertEqual(admin.post(restore + child + '/restore/').status_code, 200)
        self.assertEqual(reader.get(self.endpoint, {'parent': folder}).json()['items'][0]['name'], '表格课程')

    def test_sorting_and_groups_use_all_visible_files_before_pagination(self):
        stamp = timezone.now() - timedelta(days=3)
        for index in range(35):
            owner = self.owner if index % 2 else self.reader
            suffix = 'zip' if index % 2 else 'pdf'
            filename = f'材料 {index:02d}.{suffix}'
            LearningItem.objects.create(name=filename, name_key=filename, owner=owner,
                                        kind=LearningItem.Kind.FILE, size=index)
        LearningItem.objects.filter(name='材料 34.pdf').update(updated_at=stamp)
        path = self.endpoint
        page = self.client.get(path, {'sort': 'size', 'direction': 'desc'}).json()
        self.assertEqual((page['pages'], page['items'][0]['name']), (2, '材料 34.pdf'))
        self.assertEqual(self.client.get(path, {'sort': 'size', 'direction': 'desc', 'page': 2})
                         .json()['items'][-1]['size'], 0)
        for group, value in (('owner', self.reader.username), ('modified', timezone.localtime(stamp).date().isoformat()),
                             ('type', 'ZIP'), ('size', '1')):
            result = self.client.get(path, {'group': group, 'group_value': value, 'sort': 'modified'}).json()
            self.assertIn(value, {entry['group_key'] for entry in result['groups']})
            self.assertTrue(result['items'])
            self.assertTrue(all(item['group_key'] == value for item in result['items']))
        self.assertEqual(self.client.get(path, {'group': 'operation'}).status_code, 400)
        self.assertEqual(self.client.get(path, {'sort': 'name'}).json()['items'][0]['name'], '材料 00.pdf')
        edited = self.client.get(path, {'q': '33'}).json()['items'][0]
        renamed = self.client.patch(path + edited['id'] + '/', {'name': 'renamed.zip'},
                                    content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).json()['item']
        self.assertGreater(renamed['updated_at'], edited['updated_at'])

    def test_names_sort_alphabetically_for_latin_letters_and_pinyin(self):
        for name in ['资料', 'Bravo', '按钮', 'delta', '阿尔法']:
            self.assertEqual(self.folder(name).status_code, 201)
        result = self.client.get(self.endpoint, {'sort': 'name'}).json()
        ordered = ['阿尔法', '按钮', 'Bravo', 'delta', '资料']
        self.assertEqual([row['name'] for row in result['items']], ordered)
        result = self.client.get(self.endpoint, {'sort': 'name', 'direction': 'desc'}).json()
        self.assertEqual([row['name'] for row in result['items']], ordered[::-1])

    def test_nested_group_counts_include_other_pages(self):
        for index in range(33):
            self.assertEqual(self.upload(f'表格 {index:02d}.csv', b'a,b,c').status_code, 201)
        self.assertEqual(self.upload('报告.pdf', b'pdf').status_code, 201)
        owner = self.owner.username
        fields = ['owner', 'type', 'index']
        for page in (1, 2):
            result = self.client.get(self.endpoint, {'group': fields, 'page': page}).json()
            self.assertEqual(result['groups'], [{'group_key': owner, 'count': 34}])
            counts = {tuple(group['path']): group['count'] for group in result['group_counts']}
            self.assertEqual(counts[(owner, 'CSV')], 33)
            self.assertEqual(counts[(owner, 'CSV', '')], 33)
            self.assertEqual(result['items'][0]['group_path'], [owner, 'CSV', ''])
        grouped = self.client.get(self.endpoint, {'group': ['type', 'name'], 'group_value': 'PDF'}).json()
        self.assertEqual(grouped['group_counts'], [{'path': ['PDF', '报告.pdf'], 'count': 1}])
        names = self.client.get(self.endpoint, {'group': 'name', 'group_value': '报告.pdf'}).json()
        self.assertEqual(names['items'][0]['group_path'], ['报告.pdf'])
        self.assertEqual(self.client.get(self.endpoint, {'group': ['type', 'type']}).status_code, 400)

    def test_data_columns_sort_in_both_directions(self):
        first = self.upload('alpha.csv', b'123').json()['item']['id']
        second = self.upload('bravo.pdf', b'1').json()['item']['id']
        stamp = timezone.now() - timedelta(days=1)
        LearningItem.objects.filter(pk=first).update(index_number='10', owner=self.reader, updated_at=stamp,
                                                     review_status=UploadSubmission.Status.APPROVED)
        LearningItem.objects.filter(pk=second).update(index_number='2', updated_at=stamp + timedelta(hours=1))
        for field, ascending in (('index', [second, first]), ('name', [first, second]),
                                 ('modified', [first, second]), ('type', [first, second]),
                                 ('size', [second, first]), ('owner', [second, first])):
            for direction, expected in (('asc', ascending), ('desc', ascending[::-1])):
                with self.subTest(field=field, direction=direction):
                    result = self.client.get(self.endpoint, {'sort': field, 'direction': direction}).json()
                    self.assertEqual([item['id'] for item in result['items']], expected)

    def test_index_groups_and_subgroups_honor_individual_directions(self):
        for filename, index in [('a.csv', '2'), ('b.pdf', '2'), ('c.csv', '10'), ('d.csv', '9' * 64), ('e.csv', '')]:
            item = self.upload(filename, b'1').json()['item']
            LearningItem.objects.filter(pk=item['id']).update(index_number=index)
        result = self.client.get(self.endpoint, {'group': ['index', 'type'], 'group_order': ['asc', 'desc']}).json()
        self.assertEqual([group['group_key'] for group in result['groups']], ['2', '10', '9' * 64, ''])
        self.assertEqual([item['name'] for item in result['items']], ['b.pdf', 'a.csv', 'c.csv', 'd.csv', 'e.csv'])
        reversed_groups = self.client.get(self.endpoint, {'group': 'index', 'group_order': 'desc'}).json()
        self.assertEqual([group['group_key'] for group in reversed_groups['groups']], ['9' * 64, '10', '2', ''])
        self.assertEqual(self.client.get(self.endpoint, {'group': 'index', 'group_order': 'none'}).status_code, 400)

    def test_folders_precede_files_in_each_group_and_sort_alphabetically(self):
        stamp = (timezone.localtime() - timedelta(days=3)).replace(hour=12, minute=0, second=0, microsecond=0)
        self.folder('zulu')
        self.folder('阿尔法')
        self.upload('alpha.txt', b'newest')
        LearningItem.objects.update(updated_at=stamp)
        LearningItem.objects.filter(name='alpha.txt').update(updated_at=stamp + timedelta(seconds=1))
        expected = ['阿尔法', 'zulu', 'alpha.txt']

        for group in ('', 'modified', 'index'):
            result = self.client.get(self.endpoint, {'sort': 'modified', 'direction': 'desc', 'group': group}).json()
            self.assertEqual([entry['name'] for entry in result['items']], expected)
        result = self.client.get(self.endpoint, {'sort': 'name', 'direction': 'desc'}).json()
        self.assertEqual([entry['name'] for entry in result['items']], ['zulu', '阿尔法', 'alpha.txt'])

    def test_index_numbers_are_optional_editable_and_groupable(self):
        empty = self.folder('无编号').json()['item']
        folder = self.client.post(self.endpoint, {'name': '资料目录', 'index_number': ' A-01 '},
                                  content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).json()['item']
        file = self.upload('sample.txt', b'notes').json()['item']
        self.assertEqual(empty['index_number'], '')
        self.assertEqual(file['index_number'], '')
        self.assertEqual(folder['index_number'], 'A-01')
        path = self.endpoint + file['id'] + '/'

        def set_index(client, value):
            return client.patch(path, {'index_number': value}, content_type='application/json',
                                HTTP_X_CSRFTOKEN=self.csrf)

        reader = Client()
        reader.force_login(self.reader)
        self.assertEqual(set_index(reader, 'A-01').status_code, 403)
        self.assertEqual(set_index(self.client, 'X' * 65).status_code, 400)
        self.assertEqual(set_index(self.client, '1\n2').status_code, 400)
        edited = set_index(self.client, ' A-01 ').json()['item']
        self.assertEqual((edited['name'], edited['index_number']), ('sample.txt', 'A-01'))

        result = self.client.get(self.endpoint, {'group': 'index', 'group_value': 'A-01'}).json()
        self.assertEqual(result['groups'], [{'group_key': 'A-01', 'count': 2}, {'group_key': '', 'count': 1}])
        self.assertEqual([entry['id'] for entry in result['items']], [folder['id'], file['id']])
        admin = Client()
        admin.force_login(self.admin)
        self.assertEqual(set_index(admin, '').json()['item']['index_number'], '')
        result = self.client.get(self.endpoint, {'group': 'index', 'group_value': ''}).json()
        self.assertEqual([entry['id'] for entry in result['items']], [empty['id'], file['id']])

    def test_moves_preserve_content_and_reject_cycles_conflicts_and_other_owners(self):
        source = self.folder('来源').json()['item']['id']
        target = self.folder('目标').json()['item']['id']
        descendant = self.folder('下级', source).json()['item']['id']
        file_id = self.upload('notes.txt', b'audit notes', descendant).json()['item']['id']

        def move(identity, destination):
            return self.client.post(self.endpoint + identity + '/move/', {'parent': destination},
                                    content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)

        self.assertEqual(move(source, descendant).status_code, 400)
        self.assertEqual(move(source, source).status_code, 400)
        self.assertEqual(self.folder('来源', target).status_code, 201)
        self.assertEqual(move(source, target).status_code, 409)
        clean_target = self.folder('归档').json()['item']['id']
        self.assertEqual(move(source, clean_target).status_code, 200)
        self.assertEqual([row['id'] for row in self.client.get(self.endpoint, {'parent': descendant}).json()['trail']],
                         [clean_target, source, descendant])
        response = self.client.get('/downloads/learning/' + file_id)
        self.assertEqual(b''.join(response.streaming_content), b'audit notes')
        response.close()
        reader = Client()
        reader.force_login(self.reader)
        self.assertEqual(reader.post(self.endpoint + source + '/move/', {'parent': ''},
                                     content_type='application/json').status_code, 403)
        self.assertEqual(move(file_id, '').status_code, 200)
        self.assertTrue(LearningItem.objects.filter(pk=file_id, parent=None).exists())

    def test_folder_archive_preserves_tree_and_checks_each_visible_file(self):
        folder = self.folder('资料').json()['item']['id']
        nested = self.folder('附录', folder).json()['item']['id']
        visible_file = self.upload('底稿.txt', b'allowed', nested).json()['item']['id']
        hidden_file = self.upload('仅管理员.txt', b'hidden', nested).json()['item']['id']
        LearningItem.objects.filter(kind='file').update(review_status='approved')
        LearningItem.objects.filter(pk=hidden_file).update(audience='admin')
        admin = Client()
        admin.force_login(self.admin)
        for pk, password in ((folder, 'parent'), (visible_file, 'child')):
            result = admin.patch(f'/api/admin/download-policy/learning/{pk}/', {'password': password},
                                 content_type='application/json')
            self.assertEqual(result.status_code, 200)
        reader = Client()
        reader.force_login(self.reader)
        endpoint = '/downloads/library/learning/archive'
        self.assertEqual(reader.get(endpoint, {'folder': folder}).status_code, 423)
        plan = reader.get(endpoint, {'folder': folder, 'inspect': '1'}).json()
        self.assertEqual(plan['lock']['id'], visible_file)
        access = f'/api/download-access/learning/{visible_file}/'
        self.assertEqual(reader.post(access, {'password': 'child'}, content_type='application/json').status_code, 200)
        for params, name in (({'folder': folder}, '资料/附录/底稿.txt'), ({'item': [visible_file]}, '底稿.txt')):
            response = reader.get(endpoint, params)
            self.assertEqual(response.status_code, 200)
            with ZipFile(BytesIO(b''.join(response.streaming_content))) as archive:
                self.assertEqual([key for key in archive.namelist() if not key.endswith('/')], [name])
                self.assertEqual(archive.read(name), b'allowed')
            response.close()
        self.assertEqual(reader.get(endpoint, {'item': [hidden_file]}).status_code, 404)

    def test_batch_archive_accepts_multiple_folders_and_loose_files(self):
        left = self.folder('底稿').json()['item']['id']
        nested = self.folder('附录', left).json()['item']['id']
        right = self.folder('另一组').json()['item']['id']
        self.upload('子文件.txt', b'nested', nested)
        loose = self.upload('首页.txt', b'loose').json()['item']['id']
        another = self.upload('第二份.txt', b'another').json()['item']['id']
        LearningItem.objects.filter(kind='file').update(review_status='approved')
        reader = Client()
        reader.force_login(self.reader)
        endpoint = '/downloads/library/learning/archive'
        params = {'folder': [left, nested, right], 'item': [loose, another]}
        plan = reader.get(endpoint, {**params, 'inspect': '1'}).json()
        self.assertTrue(plan['archive'])
        self.assertEqual((plan['files'], plan['external']), (3, []))
        response = reader.get(endpoint, {**params, 'transfer': plan['transfer']})
        self.assertEqual(response['X-Accel-Buffering'], 'no')
        payload = b''.join(response.streaming_content)
        self.assertEqual(plan['bytes'], len(payload))
        self.assertEqual(int(response['Content-Length']), len(payload))
        progress = f"/api/download-progress/{plan['transfer']}/"
        self.assertEqual(reader.get(progress).json()['sent'], len(payload))
        self.assertEqual(reader.get(progress).json()['state'], 'sent')
        self.assertEqual(self.client.get(progress).json(), {'state': 'waiting'})
        with ZipFile(BytesIO(payload)) as archive:
            self.assertEqual(set(archive.namelist()),
                             {'底稿/', '底稿/附录/', '底稿/附录/子文件.txt', '另一组/', '首页.txt', '第二份.txt'})
            self.assertEqual(archive.read('首页.txt'), b'loose')
            self.assertEqual(archive.read('第二份.txt'), b'another')
        response.close()

    def test_upload_download_preview_and_delete(self):
        video = b'0123456789'
        response = self.upload('演示.mp4', video)
        self.assertEqual(response.status_code, 201)
        item = response.json()['item']
        self.assertEqual(item['preview'], 'video')
        path = self.endpoint + item['id'] + '/'
        download = '/downloads/learning/' + item['id']
        preview = '/media/learning/' + item['id']
        self.assertEqual(self.upload('演示.MP4', video).status_code, 409)
        self.assertEqual(len(list(self.blobs.iterdir())), 1)
        self.assertEqual(self.folder('folder', item['id']).status_code, 404)
        self.assertEqual(Client().get(download).status_code, 401)
        self.assertEqual(Client().get(preview).status_code, 401)
        reader = Client()
        reader.force_login(self.reader)
        self.assertEqual(reader.get(self.endpoint).json()['items'], [])
        self.assertEqual(reader.get(preview).status_code, 404)
        self.assertEqual(reader.get(download).status_code, 404)
        reviewer = Client()
        reviewer.force_login(self.admin)
        review = '/api/admin/shared-uploads/learning/' + item['id'] + '/'
        self.assertEqual(reviewer.patch(review, {'status': 'approved'}, content_type='application/json').status_code, 200)
        with override_settings(SUBMISSION_MAX_BYTES=1):
            part = reader.get(download, HTTP_RANGE='bytes=3-6')
            self.assertEqual((part.status_code, part['Content-Range'], b''.join(part.streaming_content)),
                             (206, 'bytes 3-6/10', b'3456'))
            self.assertIn('attachment;', part['Content-Disposition'])
        result = reader.get(preview, HTTP_RANGE='bytes=3-6')
        self.assertEqual((result.status_code, result['Content-Type'], result['Content-Range']),
                         (206, 'video/mp4', 'bytes 3-6/10'))
        self.assertEqual(b''.join(result.streaming_content), b'3456')
        self.assertIn('no-store', result['Cache-Control'])
        attachment = reader.get(download)
        self.assertTrue(attachment['Content-Disposition'].startswith('attachment'))
        self.assertEqual(b''.join(attachment.streaming_content), video)
        response = self.client.patch(path, {'name': 'test.html'}, content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(response.status_code, 400)
        self.assertEqual(self.client.delete(path, HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        row = reviewer.get('/api/admin/recycle/').json()['items'][0]
        self.assertEqual((row['id'], row['type'], row['name']), (item['id'], 'file', '演示.mp4'))
        self.assertEqual(len(list(self.blobs.iterdir())), 1)
        self.assertEqual(reader.get(download).status_code, 404)
        self.assertEqual(reviewer.get(preview).status_code, 404)
        self.assertEqual(reviewer.patch(review, {'status': 'approved'}, content_type='application/json').status_code, 409)
        restore = '/api/admin/recycle/learning/' + item['id'] + '/restore/'
        self.assertEqual(reader.post(restore).status_code, 403)
        replacement = self.upload('演示.mp4', video).json()['item']
        self.assertEqual(reviewer.post(restore).status_code, 400)
        self.assertEqual(reviewer.delete(self.endpoint + replacement['id'] + '/').status_code, 200)
        self.assertEqual(reviewer.post(restore).status_code, 200)
        restored = reader.get(download)
        self.assertEqual(restored.status_code, 200)
        self.assertEqual(b''.join(restored.streaming_content), video)
        restored.close()
        LearningItem.objects.filter(pk=replacement['id']).update(purge_at=timezone.now())
        purge_expired()
        self.assertFalse(LearningItem.objects.filter(pk=replacement['id']).exists())
        self.assertEqual(len(list(self.blobs.iterdir())), 1)

    def test_documents_and_active_content_are_attachments(self):
        for name in ('课堂指南.pdf', '示例.docx', '练习.zip', '课程页.html', '示意.svg'):
            result = self.upload(name, b'fixture content', **({'version': '1.0.0', 'index_number': 'A-01',
                                                                'description': '用于测试附件。'} if name.endswith('.zip') else {}))
            self.assertEqual(result.status_code, 201)
            item = result.json()['item']
            self.assertEqual(item['preview'], '')
            self.assertEqual(self.client.get('/media/learning/' + item['id']).status_code, 404)
            attachment = self.client.get('/downloads/learning/' + item['id'])
            self.assertEqual(attachment['Content-Type'], 'application/octet-stream')
            self.assertTrue(attachment['Content-Disposition'].startswith('attachment'))
            attachment.close()

    def test_bulk_delete_restore_and_shared_file_manifest(self):
        folder = self.folder('课程').json()['item']['id']
        first = self.upload('一.txt', b'a', folder).json()['item']['id']
        second = self.upload('二.txt', b'b', folder).json()['item']['id']
        other = LearningItem.objects.create(owner=self.reader, name='其他人', name_key='其他人', kind='folder')
        admin = Client()
        admin.force_login(self.admin)
        self.assertEqual(admin.patch(f'/api/admin/shared-uploads/learning/{first}/', {'status': 'approved'},
                                     content_type='application/json').status_code, 200)
        manifest = Client().get('/update/manifest.json').json()['files']
        self.assertNotIn(f'learning:{first}', manifest)
        self.assertNotIn(f'learning:{second}', manifest)
        delete = self.client.post('/api/learning/batch-delete/', {'items': [folder, first, second, str(other.pk)]},
                                  content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual([row['ok'] for row in delete.json()['items']], [False, True, True, False])
        self.assertEqual(self.client.delete(f'/api/learning/{folder}/', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        self.assertNotIn(f'learning:{first}', Client().get('/update/manifest.json').json()['files'])
        items = [{'type': 'file', 'id': first}, {'type': 'folder', 'id': folder}, {'type': 'file', 'id': second}]
        restore_url = '/api/admin/recycle/batch-restore/'
        self.assertEqual(self.client.post(restore_url, {'items': items}, content_type='application/json',
                                          HTTP_X_CSRFTOKEN=self.csrf).status_code, 403)
        result = admin.post(restore_url, {'items': items}, content_type='application/json').json()['items']
        self.assertEqual([row['id'] for row in result], [folder, first, second])
        self.assertTrue(all(row['ok'] for row in result))
        self.assertNotIn(f'learning:{first}', Client().get('/update/manifest.json').json()['files'])

    def _invoice_rule_payload(self, name='发票命名规则'):
        return {
            'name': name,
            'description': '发票统一按姓名—时间—金额—发票号归档',
            'separator': '—',
            'allowed_extensions': ['pdf', 'xlsx'],
            'fields': [
                {'label': '姓名', 'field_type': 'text', 'required': True, 'placeholder': '如 张三'},
                {'label': '时间', 'field_type': 'date', 'required': True, 'placeholder': '如 20261222'},
                {'label': '金额', 'field_type': 'number', 'required': True, 'placeholder': '如 1280.50'},
                {'label': '发票号', 'field_type': 'text', 'required': False, 'placeholder': '选填'},
            ],
        }

    def test_folder_rule_crud_and_validation(self):
        admin = Client()
        admin.force_login(self.admin)
        self.assertEqual(self.client.get('/api/admin/folder-rules/').status_code, 403)
        bad_payloads = [
            {**self._invoice_rule_payload(), 'name': '   '},
            {**self._invoice_rule_payload(), 'separator': '.'},
            {**self._invoice_rule_payload(), 'separator': '/'},
            {**self._invoice_rule_payload(), 'allowed_extensions': ['bad/ext']},
            {**self._invoice_rule_payload(), 'fields': [{'label': '备注', 'field_type': 'text', 'required': False}]},
            {**self._invoice_rule_payload(), 'fields': [
                {'label': '姓名', 'field_type': 'text', 'required': True},
                {'label': '姓名', 'field_type': 'text', 'required': False},
            ]},
            {**self._invoice_rule_payload(), 'fields': [{'label': '姓名', 'field_type': 'regex', 'required': True}]},
        ]
        for bad in bad_payloads:
            self.assertEqual(admin.post('/api/admin/folder-rules/', bad, content_type='application/json').status_code, 400)
        created = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload(), content_type='application/json')
        self.assertEqual(created.status_code, 201)
        rule = created.json()['item']
        self.assertEqual(rule['separator'], '—')
        self.assertEqual(rule['allowed_extensions'], ['pdf', 'xlsx'])
        self.assertEqual(rule['folder_count'], 0)
        self.assertEqual(admin.post('/api/admin/folder-rules/', self._invoice_rule_payload('发票命名规则'),
                                    content_type='application/json').status_code, 400)
        folder_res = admin.post('/api/learning/', {
            'name': '报销单', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': rule['id'],
        }, content_type='application/json')
        self.assertEqual(folder_res.status_code, 201)
        folder_id = folder_res.json()['item']['id']
        listed = admin.get('/api/admin/folder-rules/').json()['items']
        self.assertEqual(listed[0]['folder_count'], 1)
        self.assertEqual(admin.delete(f"/api/admin/folder-rules/{rule['id']}/").status_code, 409)
        updated = admin.patch(f"/api/admin/folder-rules/{rule['id']}/",
                              {**self._invoice_rule_payload('发票归档规则'), 'separator': '_'},
                              content_type='application/json')
        self.assertEqual(updated.status_code, 200)
        self.assertEqual(updated.json()['item']['separator'], '_')
        self.assertEqual(admin.patch(f'/api/admin/folder-rule-assignment/{folder_id}/',
                                     {'rule_mode': 'inherit'}, content_type='application/json').status_code, 200)
        self.assertEqual(admin.delete(f"/api/admin/folder-rules/{rule['id']}/").status_code, 200)
        self.assertFalse(FolderRule.objects.filter(pk=rule['id']).exists())

    def test_folder_rule_nested_hierarchy_priority(self):
        admin = Client()
        admin.force_login(self.admin)
        rule_a = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload('一级发票规则'),
                            content_type='application/json').json()['item']
        rule_b = admin.post('/api/admin/folder-rules/', {
            'name': '二级合同规则', 'separator': '-', 'allowed_extensions': ['docx'],
            'fields': [
                {'label': '合同号', 'field_type': 'text', 'required': True},
                {'label': '日期', 'field_type': 'date', 'required': True},
            ],
        }, content_type='application/json').json()['item']
        f1 = admin.post('/api/learning/', {'name': '1', 'parent': '', 'rule_mode': 'custom',
                                           'folder_rule_id': rule_a['id']}, content_type='application/json').json()['item']
        self.assertEqual((f1['rule_status'], f1['rule_level'], f1['rule_name']), ('direct', 1, '一级发票规则'))
        f_user = self.client.post('/api/learning/', {'name': '用户子夹', 'parent': f1['id'], 'rule_mode': 'none'},
                                  content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).json()['item']
        self.assertEqual((f_user['rule_status'], f_user['rule_name']), ('inherited', '一级发票规则'))
        f2 = admin.post('/api/learning/', {'name': '2', 'parent': f1['id']}, content_type='application/json').json()['item']
        self.assertEqual((f2['rule_status'], f2['rule_level'], f2['rule_source_name']), ('inherited', 1, '1'))
        assigned = admin.patch(f"/api/admin/folder-rule-assignment/{f2['id']}/",
                               {'rule_mode': 'custom', 'folder_rule_id': rule_b['id']},
                               content_type='application/json')
        self.assertEqual(assigned.status_code, 200)
        self.assertEqual((assigned.json()['rule_status'], assigned.json()['level'], assigned.json()['rule_name']),
                         ('direct', 2, '二级合同规则'))
        listing_f2 = admin.get(f"/api/learning/?parent={f2['id']}").json()
        self.assertEqual((listing_f2['active_rule']['name'], listing_f2['active_rule']['level']), ('二级合同规则', 2))
        f3 = admin.post('/api/learning/', {'name': '3', 'parent': f2['id']}, content_type='application/json').json()['item']
        self.assertEqual((f3['rule_status'], f3['rule_level'], f3['rule_name'], f3['rule_source_name']),
                         ('inherited', 2, '二级合同规则', '2'))
        disabled = admin.patch(f"/api/admin/folder-rule-assignment/{f3['id']}/",
                               {'rule_mode': 'none'}, content_type='application/json')
        self.assertEqual(disabled.status_code, 200)
        self.assertEqual(disabled.json()['rule_status'], 'disabled')
        listing_f3 = admin.get(f"/api/learning/?parent={f3['id']}").json()
        self.assertIsNone(listing_f3['active_rule'])
        self.assertEqual(self.upload('自由文件.txt', b'free', f3['id']).status_code, 201)
        f4 = admin.post('/api/learning/', {'name': '4', 'parent': f3['id'], 'rule_mode': 'custom',
                                           'folder_rule_id': rule_a['id']}, content_type='application/json').json()['item']
        self.assertEqual((f4['rule_status'], f4['rule_level'], f4['rule_name']), ('direct', 4, '一级发票规则'))

    def test_folder_rule_upload_rename_move_and_optional_skip(self):
        admin = Client()
        admin.force_login(self.admin)
        rule = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload(),
                          content_type='application/json').json()['item']
        folder_id = admin.post('/api/learning/', {'name': '发票夹', 'parent': '', 'rule_mode': 'custom',
                                                  'folder_rule_id': rule['id']},
                               content_type='application/json').json()['item']['id']
        self.assertEqual(self.upload('张三—20261222—100.txt', b'x', folder_id).status_code, 400)
        self.assertEqual(self.upload('扫描件.pdf', b'%PDF-1.4', folder_id).status_code, 400)
        for bad_values in (
            {'f1': '张三', 'f2': '20261222', 'f3': '', 'f4': ''},
            {'f1': '张三', 'f2': '20260230', 'f3': '100', 'f4': ''},
            {'f1': '张三', 'f2': '20261222', 'f3': 'abc', 'f4': ''},
            {'f1': '张—三', 'f2': '20261222', 'f3': '100', 'f4': ''},
        ):
            self.assertEqual(self.upload('scan.pdf', b'%PDF-1.4', folder_id,
                                         rule_values=json.dumps(bad_values)).status_code, 400)
        full = self.upload('IMG_001.PDF', b'%PDF-1.4', folder_id,
                           rule_values=json.dumps({'f1': '张三', 'f2': '20261222', 'f3': '1280.50', 'f4': 'FP001'}))
        self.assertEqual(full.status_code, 201)
        item_full = full.json()['item']
        self.assertEqual(item_full['name'], '张三—20261222—1280.50—FP001.pdf')
        opt = self.upload('raw.xlsx', b'PK\x03\x04', folder_id,
                          rule_values=json.dumps({'f1': '李四', 'f2': '20261222', 'f3': '500', 'f4': ''}))
        self.assertEqual(opt.status_code, 201)
        self.assertEqual(opt.json()['item']['name'], '李四—20261222—500.xlsx')
        raw_ok = self.upload('王五—2026.12.22—99.pdf', b'%PDF-1.4', folder_id)
        self.assertEqual(raw_ok.status_code, 201)
        self.assertEqual(self.client.patch(f"/api/learning/{item_full['id']}/", {'name': '随便改.pdf'},
                                           content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 400)
        renamed = self.client.patch(f"/api/learning/{item_full['id']}/",
                                    {'rule_values': {'f1': '赵六', 'f2': '20261222', 'f3': '888.88', 'f4': ''}},
                                    content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(renamed.status_code, 200)
        self.assertEqual(renamed.json()['item']['name'], '赵六—20261222—888.88.pdf')
        bad_root = self.upload('杂项.pdf', b'%PDF-1.4').json()['item']['id']
        good_root = self.upload('陈七—20261222—66.pdf', b'%PDF-1.4').json()['item']['id']
        self.assertEqual(self.client.post(f'/api/learning/{bad_root}/move/', {'parent': folder_id},
                                          content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 400)
        self.assertEqual(self.client.post(f'/api/learning/{good_root}/move/', {'parent': folder_id},
                                          content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        self.assertEqual(self.client.post(f'/api/learning/{good_root}/move/', {'parent': ''},
                                          content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        self.assertEqual(self.client.patch(f'/api/learning/{good_root}/', {'name': '普通文件.pdf'},
                                           content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)

    def test_catalog_library_folder_rules_upload_rename_move(self):
        admin = Client()
        admin.force_login(self.admin)
        Category.objects.get_or_create(slug='skills', defaults={'name': 'Skill 仓库', 'visible': True})
        rule = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload('资料发票规则'),
                          content_type='application/json').json()['item']
        folder_id = admin.post('/api/catalog/skills/?manage=1', {
            'name': '发票区', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': rule['id'],
        }, content_type='application/json').json()['item']['id']
        listing = self.client.get(f'/api/catalog/skills/?parent={folder_id}').json()
        self.assertEqual(listing['active_rule']['name'], '资料发票规则')
        self.assertEqual(listing['upload_rules']['file_types'], ['pdf', 'xlsx'])
        bad_sub = self.client.post('/api/catalog/skills/', {
            'parent': folder_id, 'title': '测试', 'file_type': 'docx',
            'file': SimpleUploadedFile('a.docx', b'not-pdf'),
            'rule_values': json.dumps({'f1': '张三', 'f2': '20261222', 'f3': '100', 'f4': ''}),
        }, HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(bad_sub.status_code, 400)
        ok_sub = self.client.post('/api/catalog/skills/', {
            'parent': folder_id, 'title': '张三—20261222—1200', 'file_type': 'pdf',
            'file': SimpleUploadedFile('raw.pdf', b'%PDF-1.4'),
            'rule_values': json.dumps({'f1': '张三', 'f2': '20261222', 'f3': '1200', 'f4': ''}),
        }, HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(ok_sub.status_code, 201)
        sub = ok_sub.json()['item']
        self.assertEqual(sub['filename'], '张三—20261222—1200.pdf')
        approved = admin.patch(f"/api/admin/uploads/{sub['id']}/", {'status': 'approved'},
                               content_type='application/json')
        self.assertEqual(approved.status_code, 200)
        slug = approved.json()['item']['published_slug']
        self.assertEqual(admin.patch(f'/api/catalog/skills/resource-{slug}/', {'name': '不合规名字'},
                                     content_type='application/json').status_code, 400)
        renamed = admin.patch(f'/api/catalog/skills/resource-{slug}/',
                              {'rule_values': {'f1': '李四', 'f2': '20261222', 'f3': '2400.00', 'f4': 'NO88'}},
                              content_type='application/json')
        self.assertEqual(renamed.status_code, 200)
        self.assertEqual(renamed.json()['item']['filename'], '李四—20261222—2400.00—NO88.pdf')
        other = Resource.objects.create(slug='plain-skill', category=Category.objects.get(slug='skills'),
                                        data={'name': '普通技能', 'filename': 'plain.md'})
        self.assertEqual(admin.post(f'/api/catalog/skills/resource-{other.slug}/move/', {'parent': folder_id},
                                    content_type='application/json').status_code, 400)

    def test_folder_rule_duplicate_one_click(self):
        admin = Client()
        admin.force_login(self.admin)
        created = admin.post('/api/admin/folder-rules/', {
            **self._invoice_rule_payload('发票管理'),
            'description': '财务发票归档规范',
        }, content_type='application/json')
        self.assertEqual(created.status_code, 201)
        rule = created.json()['item']
        admin.post('/api/learning/', {
            'name': '原应用夹', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': rule['id'],
        }, content_type='application/json')
        self.assertEqual(
            self.client.post(f"/api/admin/folder-rules/{rule['id']}/duplicate/", {},
                             content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code,
            403,
        )
        self.assertEqual(
            admin.post('/api/admin/folder-rules/00000000-0000-0000-0000-000000000000/duplicate/', {},
                       content_type='application/json').status_code,
            404,
        )
        copy1 = admin.post(f"/api/admin/folder-rules/{rule['id']}/duplicate/", {}, content_type='application/json')
        self.assertEqual(copy1.status_code, 201)
        item1 = copy1.json()['item']
        self.assertEqual(item1['name'], '发票管理 副本')
        self.assertEqual(item1['description'], '财务发票归档规范')
        self.assertEqual(item1['separator'], rule['separator'])
        self.assertEqual(item1['allowed_extensions'], rule['allowed_extensions'])
        self.assertEqual(len(item1['fields']), len(rule['fields']))
        self.assertEqual(item1['folder_count'], 0)
        copy2 = admin.post(f"/api/admin/folder-rules/{rule['id']}/duplicate/", {}, content_type='application/json')
        self.assertEqual(copy2.status_code, 201)
        self.assertEqual(copy2.json()['item']['name'], '发票管理 副本 2')
        listed = {row['id']: row for row in admin.get('/api/admin/folder-rules/').json()['items']}
        self.assertEqual(listed[rule['id']]['folder_count'], 1)
        self.assertEqual(listed[item1['id']]['folder_count'], 0)
        long_name = '超长规则名称' * 13
        long_rule = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload(long_name),
                               content_type='application/json').json()['item']
        long_copy1 = admin.post(f"/api/admin/folder-rules/{long_rule['id']}/duplicate/", {},
                                content_type='application/json')
        long_copy2 = admin.post(f"/api/admin/folder-rules/{long_rule['id']}/duplicate/", {},
                                content_type='application/json')
        self.assertEqual((long_copy1.status_code, long_copy2.status_code), (201, 201))
        self.assertLessEqual(len(long_copy1.json()['item']['name']), 80)
        self.assertTrue(long_copy1.json()['item']['name'].endswith(' 副本'))
        self.assertLessEqual(len(long_copy2.json()['item']['name']), 80)
        self.assertTrue(long_copy2.json()['item']['name'].endswith(' 副本 2'))

    def test_folder_rule_manage_folders_tree_and_batch_changes(self):
        admin = Client()
        admin.force_login(self.admin)
        Category.objects.get_or_create(slug='skills', defaults={'name': 'Skill 仓库', 'visible': True})
        Category.objects.get_or_create(slug='tools', defaults={'name': '效率工具', 'visible': True})
        rule_a = admin.post('/api/admin/folder-rules/', self._invoice_rule_payload('发票规则'),
                            content_type='application/json').json()['item']
        rule_b = admin.post('/api/admin/folder-rules/', {
            'name': '合同规则', 'separator': '-', 'allowed_extensions': ['docx'],
            'fields': [{'label': '合同号', 'field_type': 'text', 'required': True}],
        }, content_type='application/json').json()['item']

        caiwu = admin.post('/api/learning/', {'name': '财务区', 'parent': ''},
                           content_type='application/json').json()['item']['id']
        baoxiao = admin.post('/api/learning/', {'name': '报销单', 'parent': caiwu},
                             content_type='application/json').json()['item']['id']
        chailv = admin.post('/api/learning/', {'name': '差旅费', 'parent': baoxiao},
                            content_type='application/json').json()['item']['id']
        self.assertEqual(self.upload('原有文件.txt', b'old', baoxiao).status_code, 201)
        trashed = admin.post('/api/learning/', {'name': '已删除目录', 'parent': ''},
                             content_type='application/json').json()['item']['id']
        self.assertEqual(admin.delete(f'/api/learning/{trashed}/').status_code, 200)

        fapiao_skill = admin.post('/api/catalog/skills/?manage=1', {'name': '发票技能夹', 'parent': ''},
                                  content_type='application/json').json()['item']['id']
        Resource.objects.create(
            slug='skill-in-folder',
            category=Category.objects.get(slug='skills'),
            library_folder_id=fapiao_skill,
            data={'name': '技能文件', 'filename': 'skill.md'},
        )
        hetong_skill = admin.post('/api/catalog/skills/?manage=1', {
            'name': '合同技能夹', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': rule_b['id'],
        }, content_type='application/json').json()['item']['id']
        xiaolv = admin.post('/api/catalog/tools/?manage=1', {'name': '效率夹', 'parent': ''},
                            content_type='application/json').json()['item']['id']

        self.assertEqual(self.client.get(f"/api/admin/folder-rules/{rule_a['id']}/folders/").status_code, 403)
        self.assertEqual(
            self.client.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {'apply_ids': [caiwu]},
                              content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code,
            403,
        )
        self.assertEqual(
            admin.get('/api/admin/folder-rules/00000000-0000-0000-0000-000000000000/folders/').status_code,
            404,
        )
        self.assertEqual(
            admin.patch('/api/admin/folder-rules/00000000-0000-0000-0000-000000000000/folders/', {},
                        content_type='application/json').status_code,
            404,
        )

        initial = admin.get(f"/api/admin/folder-rules/{rule_a['id']}/folders/")
        self.assertEqual(initial.status_code, 200)
        data = initial.json()
        self.assertEqual([lib['id'] for lib in data['libraries']], ['learning', 'skills', 'tools'])
        by_id = {row['id']: row for row in data['folders']}
        self.assertNotIn(trashed, by_id)
        self.assertEqual((by_id[caiwu]['depth'], by_id[caiwu]['path'], by_id[caiwu]['child_folder_count']), (1, '财务区', 1))
        self.assertEqual((by_id[baoxiao]['depth'], by_id[baoxiao]['path'], by_id[baoxiao]['file_count']), (2, '财务区 / 报销单', 1))
        self.assertEqual((by_id[chailv]['depth'], by_id[chailv]['parent_path']), (3, '财务区 / 报销单'))
        self.assertEqual(by_id[fapiao_skill]['file_count'], 1)
        self.assertEqual((by_id[hetong_skill]['effective_rule_id'], by_id[hetong_skill]['effective_status']),
                         (rule_b['id'], 'direct'))

        applied = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'apply_ids': [caiwu, fapiao_skill],
        }, content_type='application/json')
        self.assertEqual(applied.status_code, 200)
        body = applied.json()
        self.assertEqual(body['changes'], {'applied': 2, 'removed': 0, 'restored': 0, 'unchanged': 0})
        self.assertEqual(body['summary'], {'direct_count': 2, 'inherited_count': 2, 'effective_count': 4, 'total_folders': 6})
        self.assertEqual(self.upload('违规.txt', b'x', baoxiao).status_code, 400)
        self.assertEqual(
            self.upload('scan.pdf', b'%PDF-1.4', baoxiao,
                        rule_values=json.dumps({'f1': '张三', 'f2': '20261223', 'f3': '99.5', 'f4': ''})).status_code,
            201,
        )

        excluded = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'remove_ids': [baoxiao],
        }, content_type='application/json')
        self.assertEqual(excluded.status_code, 200)
        ex_map = {row['id']: row for row in excluded.json()['folders']}
        self.assertEqual((ex_map[baoxiao]['rule_mode'], ex_map[baoxiao]['effective_status'], ex_map[baoxiao]['effective_rule_id']),
                         ('none', 'disabled', ''))
        self.assertEqual(ex_map[chailv]['effective_rule_id'], '')
        self.assertEqual(self.upload('免规则文件.txt', b'free', baoxiao).status_code, 201)

        restored = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'restore_inherit_ids': [baoxiao],
        }, content_type='application/json')
        self.assertEqual(restored.status_code, 200)
        res_map = {row['id']: row for row in restored.json()['folders']}
        self.assertEqual((res_map[baoxiao]['rule_mode'], res_map[baoxiao]['effective_status'], res_map[baoxiao]['effective_rule_id']),
                         ('inherit', 'inherited', rule_a['id']))

        admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {'remove_ids': [baoxiao]},
                    content_type='application/json')
        mixed = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'remove_ids': [caiwu],
            'restore_inherit_ids': [baoxiao],
        }, content_type='application/json')
        self.assertEqual(mixed.status_code, 200)
        mix_map = {row['id']: row for row in mixed.json()['folders']}
        self.assertEqual((mix_map[caiwu]['rule_mode'], mix_map[caiwu]['effective_rule_id']), ('inherit', ''))
        self.assertEqual((mix_map[baoxiao]['rule_mode'], mix_map[baoxiao]['effective_status'], mix_map[baoxiao]['effective_rule_id']),
                         ('custom', 'direct', rule_a['id']))

        switched = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'apply_ids': [hetong_skill],
        }, content_type='application/json')
        self.assertEqual(switched.status_code, 200)
        sw_map = {row['id']: row for row in switched.json()['folders']}
        self.assertEqual((sw_map[hetong_skill]['effective_rule_id'], sw_map[hetong_skill]['effective_status']),
                         (rule_a['id'], 'direct'))

        admin.patch(f'/api/admin/folder-rule-assignment/{xiaolv}/',
                    {'rule_mode': 'custom', 'folder_rule_id': rule_b['id']}, content_type='application/json')
        xiaolv_sub = admin.post('/api/catalog/tools/?manage=1', {
            'name': '效率子夹', 'parent': xiaolv, 'rule_mode': 'none',
        }, content_type='application/json').json()['item']['id']
        self.assertEqual(
            admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {'remove_ids': [xiaolv]},
                        content_type='application/json').status_code,
            400,
        )
        # Removing rule_a from a folder that has rule_mode='none' blocking rule_b must keep 'none'
        keep_none = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {'remove_ids': [xiaolv_sub]},
                                content_type='application/json')
        self.assertEqual(keep_none.status_code, 200)
        kn_map = {row['id']: row for row in keep_none.json()['folders']}
        self.assertEqual((kn_map[xiaolv_sub]['rule_mode'], kn_map[xiaolv_sub]['effective_rule_id']), ('none', ''))

        for bad_body in (
            {'apply_ids': [caiwu], 'remove_ids': [caiwu]},
            {'apply_ids': [trashed]},
            {'apply_ids': ['not-a-uuid']},
            {'remove_ids': ['00000000-0000-0000-0000-000000000000']},
        ):
            self.assertEqual(
                admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", bad_body,
                            content_type='application/json').status_code,
                400,
            )

        cleared = admin.patch(f"/api/admin/folder-rules/{rule_a['id']}/folders/", {
            'remove_ids': [baoxiao, fapiao_skill, hetong_skill],
        }, content_type='application/json')
        self.assertEqual(cleared.status_code, 200)
        self.assertEqual(cleared.json()['summary']['direct_count'], 0)
        self.assertEqual(cleared.json()['summary']['effective_count'], 0)
        self.assertEqual(admin.delete(f"/api/admin/folder-rules/{rule_a['id']}/").status_code, 200)

    def test_single_required_rule_ordinary_batch_upload_move_and_rename(self):
        from datetime import datetime, timezone as dt_timezone
        from unittest.mock import patch
        admin = Client()
        admin.force_login(self.admin)
        Category.objects.get_or_create(slug='skills', defaults={'name': 'Skill 仓库', 'visible': True})
        single_rule = admin.post('/api/admin/folder-rules/', {
            'name': '单必填姓名规则',
            'separator': '—',
            'allowed_extensions': ['pdf'],
            'fields': [
                {'label': '姓名', 'field_type': 'text', 'required': True, 'placeholder': '如 向宇'},
                {'label': '备注', 'field_type': 'text', 'required': False, 'placeholder': '选填'},
            ],
        }, content_type='application/json').json()['item']
        self.assertTrue(single_rule['single_required'])
        folder_id = admin.post('/api/learning/', {
            'name': '向宇单必填夹', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': single_rule['id'],
        }, content_type='application/json').json()['item']['id']
        listing = self.client.get(f'/api/learning/?parent={folder_id}').json()
        self.assertTrue(listing['active_rule']['single_required'])
        fixed_utc = datetime(2026, 12, 24, 15, 11, 0, tzinfo=dt_timezone.utc)
        with patch('django.utils.timezone.now', return_value=fixed_utc):
            uploaded = []
            for idx in range(1, 4):
                res = self.upload(f'raw_{idx}.pdf', b'%PDF-1.4', folder_id,
                                  rule_values=json.dumps({'f1': '向宇', 'f2': ''}))
                self.assertEqual(res.status_code, 201, res.content)
                uploaded.append(res.json()['item'])
            self.assertEqual([item['name'] for item in uploaded], [
                '向宇.pdf',
                '向宇—2026-12-24—23.11（1）.pdf',
                '向宇—2026-12-24—23.11（2）.pdf',
            ])
            opt_res = self.upload('raw_opt.pdf', b'%PDF-1.4', folder_id,
                                  rule_values=json.dumps({'f1': '向宇', 'f2': '出差'}))
            self.assertEqual(opt_res.status_code, 201, opt_res.content)
            self.assertEqual(opt_res.json()['item']['name'], '向宇—出差.pdf')
            # Rename item 0 to non-colliding name produces pure filename; colliding item 1 appends collision timestamp.
            r1 = self.client.patch(f"/api/learning/{uploaded[0]['id']}/",
                                   {'rule_values': {'f1': '李四', 'f2': ''}},
                                   content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(r1.status_code, 200, r1.content)
            self.assertEqual(r1.json()['item']['name'], '李四.pdf')
            r2 = self.client.patch(f"/api/learning/{uploaded[1]['id']}/",
                                   {'rule_values': {'f1': '李四', 'f2': ''}},
                                   content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(r2.status_code, 200, r2.content)
            self.assertEqual(r2.json()['item']['name'], '李四—2026-12-24—23.11（1）.pdf')
            # Move out and back into the rule folder must pass rule validation (both pure and timestamped).
            self.assertEqual(self.client.post(f"/api/learning/{uploaded[1]['id']}/move/", {'parent': ''},
                                              content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
            self.assertEqual(self.client.post(f"/api/learning/{uploaded[1]['id']}/move/", {'parent': folder_id},
                                              content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
            # Catalog submission uses clean name first and appends timestamp only on collision.
            cat_folder = admin.post('/api/catalog/skills/?manage=1', {
                'name': '技能单必填夹', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': single_rule['id'],
            }, content_type='application/json').json()['item']['id']
            sub_names = []
            for idx in range(1, 3):
                sub_res = self.client.post('/api/catalog/skills/', {
                    'parent': cat_folder, 'title': f'提交{idx}', 'file_type': 'pdf',
                    'file': SimpleUploadedFile(f'sub_{idx}.pdf', b'%PDF-1.4'),
                    'rule_values': json.dumps({'f1': '向宇', 'f2': ''}),
                }, HTTP_X_CSRFTOKEN=self.csrf)
                self.assertEqual(sub_res.status_code, 201, sub_res.content)
                sub_names.append(sub_res.json()['item']['filename'])
            self.assertEqual(sub_names, [
                '向宇.pdf',
                '向宇—2026-12-24—23.11（1）.pdf',
            ])
            # Multi-field rule also uses clean name first and appends timestamp on collision without 409.
            multi_rule = admin.post('/api/admin/folder-rules/', {
                'name': '双必填规则',
                'separator': '—',
                'allowed_extensions': ['pdf'],
                'fields': [
                    {'label': '姓名', 'field_type': 'text', 'required': True, 'placeholder': ''},
                    {'label': '日期', 'field_type': 'text', 'required': True, 'placeholder': ''},
                ],
            }, content_type='application/json').json()['item']
            multi_folder = admin.post('/api/learning/', {
                'name': '双必填夹', 'parent': '', 'rule_mode': 'custom', 'folder_rule_id': multi_rule['id'],
            }, content_type='application/json').json()['item']['id']
            m1 = self.upload('m1.pdf', b'%PDF-1.4', multi_folder, rule_values=json.dumps({'f1': '张三', 'f2': '20261225'}))
            m2 = self.upload('m2.pdf', b'%PDF-1.4', multi_folder, rule_values=json.dumps({'f1': '张三', 'f2': '20261225'}))
            self.assertEqual(m1.status_code, 201, m1.content)
            self.assertEqual(m2.status_code, 201, m2.content)
            self.assertEqual(m1.json()['item']['name'], '张三—20261225.pdf')
            self.assertEqual(m2.json()['item']['name'], '张三—20261225—2026-12-24—23.11（1）.pdf')
