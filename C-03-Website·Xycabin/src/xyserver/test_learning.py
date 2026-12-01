from pathlib import Path
from tempfile import TemporaryDirectory

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, TestCase, override_settings

from .models import LearningItem, User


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

    def upload(self, name, content, folder=''):
        return self.client.post(self.endpoint, {'parent': folder, 'file': SimpleUploadedFile(name, content)},
                                HTTP_X_CSRFTOKEN=self.csrf)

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
        self.assertFalse(LearningItem.objects.filter(pk=folder).exists())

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
        self.assertEqual(self.upload('huge.bin', b'x' * 1025).status_code, 400)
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
        with self.captureOnCommitCallbacks(execute=True):
            self.assertEqual(self.client.delete(path, HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        self.assertEqual(list(self.blobs.iterdir()), [])
        self.assertEqual(reader.get(download).status_code, 404)

    def test_documents_and_active_content_are_attachments(self):
        for name in ('课堂指南.pdf', '示例.docx', '练习.zip', '课程页.html', '示意.svg'):
            result = self.upload(name, b'fixture content')
            self.assertEqual(result.status_code, 201)
            item = result.json()['item']
            self.assertEqual(item['preview'], '')
            self.assertEqual(self.client.get('/media/learning/' + item['id']).status_code, 404)
            attachment = self.client.get('/downloads/learning/' + item['id'])
            self.assertEqual(attachment['Content-Type'], 'application/octet-stream')
            self.assertTrue(attachment['Content-Disposition'].startswith('attachment'))
            attachment.close()
