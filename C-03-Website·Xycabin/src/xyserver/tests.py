import base64
import copy
import hashlib
import io
import json
from datetime import timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from django.core.management import call_command
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, TestCase, override_settings
from django.core.exceptions import ValidationError
from django.utils import timezone

from .models import AuditEvent, Category, EmailVerification, MailSettings, Resource, SiteSettings, SiteVisit, SubmissionTutorial, Throttle, UploadSubmission, User, WelcomeDownload
from .mail_settings import registration_mail_connection
from .recycle import purge_expired
from .submissions import storage_path
from .tutorial_uploads import tutorial_upload_path


class WebsiteAccounts(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.member = User.objects.create_user('member_test', password='UnitTest-strong-123')
        cls.admin = User.objects.create_user('admin_test', password='UnitTest-strong-123', is_staff=True)
        cls.other = User.objects.create_user('admin_second', password='UnitTest-strong-123', is_staff=True)

    def setUp(self):
        self.client = Client(enforce_csrf_checks=True)
        self.csrf = self.client.get('/api/bootstrap/').json()['csrf_token']

    def use_generated_page(self):
        from django.conf import settings
        from site_core import load, render

        root = settings.SITE_ROOT
        page = render(vars(load(root / 'AA-Program/C3-XycabinSite_Configure.py')), root)
        delivery = patch('xyserver.views.site_delivery', return_value=(page, {}))
        delivery.start()
        self.addCleanup(delivery.stop)

    def write(self, url, data=None, method='post', client=None, token=None):
        return getattr(client or self.client, method)(url, data=json.dumps(data or {}), content_type='application/json', HTTP_X_CSRFTOKEN=token or self.csrf)

    def test_welcome_download_management_is_separate_from_resources(self):
        endpoint = '/api/admin/welcome-downloads/'
        public = lambda: self.client.get('/api/bootstrap/').json()['public']['welcome_downloads']
        self.assertEqual(self.client.get(endpoint).status_code, 401)
        self.client.force_login(self.member)
        self.assertEqual([item['resource_slug'] for item in public()],
                         ['word', 'excel', 'image-to-editable-ppt', 'ppt-master', 'eas-login-helper'])
        self.assertEqual(self.client.get(endpoint).status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/bootstrap/').json()['csrf_token']
        row = {'name': '测试工具', 'summary': '测试下载说明', 'category': 'tools',
               'resource_slug': '', 'download_url': 'https://example.com/test.zip', 'visible': True, 'position': 1}
        self.assertEqual(self.write(endpoint, {**row, 'download_url': 'https://['}).status_code, 400)
        created = self.write(endpoint, row)
        self.assertEqual(created.status_code, 201)
        identity = created.json()['item']['id']
        self.assertEqual(next(item for item in public() if item['id'] == identity)['name'], row['name'])

        detail = endpoint + str(identity) + '/'
        changed = self.write(detail, {**row, 'name': '修改后的工具', 'visible': False}, method='patch')
        self.assertEqual(changed.json()['item']['name'], '修改后的工具')
        self.assertNotIn(identity, [item['id'] for item in public()])
        self.assertEqual(self.write(detail, method='delete').status_code, 200)

        word = next(item for item in public() if item['resource_slug'] == 'word')
        self.assertEqual(self.write(endpoint + str(word['id']) + '/', method='delete').status_code, 200)
        call_command('bootstrap_site', stdout=io.StringIO())
        self.assertNotIn('word', [item['resource_slug'] for item in public()])
        self.assertTrue(Resource.objects.filter(slug='word').exists())

    def challenge(self, purpose='login', client=None):
        with patch('xyserver.services.secrets', wraps=__import__('secrets')) as rng:
            rng.choice.return_value = 'A'
            result = (client or self.client).get('/api/auth/captcha/', {'purpose': purpose})
        self.assertEqual(result.status_code, 200)
        return result.json()['id']

    def login(self, username='admin_test'):
        result = self.write('/api/auth/login/', {'username': username, 'password': 'UnitTest-strong-123', 'captcha': 'AAAA', 'captcha_id': self.challenge()})
        self.assertEqual(result.status_code, 200)
        self.csrf = result.json()['csrf_token']
        return result

    def user_payload(self, user, **changes):
        return {'username': user.username, 'email': user.email, 'role': 'admin' if user.is_staff else 'user', 'active': user.is_active, 'password': '', **changes}

    def test_guest_bootstrap_only_contains_auth_settings(self):
        data = self.client.get('/api/bootstrap/').json()
        self.assertIsNone(data['user'])
        self.assertEqual(set(data['public']), {'registration_enabled', 'email_verification_enabled'})
        self.client.force_login(self.member)
        data = self.client.get('/api/bootstrap/').json()
        self.assertEqual(len(data['public']['products']), 2)
        self.assertEqual(len(data['public']['catalog']), 3)
        self.assertNotIn('password', json.dumps(data))
        self.assertTrue(data['public']['email_verification_enabled'])

    def test_guest_gets_only_the_requested_addins_update_metadata(self):
        products = [
            {'id': 'excel', 'version': '0.9.9.8', 'versions': [{'version': '0.9.9.8', 'summary': '表格更新'}]},
            {'id': 'word', 'version': '0.9.9.7', 'versions': [{'version': '0.9.9.7', 'summary': '文字更新'}]},
        ]
        page = '<script id="site-data" type="application/json">' + json.dumps({'products': products}) + '</script>'
        package = {'filename': 'Excel_Iterate_Setup.exe', 'version': '0.9.9.8', 'base64': 'TVo='}
        guest = Client()
        excel_url = '/updates/excel.json'
        word_url = '/updates/word.json'
        manifest_url = '/update/manifest.json'
        packages = {'excel': package, 'word': {'filename': 'WordUpdater_Setup.exe', 'version': '0.9.9.7', 'base64': 'TVo='}}
        with patch('xyserver.views.site_delivery', return_value=(page, packages)):
            response = guest.get(excel_url)
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json(), {'product': 'excel', 'version': '0.9.9.8',
                             'downloadPage': '/#guide/excel/downloads', 'notes': '表格更新'})
            self.assertEqual(guest.get('/update.json').json(), response.json())
            self.assertEqual(guest.get(word_url).json(), {'product': 'word', 'version': '0.9.9.7',
                             'downloadPage': '/#guide/word/downloads', 'notes': '文字更新'})
            manifest = guest.get(manifest_url)
            self.assertEqual(manifest.json()['schema'], 1)
            self.assertEqual(manifest.json()['products'], {
                'excel': {'version': '0.9.9.8', 'download_page': '/#guide/excel/downloads', 'notes': '表格更新'},
                'word': {'version': '0.9.9.7', 'download_page': '/#guide/word/downloads', 'notes': '文字更新'},
            })
            self.assertTrue(manifest.json()['files']['resource:excel']['available'])
            self.assertIn('no-store', manifest['Cache-Control'])
            self.assertEqual(guest.head(manifest_url).status_code, 200)
            self.assertEqual(guest.get('/updates/missing.json').status_code, 404)
            self.assertIn('no-store', response['Cache-Control'])
            self.assertEqual(guest.get('/downloads/addins/excel/default').status_code, 401)
            Resource.objects.filter(slug='excel').update(visible=False)
            self.assertEqual(guest.get(excel_url).status_code, 404)
            self.assertEqual(guest.get(word_url).status_code, 200)
            self.assertEqual(set(guest.get(manifest_url).json()['products']), {'word'})
        Resource.objects.filter(slug='excel').update(visible=True)
        with patch('xyserver.views.site_delivery', return_value=(page, {})):
            self.assertEqual(guest.get(excel_url).status_code, 404)
            self.assertEqual(guest.get(manifest_url).json()['products'], {})
        with patch('xyserver.views.site_delivery', return_value=(page, {'excel': {**package, 'version': '0.9.9.7'}})):
            self.assertEqual(guest.get(excel_url).status_code, 404)
            self.assertEqual(guest.get(manifest_url).json()['products'], {})

    def test_configured_copy_updates_untouched_rows_and_preserves_admin_edits(self):
        from .services import defaults

        self.client.force_login(self.member)
        baseline = defaults()
        settings = SiteSettings.objects.get(key='main')
        settings.data.update(site_title=baseline['site']['title'], site_intro=baseline['site']['intro'])
        settings.save(update_fields=['data'])
        edited = Resource.objects.get(slug='ppt-master')
        edited.data['summary'] = '管理端专门维护的简介'
        edited.save(update_fields=['data'])
        AuditEvent.objects.create(actor=self.admin, action='resource.update', target=edited.slug)
        changed = copy.deepcopy(baseline)
        changed['site'].update(title='配置文件指定的新品牌', intro='配置文件指定的新简介')
        changed['catalog'][0]['summary'] = '配置文件指定的 Skill 简介'
        changed['catalog'][1]['summary'] = '配置文件中的另一条简介'
        changed['products'][0]['name'] = '配置文件指定的插件名称'
        changed['categories'][1]['caption'] = '配置文件指定的分类说明'
        with patch('xyserver.services.defaults', return_value=changed):
            public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(public['site']['title'], '配置文件指定的新品牌')
        self.assertEqual(public['site']['intro'], '配置文件指定的新简介')
        self.assertEqual(public['products'][0]['name'], '配置文件指定的插件名称')
        self.assertEqual(next(row for row in public['categories'] if row['id']=='skills')['caption'],
                         '配置文件指定的分类说明')
        resources = {row['id']:row for row in public['catalog']}
        self.assertEqual(resources['image-to-editable-ppt']['summary'], '配置文件指定的 Skill 简介')
        self.assertEqual(resources['ppt-master']['summary'], '管理端专门维护的简介')

    def test_password_hash_and_case_insensitive_login(self):
        self.assertNotEqual(User.objects.get(pk=self.admin.pk).password, 'UnitTest-strong-123')
        result = self.login('ADMIN_TEST')
        self.assertTrue(result.json()['user']['is_admin'])
        self.assertTrue(self.client.get('/api/auth/session/').json()['user']['is_admin'])

    def test_member_cannot_manage_anything(self):
        self.login('member_test')
        for url in ('overview', 'users', 'categories', 'resources', 'settings'):
            self.assertEqual(self.client.get('/api/admin/' + url + '/').status_code, 403)
        self.assertEqual(self.write('/api/admin/settings/', {'site_title': 'hijack'}, method='patch').status_code, 403)

    def test_anonymous_cannot_manage(self):
        self.assertEqual(self.client.get('/api/admin/users/').status_code, 401)

    def test_csrf_is_required_and_rotated(self):
        token = self.csrf
        self.assertEqual(self.client.post('/api/auth/logout/', '{}', content_type='application/json').status_code, 403)
        self.login()
        self.assertNotEqual(self.csrf, token)
        self.assertEqual(self.write('/api/admin/users/', {}, token=token).status_code, 403)

    def test_captcha_wrong_and_replay_rejected(self):
        nonce = self.challenge()
        data = {'username': 'member_test', 'password': 'UnitTest-strong-123', 'captcha': 'BAD', 'captcha_id': nonce}
        self.assertEqual(self.write('/api/auth/login/', data).status_code, 400)
        data['captcha'] = 'AAAA'
        self.assertEqual(self.write('/api/auth/login/', data).status_code, 400)
        image = self.client.get('/api/auth/captcha/', {'purpose': 'login'}).json()['image']
        self.assertTrue(image.startswith('data:image/png;base64,'))
        self.assertNotIn('digest', image)

    def test_captcha_bound_to_session_and_expiration(self):
        nonce = self.challenge()
        outsider = Client(enforce_csrf_checks=True)
        token = outsider.get('/api/bootstrap/').json()['csrf_token']
        data = {'username': 'member_test', 'password': 'UnitTest-strong-123', 'captcha': 'AAAA', 'captcha_id': nonce}
        self.assertEqual(self.write('/api/auth/login/', data, client=outsider, token=token).status_code, 400)
        session = self.client.session
        session['captcha_login'] = {**session['captcha_login'], 'expires': timezone.now().timestamp() - 1}
        session.save()
        self.assertEqual(self.write('/api/auth/login/', data).status_code, 400)

    def disable_email_verification(self):
        row = SiteSettings.objects.get(key="main")
        row.data["email_verification_enabled"] = False
        row.save()

    def test_registration_creates_only_ordinary_user_without_email_code(self):
        self.disable_email_verification()
        result = self.write('/api/auth/register/', {'username': 'new_member', 'password': 'NewPassword-123', 'confirm': 'NewPassword-123', 'email': 'new@example.test', 'is_staff': True, 'role': 'admin', 'captcha': 'aaaa', 'captcha_id': self.challenge('register')})
        self.assertEqual(result.status_code, 201, result.content)
        self.assertIsNone(result.json()['user'])
        account = User.objects.get(username='new_member')
        self.assertFalse(account.email_verified)
        self.assertFalse(account.is_staff)
        self.assertFalse(account.is_active)
        self.assertEqual(account.registration_status, User.RegistrationStatus.PENDING)
        self.assertIsNone(self.client.get('/api/auth/session/').json()['user'])

    def test_registration_password_and_unique_account_validation(self):
        self.disable_email_verification()
        body = {'username': 'member_test', 'password': 'NewPassword-123', 'confirm': 'NewPassword-123', 'email': 'a@example.test', 'captcha': 'AAAA', 'captcha_id': self.challenge('register')}
        self.assertEqual(self.write('/api/auth/register/', body).status_code, 409)
        body.update(username='other_name', confirm='wrong', captcha_id=self.challenge('register'))
        self.assertEqual(self.write('/api/auth/register/', body).status_code, 400)

    def test_logout_invalidates_session(self):
        self.login()
        response = self.write('/api/auth/logout/')
        self.assertIsNone(response.json()['user'])
        self.assertEqual(self.client.get('/api/admin/users/').status_code, 401)

    def test_admin_can_create_edit_disable_and_delete_user(self):
        self.login()
        result = self.write('/api/admin/users/', {'username': 'managed_user', 'email': '', 'password': 'Managed-12345', 'role': 'user', 'active': True})
        self.assertEqual(result.status_code, 201)
        identity = result.json()['item']['id']
        response = self.write('/api/admin/users/%s/' % identity, {'username': 'managed_user', 'email': 'updated@example.test', 'role': 'user', 'active': False}, method='patch')
        self.assertEqual(response.status_code, 200)
        self.assertFalse(User.objects.get(pk=identity).is_active)
        self.assertEqual(self.write('/api/admin/users/%s/' % identity, method='delete').status_code, 200)
        self.assertFalse(User.objects.filter(pk=identity).exists())

    def test_current_and_last_admin_guards(self):
        self.login()
        self.assertEqual(self.write('/api/admin/users/%s/' % self.admin.pk, self.user_payload(self.admin, role='user'), method='patch').status_code, 403)
        self.assertEqual(self.write('/api/admin/users/%s/' % self.admin.pk, method='delete').status_code, 400)
        self.assertEqual(self.write('/api/admin/users/%s/' % self.other.pk, self.user_payload(self.other, role='user'), method='patch').status_code, 403)
        self.assertEqual(User.objects.filter(is_staff=True, is_active=True).count(), 2)

    def test_user_listing_never_exposes_password_hash(self):
        self.login()
        response = self.client.get('/api/admin/users/').json()
        self.assertNotIn('password', json.dumps(response))
        self.assertEqual(response['total'], 3)

    def test_role_change_revokes_existing_admin_authority(self):
        self.login()
        User.objects.filter(pk=self.admin.pk).update(is_staff=False)
        self.assertEqual(self.client.get('/api/admin/users/').status_code, 403)

    def test_superadmin_controls_roles_and_is_hidden_from_user_management(self):
        protected = User.objects.create_superuser('protected_admin', password='Protected-Test-123')
        protected_url = f'/api/admin/users/{protected.pk}/'
        member_url = f'/api/admin/users/{self.member.pk}/'
        self.login()
        self.assertEqual(self.client.get('/api/admin/users/', {'q': protected.username}).json()['total'], 0)
        self.assertEqual(self.write(protected_url, method='delete').status_code, 404)
        self.assertEqual(self.write(protected_url, self.user_payload(protected), method='patch').status_code, 404)
        self.assertEqual(self.write(member_url, self.user_payload(self.member, role='admin'), method='patch').status_code, 403)
        self.client.force_login(protected)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertNotContains(self.client.get('/api/admin/users/'), protected.username)
        self.assertEqual(self.write(member_url, self.user_payload(self.member, role='admin'), method='patch').status_code, 200)
        self.assertEqual(self.write(member_url, self.user_payload(self.member, role='user'), method='patch').status_code, 200)
        self.assertEqual(self.write(member_url, self.user_payload(self.member, role='superadmin'), method='patch').status_code, 400)

    def test_configure_site_admins_keeps_one_superadmin_and_preserves_accounts(self):
        current = User.objects.create_superuser('operator_case', password='Old-Admin-321!', email='member@example.test')
        User.objects.create_superuser('legacy_superuser', password='Old-Admin-321!')
        first, second = 'NewOwner-Strong-21!', 'Admin-Strong-34!'
        target = 'xyserver.management.commands.configure_site_admins.getpass'
        with patch(target, side_effect=[first, first, second, second]):
            call_command('configure_site_admins', superadmin='owner_case', admin='operator_case', stdout=io.StringIO())
        current.refresh_from_db()
        self.assertTrue(current.is_staff and current.check_password(second))
        self.assertEqual(current.email, 'member@example.test')
        self.assertFalse(current.is_superuser)
        self.assertEqual(list(User.objects.filter(is_superuser=True).values_list('username', flat=True)), ['owner_case'])
        self.client.force_login(User.objects.get(username='owner_case'))
        self.assertContains(self.client.get('/api/admin/users/'), 'operator_case')

    def test_release_sync_checks_digest_and_only_updates_on_success(self):
        endpoint = '/api/admin/release-downloads/word/'
        path = '/downloads/resources/word'
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint).status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        content = b'MZ new fixture'
        metadata = {'id': 10, 'tag_name': 'v-test', 'assets': [{
            'id': 25, 'name': 'WordUpdater_Setup.exe', 'size': len(content),
            'digest': 'sha256:' + hashlib.sha256(content).hexdigest(),
            'browser_download_url': 'https://github.com/Xymircai/Xycabin-Addins/releases/download/v-test/WordUpdater_Setup.exe',
        }]}
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            with patch('xyserver.release_assets.open_github', side_effect=[io.BytesIO(json.dumps(metadata).encode()), io.BytesIO(content)]):
                result = self.write(endpoint)
                self.assertEqual(result.status_code, 200)
            data = self.client.get('/api/bootstrap/').json()['public']
            self.assertEqual(data['downloads']['word']['default'], path)
            self.assertEqual(data['products'][0]['download_version'], 'v-test')
            with patch('xyserver.release_assets.open_github', side_effect=[io.BytesIO(json.dumps(metadata).encode()), io.BytesIO(b'corrupt')]):
                self.assertEqual(self.write(endpoint).status_code, 400)
            download = self.client.get(path)
            self.assertEqual(b''.join(download.streaming_content), content)
            download.close()
        self.client.logout()
        self.assertEqual(self.client.get(path).status_code, 401)

    def test_release_sync_uses_local_mirror_without_github(self):
        endpoint = '/api/admin/release-downloads/word/'
        content = b'MZ mirror fixture'
        digest = hashlib.sha256(content).hexdigest()
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)), \
                patch.dict('os.environ', {'XYCABIN_RELEASE_MIRROR_URL': ''}):
            directory = Path(folder) / 'release-mirror'
            filename = 'WordUpdater_Setup.exe'
            local_asset = directory / 'assets' / digest / filename
            local_asset.parent.mkdir(parents=True)
            local_asset.write_bytes(content)
            manifest = {'repository': 'Xymircai/Xycabin-Addins', 'id': 99, 'tag_name': 'v-mirror', 'assets': [{
                'id': 101, 'name': filename, 'size': len(content), 'digest': 'sha256:' + digest,
            }]}
            (directory / 'latest.json').write_text(json.dumps(manifest), encoding='utf-8')
            with patch('xyserver.release_assets.open_github', side_effect=AssertionError('GitHub is unreachable')):
                self.assertEqual(self.client.get('/api/admin/release-downloads/').json()['source'], 'local-mirror')
                result = self.write(endpoint)
                self.assertEqual(result.status_code, 200)
                self.assertEqual(result.json()['item']['source'], 'local-mirror')
                local_asset.write_bytes(b'MZ wrong contents')
                self.assertEqual(self.write(endpoint).status_code, 400)
            download = self.client.get('/downloads/resources/word')
            self.assertEqual(b''.join(download.streaming_content), content)
            download.close()

    def test_admin_replaces_release_attachment_with_local_file(self):
        url = '/api/admin/release-downloads/word/'
        content = b'local file bytes'

        def upload(version, data=content, filename='WordUpdater notes.txt'):
            return self.client.post(url, {'version': version, 'file': SimpleUploadedFile(filename, data)},
                                    HTTP_X_CSRFTOKEN=self.csrf)

        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(upload('1.2.3.4').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)), \
                patch('xyserver.release_assets.open_github', side_effect=AssertionError('Unexpected GitHub request')):
            result = upload('1.2.3.4')
            self.assertEqual(result.status_code, 200)
            self.assertEqual(result.json()['item']['source'], 'local-upload')
            self.assertEqual(upload('bad-version').status_code, 400)
            self.assertEqual(upload('1.2.3.5', b'').status_code, 400)
            self.assertEqual(upload('1.2.3.5', b'plain bytes', 'extensionless').status_code, 200)
            download = self.client.get('/downloads/resources/word')
            self.assertEqual(b''.join(download.streaming_content), b'plain bytes')
            self.assertIn('extensionless', download['Content-Disposition'])
            self.assertEqual(download['Content-Type'], 'application/octet-stream')
            download.close()
            self.assertEqual(self.client.get('/update/manifest.json').json()['products']['word']['version'], '1.2.3.5')

    def test_admin_download_settings_remain_independent_of_content(self):
        slug = 'word'
        endpoint = f'/api/admin/resources/{slug}/download-settings/'
        direct = 'https://example.test/word.exe'
        baidu = 'https://pan.baidu.com/s/example'
        fields = {'direct_download_url': direct, 'baidu_download_url': baidu, 'filename': 'WordUpdater_Setup.exe'}
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, fields, method='patch').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {**fields, 'direct_download_url': '/downloads/Other.exe'}, method='patch').status_code, 400)
        item = self.write(endpoint, {**fields, 'name': 'Ignored'}, method='patch').json()['item']
        self.assertEqual(item['name'], 'WordUpdater')
        for key in fields:
            item.pop(key)
        item.pop('download_url', None)
        item['summary'] = '新的使用说明'
        saved = self.write(f'/api/admin/resources/{slug}/', item, method='patch').json()['item']
        self.assertEqual(saved['summary'], '新的使用说明')
        for key, value in fields.items():
            self.assertEqual(saved[key], value)
        self.assertRedirects(self.client.get(f'/downloads/resources/{slug}'), direct, fetch_redirect_response=False)
        self.assertRedirects(self.client.get(f'/downloads/resources/{slug}/baidu'), baidu, fetch_redirect_response=False)
        empty = Category.objects.create(slug='empty-test', name='空分类', visible=True)
        self.assertIn(empty.slug, [item['id'] for item in self.client.get('/api/bootstrap/').json()['public']['categories']])

    def test_navigation_pane_preferences_do_not_hide_public_categories(self):
        endpoint = '/api/admin/navigation-pane/'
        hidden = ['tools', 'category/custom-pane', 'learning']
        Category.objects.create(slug='custom-pane', name='自定义导航分类')
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {'hidden': hidden}, method='patch').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {'hidden': [[]]}, method='patch').status_code, 400)
        self.assertEqual(self.write(endpoint, {'hidden': ['unknown-page']}, method='patch').status_code, 400)
        SiteSettings.objects.create(key='navigation_pane', data={'hidden': ['welcome', 'tools', 'admin']})
        self.assertEqual(self.client.get(endpoint).json()['hidden'], ['welcome', 'tools', 'admin'])
        self.assertEqual(self.write(endpoint, {'hidden': hidden}, method='patch').status_code, 200)
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(set(public['navigation_hidden']), set(hidden))
        self.assertIn('tools', [category['id'] for category in public['categories']])
        self.assertIn('custom-pane', [category['id'] for category in public['categories']])
        self.assertEqual(self.write('/api/admin/categories/custom-pane/', method='delete').status_code, 200)
        self.assertNotIn('category/custom-pane', self.client.get(endpoint).json()['hidden'])

    def test_public_update_manifest_follows_active_download_sources(self):
        url = '/update/manifest.json'
        guest = Client()
        with (TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)),
              patch('xyserver.views.site_delivery', return_value=('', {'excel': {'version': '0.9.9.7'}}))):
            from .release_assets import RELEASE_ASSETS, release_file
            eas = Resource.objects.get(slug='eas-login-helper')
            eas.data['version'] = '待补充'
            eas.save(update_fields=['data'])
            entry = {'tag': 'v0.9.9.9', 'sha256': 'a' * 64, 'filename': 'WordUpdater_Setup.exe',
                     'published_on': '2026-12-01'}
            installed = release_file('word', entry)
            installed.parent.mkdir(parents=True)
            installed.write_bytes(b'fixture')
            SiteSettings.objects.create(key='release_attachments', data={'word': entry})
            response = guest.get(url)
            self.assertEqual(response.status_code, 200)
            self.assertIn('no-store', response['Cache-Control'])
            data = response.json()
            self.assertEqual(data['schema'], 1)
            self.assertEqual(data['products']['word']['published_on'], '2026-12-01')
            self.assertNotIn('published_on', data['products']['excel'])
            self.assertEqual({key: {field: value[field] for field in ('version', 'download_page')}
                              for key, value in data['products'].items()}, {
                'word': {'version': '0.9.9.9', 'download_page': '/#guide/word/downloads'},
                'excel': {'version': '0.9.9.7', 'download_page': '/#guide/excel/downloads'},
            })
            self.assertEqual(guest.get('/updates/word.json').json(), {
                'product': 'word', 'version': '0.9.9.9', 'downloadPage': '/#guide/word/downloads', 'notes': '',
            })
            excel_update = guest.get('/updates/excel.json').json()
            self.assertEqual(excel_update, {
                'product': 'excel', 'version': '0.9.9.7', 'downloadPage': '/#guide/excel/downloads',
                'notes': data['products']['excel']['notes'],
            })
            self.assertEqual(guest.get('/update.json').json(), excel_update)
            self.assertEqual({item['filename'] for item in data['files'].values()}, set(RELEASE_ASSETS.values()))
            self.assertEqual(data['files']['resource:image-to-editable-ppt']['version'], '0.4.0')
            self.assertEqual(data['files']['resource:ppt-master']['version'], '6.8.0')
            self.assertEqual(data['files']['resource:eas-login-helper']['version'], '0.2.2')
            standalone = WelcomeDownload.objects.create(name='单独首页文件', download_url='https://example.test/file.zip')
            self.assertNotIn(f'welcome:{standalone.pk}', guest.get(url).json()['files'])
            self.assertEqual(guest.head(url).status_code, 200)
            self.assertEqual(guest.get('/downloads/resources/word').status_code, 401)
            installed.unlink()
            self.assertNotIn('word', guest.get(url).json()['products'])
            self.assertEqual(guest.get('/updates/word.json').status_code, 404)
            self.assertIsNone(guest.get(url).json()['files']['resource:word']['version'])
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            settings_url = '/api/admin/resources/word/download-settings/'
            data = {'direct_download_url': 'https://example.test/word.exe', 'direct_download_version': 'bad'}
            self.assertEqual(self.write(settings_url, data, method='patch').status_code, 400)
            data['direct_download_version'] = '0.9.10.0'
            self.assertEqual(self.write(settings_url, data, method='patch').status_code, 200)
            self.assertEqual(guest.get(url).json()['products']['word']['version'], '0.9.10.0')
            self.assertNotIn('published_on', guest.get(url).json()['products']['word'])
            self.assertEqual(self.write(settings_url, {'direct_download_url': 'https://example.test/changed.exe'},
                                        method='patch').status_code, 200)
            self.assertNotIn('word', guest.get(url).json()['products'])

    def test_update_manifest_covers_new_managed_downloads_and_respects_visibility(self):
        url = '/update/manifest.json'
        guest = Client()
        category = Category.objects.get(slug='tools')
        direct = Resource.objects.create(slug='new-catalog-download', category=category, data={
            'name': 'New download', 'filename': 'new-tool.zip', 'direct_download_url': 'https://example.test/new-tool.zip',
            'version': '1.4.0', 'guides': [],
        })
        draft = Resource.objects.create(slug='catalog-draft', category=category, visible=False, data={
            'name': 'Draft download', 'filename': 'draft.zip', 'version': '2.0.0', 'guides': [],
        })
        Resource.objects.create(slug='guide-only', category=category, data={
            'name': 'Guide without a download', 'version': '1.0.0', 'guides': [],
        })
        tool = Resource.objects.create(slug='submission-manifest', category=category, data={
            'name': 'Approved file', 'version': '待补充', 'guides': [],
        })
        submission = UploadSubmission.objects.create(resource=tool, uploader=self.member,
                                                     uploader_name=self.member.username, title='Approved file',
                                                     filename='approved.md', size=6, status=UploadSubmission.Status.APPROVED)
        with TemporaryDirectory() as directory, override_settings(RUNTIME_ROOT=Path(directory)):
            path = storage_path(submission)
            path.parent.mkdir()
            path.write_bytes(b'# Test')
            files = guest.get(url).json()['files']
            self.assertEqual(files[f'resource:{direct.slug}']['version'], '1.4.0')
            self.assertIsNone(files[f'resource:{tool.slug}']['version'])
            self.assertTrue(files[f'resource:{tool.slug}']['available'])
            self.assertNotIn('filename', files[f'resource:{tool.slug}'])
            self.assertNotIn(f'resource:{draft.slug}', files)
            self.assertNotIn('resource:guide-only', files)
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            self.assertEqual(self.write(f'/api/admin/resources/{tool.slug}/download-settings/',
                                        {'version': '1.2.0'}, method='patch').status_code, 200)
            self.assertEqual(guest.get(url).json()['files'][f'resource:{tool.slug}']['version'], '1.2.0')
            all_files = self.client.get(url).json()['files']
            self.assertEqual(all_files[f'resource:{tool.slug}']['filename'], 'approved.md')
            self.assertEqual(all_files[f'resource:{draft.slug}']['version'], '2.0.0')
            self.assertFalse(all_files[f'resource:{draft.slug}']['available'])
            category.visible = False
            category.save(update_fields=['visible'])
            self.assertNotIn(f'resource:{direct.slug}', guest.get(url).json()['files'])
            self.assertIn(f'resource:{direct.slug}', self.client.get(url).json()['files'])

    def test_visit_totals_and_admin_details_distinguish_shared_account_devices(self):
        self.use_generated_page()
        summary = '/api/visits/summary/'
        details = '/api/admin/visits/'
        self.assertEqual(self.client.get(summary).status_code, 401)
        self.client.get('/')
        self.assertFalse(SiteVisit.objects.exists())
        self.client.force_login(self.member)
        self.client.get('/?preview=sidebar')
        self.assertFalse(SiteVisit.objects.exists())
        header = {'REMOTE_ADDR': '192.0.2.1', 'HTTP_X_FORWARDED_FOR': '198.51.100.9',
                  'HTTP_USER_AGENT': 'Mozilla/5.0 (Windows NT 10.0) Chrome/128.0'}
        with patch('xyserver.visits.timezone.now', return_value=timezone.now().replace(minute=1)):
            self.client.get('/', **header)
            self.client.get('/', **header)
        self.assertEqual(SiteVisit.objects.count(), 1)
        same_browser = self.client.cookies['xycabin_browser'].value
        self.client.logout()
        self.client.force_login(self.member)
        self.client.cookies['xycabin_browser'] = same_browser
        self.client.get('/', **header)
        another = Client()
        another.force_login(self.member)
        another.get('/', REMOTE_ADDR='2001:db8::1', HTTP_USER_AGENT='Mozilla/5.0 (iPhone) Safari/604.1')
        self.assertEqual(self.client.get(details).status_code, 403)
        for period in ('day', 'week', 'month', 'year'):
            response = self.client.get(summary, {'period': period})
            self.assertEqual(response.json()['total'], 2, period)
            self.assertTrue(response.json()['points'])
            self.assertNotIn('192.0.2.1', response.content.decode())
        today = timezone.localdate()
        for start in (today - timedelta(days=100), today - timedelta(days=360)):
            custom = self.client.get(summary, {'period': 'custom', 'start': start, 'end': today})
            self.assertEqual(custom.json()['total'], 2)
        self.assertEqual(self.client.get(summary, {'period': 'custom', 'start': '2026-02-30', 'end': today}).status_code, 400)
        self.client.force_login(self.admin)
        data = self.client.get(details).json()
        self.assertEqual(data['total'], 3)
        self.assertEqual({row['ip'] for row in data['items']}, {'192.0.2.1', '2001:db8::1'})
        self.assertEqual({row['device'] for row in data['items']}, {'Windows · Chrome', 'iPhone · Safari'})
        self.assertEqual(len({row['browser'] for row in data['items']}), 2)
        self.assertEqual(len({row['session'] for row in data['items']}), 3)
        self.client.get('/')
        matched = self.client.get(details, {'account': ' MEMBER_', 'period': 'day', 'page': 99}).json()
        self.assertEqual(matched['total'], 3)
        self.assertEqual(matched['page'], 1)
        self.assertTrue(all(row['username'] == self.member.username for row in matched['items']))
        self.assertEqual(self.client.get(details, {'account': 'admin'}).json()['total'], 1)
        self.assertEqual(self.client.get(details, {'account': 'no-such-account'}).json()['items'], [])
        self.assertEqual(self.client.get(details, {'account': 'x' * 151}).status_code, 400)

    def test_recycle_restore_and_expiration_keep_then_remove_owned_uploads(self):
        endpoint = '/api/admin/recycle/'
        item = Resource.objects.get(slug='image-to-editable-ppt')
        upload = UploadSubmission.objects.create(resource=item, uploader=self.member, uploader_name=self.member.username,
                                                  category=item.category, category_name=item.category.name, title=item.data['name'],
                                                  description='test', filename='upload.zip', size=3, status='approved')
        guide = item.data['guides'][0]['id']
        tutorial = SubmissionTutorial.objects.create(resource=item, guide_id=guide, filename='demo.gif')
        resource_url = f'/api/admin/resources/{item.slug}/'
        restore_url = f'{endpoint}{item.slug}/restore/'
        self.client.force_login(self.member)
        self.assertEqual(self.client.get(endpoint).status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.client.get(endpoint).json()['days'], 7)
        self.assertEqual(self.write(endpoint, {'days': 0}, method='patch').status_code, 400)
        with TemporaryDirectory() as root, override_settings(RUNTIME_ROOT=Path(root)):
            upload_file, tutorial_file = storage_path(upload), tutorial_upload_path(tutorial.pk)
            for file in (upload_file, tutorial_file):
                file.parent.mkdir(exist_ok=True)
                file.write_bytes(b'abc')
            self.assertEqual(self.write(resource_url, method='delete').status_code, 200)
            item.refresh_from_db()
            self.assertEqual(item.purge_at - item.trashed_at, timedelta(days=7))
            self.assertEqual(self.client.get(f'/downloads/resources/{item.slug}').status_code, 404)
            self.assertEqual(self.client.get(f'/media/submission-tutorials/{tutorial.pk}').status_code, 404)
            purge_expired()
            self.assertTrue(upload_file.exists() and tutorial_file.exists())
            self.assertEqual(self.write(restore_url).status_code, 200)
            self.assertTrue(Resource.active().filter(pk=item.pk).exists())
            self.assertEqual(self.write(endpoint, {'days': 2}, method='patch').status_code, 200)
            self.assertEqual(self.write(resource_url, method='delete').status_code, 200)
            item.refresh_from_db()
            self.assertEqual(item.purge_at - item.trashed_at, timedelta(days=2))
            Resource.objects.filter(pk=item.pk).update(purge_at=timezone.now() - timedelta(seconds=1))
            self.assertEqual(self.write(restore_url).status_code, 400)
            purge_expired()
            self.assertFalse(upload_file.exists() or tutorial_file.exists())
            self.assertFalse(UploadSubmission.objects.filter(pk=upload.pk).exists())
            self.assertFalse(SubmissionTutorial.objects.filter(pk=tutorial.pk).exists())
            self.assertFalse(Resource.objects.filter(pk=item.pk).exists())
        call_command('bootstrap_site', stdout=io.StringIO())
        self.assertFalse(Resource.objects.filter(slug=item.slug).exists())

    @override_settings(EMAIL_BACKEND='django.core.mail.backends.locmem.EmailBackend')
    def test_registration_approval_activates_account_and_sends_or_retries_notice(self):
        from django.core import mail
        self.disable_email_verification()
        payload = self.registration_payload(self.challenge('register'))
        self.assertEqual(self.write('/api/auth/register/', payload).status_code, 201)
        account = User.objects.get(username=payload['username'])
        login_data = {'username': account.username, 'password': payload['password'], 'captcha': 'AAAA',
                      'captcha_id': self.challenge()}
        denied = self.write('/api/auth/login/', login_data)
        self.assertEqual(denied.status_code, 403)
        self.assertIn('正在审核', denied.json()['message'])
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        review = f'/api/admin/users/{account.pk}/registration/'
        self.assertEqual(self.write(review, {'action': 'approve'}).status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertContains(self.client.get('/api/admin/users/?registration=pending'), account.username)
        with patch('xyserver.registration_review.registration_mail_connection', side_effect=ValidationError('SMTP unavailable')):
            result = self.write(review, {'action': 'approve'})
        self.assertEqual(result.status_code, 200)
        self.assertFalse(result.json()['email_sent'])
        self.assertContains(self.client.get('/api/admin/users/?notification=unsent'), account.username)
        with patch('xyserver.registration_review.registration_mail_connection',
                   side_effect=lambda: (mail.get_connection(), 'sender@example.test')):
            self.assertTrue(self.write(review, {'action': 'retry-email'}).json()['email_sent'])
            self.assertTrue(self.write(review, {'action': 'retry-email'}).json()['email_sent'])
        self.assertEqual(len(mail.outbox), 1)
        self.assertEqual(mail.outbox[0].to, [account.email])
        self.assertEqual(self.write(review, {'action': 'approve'}).status_code, 409)
        self.client.logout()
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        login_data['captcha_id'] = self.challenge()
        self.assertEqual(self.write('/api/auth/login/', login_data).json()['user']['role'], 'user')

    def test_disabled_account_loses_session(self):
        self.login('member_test')
        User.objects.filter(pk=self.member.pk).update(is_active=False)
        self.assertIsNone(self.client.get('/api/auth/session/').json()['user'])

    def test_settings_are_persistent_and_registration_switch_applies(self):
        self.login()
        data = {'site_title': 'New Cabin', 'site_intro': 'Persistent description', 'registration_enabled': False, 'session_hours': 6}
        self.assertEqual(self.write('/api/admin/settings/', data, method='patch').status_code, 200)
        self.assertEqual(self.client.get('/api/bootstrap/').json()['public']['site']['title'], 'New Cabin')
        guest = Client(enforce_csrf_checks=True)
        token = guest.get('/api/bootstrap/').json()['csrf_token']
        self.assertEqual(self.write('/api/auth/register/', client=guest, token=token).status_code, 403)

    def test_old_website_brand_is_updated_on_read(self):
        self.client.force_login(self.member)
        settings = SiteSettings.objects.get(key='main')
        settings.data.update(site_title='XyCabin', site_intro='打开 XyCabin 指南')
        settings.save(update_fields=['data'])
        product = Resource.objects.get(slug='word')
        product.data['versions'][0]['summary'] = 'XyCabin 使用指南'
        product.save(update_fields=['data'])
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(public['site']['title'], 'AuditCabin')
        self.assertEqual(public['site']['intro'], '打开 AuditCabin 指南')
        word = next(item for item in public['products'] if item['id'] == 'word')
        self.assertEqual(word['versions'][0]['summary'], 'AuditCabin 使用指南')
        settings.refresh_from_db()
        self.assertEqual(settings.data['site_title'], 'XyCabin')

    def test_category_resource_and_guides_crud_reflects_public_site(self):
        self.login()
        category = {'id': 'new-tools', 'name': '新分类', 'caption': '说明', 'icon': 'tools', 'position': 5, 'visible': True}
        self.assertEqual(self.write('/api/admin/categories/', category).status_code, 201)
        resource = {'id': 'new-resource', 'category': 'new-tools', 'name': '新资源', 'version': '1.0', 'summary': '摘要', 'purpose': '介绍', 'filename': 'new.zip', 'download_url': 'https://example.test/new.zip', 'position': 5, 'visible': True, 'guides': [{'title': '新功能', 'summary': '说明', 'steps': ['步骤一'], 'note': ''}]}
        self.assertEqual(self.write('/api/admin/resources/', resource).status_code, 201)
        resource['guides'][0]['title'] = '已修改功能'
        self.assertEqual(self.write('/api/admin/resources/new-resource/', resource, method='patch').status_code, 200)
        site = self.client.get('/api/bootstrap/').json()['public']
        found = next(r for r in site['catalog'] if r['id'] == 'new-resource')
        self.assertEqual(found['guides'][0]['title'], '已修改功能')
        self.assertEqual(self.write('/api/admin/categories/new-tools/', method='delete').status_code, 400)
        self.assertEqual(self.write('/api/admin/resources/new-resource/', method='delete').status_code, 200)
        self.assertEqual(self.write('/api/admin/categories/new-tools/', method='delete').status_code, 400)
        Resource.objects.filter(slug='new-resource').update(purge_at=timezone.now() - timedelta(seconds=1))
        purge_expired()
        self.assertEqual(self.write('/api/admin/categories/new-tools/', method='delete').status_code, 200)

    def test_catalog_resource_groups_are_managed_within_their_category(self):
        skills = '/api/admin/categories/skills/groups/'
        tools = '/api/admin/categories/tools/groups/'
        resource = '/api/admin/resources/ppt-master/group/'
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(skills, {'name': '文稿', 'position': 10}).status_code, 403)
        self.login()
        group = self.write(skills, {'name': '文稿', 'position': 10}).json()['item']['id']
        other = self.write(tools, {'name': '登录工具', 'position': 10}).json()['item']['id']
        self.assertEqual(self.write('/api/admin/categories/addins/groups/', {'name': '加载项', 'position': 0})
                         .status_code, 404)
        self.assertEqual(self.write(resource, {'group': other}, method='patch').status_code, 400)
        self.assertEqual(self.write(resource, {'group': group}, method='patch').status_code, 200)
        self.assertEqual(self.write(skills + str(group) + '/', {'name': '演示文稿', 'position': 1}, method='patch')
                         .status_code, 200)
        public = self.client.get('/api/bootstrap/').json()['public']
        category = next(item for item in public['categories'] if item['id'] == 'skills')
        self.assertEqual(category['groups'], [{'id': group, 'name': '演示文稿', 'position': 1}])
        self.assertEqual(next(item for item in public['catalog'] if item['id'] == 'ppt-master')['group'], group)
        self.assertEqual(self.write(skills + str(group) + '/', method='delete').status_code, 200)
        self.assertIsNone(Resource.active().get(slug='ppt-master').group_id)

    def test_builtin_release_version_is_protected(self):
        self.login()
        resource = Resource.objects.get(slug='word')
        data = {**resource.data, 'id': 'word', 'category': 'addins', 'position': 0, 'visible': True, 'version': '999.0.0.0'}
        self.assertEqual(self.write('/api/admin/resources/word/', data, method='patch').status_code, 200)
        resource.refresh_from_db()
        self.assertNotEqual(resource.data['version'], '999.0.0.0')

    def test_addins_can_be_trashed_restored_and_category_deleted_after_purge(self):
        category_url = '/api/admin/categories/addins/'
        word_url = '/api/admin/resources/word/'
        excel_url = '/api/admin/resources/excel/'
        recycle_url = '/api/admin/recycle/'
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(word_url, method='delete').status_code, 403)
        self.assertEqual(self.write(category_url, method='delete').status_code, 403)
        self.login()
        self.assertEqual(self.write(category_url, method='delete').status_code, 400)
        self.assertEqual(self.write(word_url, method='delete').status_code, 200)

        def public_products():
            return [product['id'] for product in self.client.get('/api/bootstrap/').json()['public']['products']]

        self.assertEqual(public_products(), ['excel'])
        self.assertEqual(self.client.get('/downloads/resources/word/baidu').status_code, 404)
        self.assertNotIn('resource:word', self.client.get('/update/manifest.json').json()['files'])
        self.assertEqual(self.client.get(recycle_url).json()['items'][0]['id'], 'word')
        self.assertEqual(self.write(recycle_url + 'word/restore/').status_code, 200)
        self.assertEqual(public_products(), ['word', 'excel'])

        self.assertEqual(self.write(word_url, method='delete').status_code, 200)
        self.assertEqual(self.write(excel_url, method='delete').status_code, 200)
        self.assertEqual(public_products(), [])
        self.assertEqual(self.write(category_url, method='delete').status_code, 400)
        Resource.objects.filter(slug__in=('word', 'excel')).update(purge_at=timezone.now() - timedelta(seconds=1))
        with TemporaryDirectory() as root, override_settings(RUNTIME_ROOT=Path(root)):
            purge_expired()
        self.assertEqual(self.write(category_url, method='delete').status_code, 200)
        call_command('bootstrap_site', stdout=io.StringIO())
        self.assertFalse(Category.objects.filter(slug='addins').exists())
        self.assertFalse(Resource.objects.filter(slug__in=('word', 'excel')).exists())
        self.assertEqual(public_products(), [])

    def test_download_path_and_runtime_database_are_not_public(self):
        self.assertEqual(self.client.get('/downloads/xycabin.sqlite3').status_code, 404)
        self.assertEqual(self.client.get('/build/runtime/xycabin.sqlite3').status_code, 404)
        self.assertEqual(self.client.get('/src/xyserver/settings.py').status_code, 404)

    def submission_form(self, **overrides):
        return {'category': 'skills', 'file_type': 'md', 'title': '示例投稿',
                'version': '1.0', 'description': '用于测试发布与审核。',
                'file': SimpleUploadedFile('示例 Skill.md', b'# Test skill'), **overrides}

    def submit_example(self):
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        response = self.client.post('/api/uploads/', self.submission_form(), HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(response.status_code, 201, response.content)
        return response.json()['item']

    def test_submission_stays_private_until_admin_approval(self):
        self.assertEqual(self.client.get('/api/uploads/').status_code, 401)
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            submission = self.submit_example()
            identity = submission['id']
            future_slug = 'submission-' + identity.replace('-', '')
            review = f'/api/admin/uploads/{identity}/'
            private_file = f'/downloads/review/{identity}'
            public_file = f'/downloads/resources/{future_slug}'
            self.assertEqual(submission['status'], 'pending')
            self.assertEqual(self.client.get('/api/uploads/').json()['items'][0]['id'], identity)
            self.assertNotContains(self.client.get('/api/bootstrap/'), future_slug)
            self.assertEqual(self.client.get(public_file).status_code, 404)
            self.assertEqual(self.client.get(private_file).status_code, 403)
            self.assertEqual(self.write(review, {'status': 'approved'}, method='patch').status_code, 403)
            self.client.force_login(self.other)
            self.assertEqual(self.client.get('/api/uploads/').json()['items'], [])
            response = self.client.get(private_file)
            content = b''.join(response.streaming_content)
            response.close()
            self.assertEqual(content, b'# Test skill')
            item = self.client.get('/api/admin/uploads/?status=pending').json()['items'][0]
            self.assertEqual(item['uploader'], self.member.username)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            response = self.write(review, {'status': 'approved', 'review_note': '审核通过'}, method='patch')
            self.assertEqual(response.status_code, 200, response.content)
            self.assertEqual(response.json()['item']['published_slug'], future_slug)
            self.assertEqual(self.write(review, {'status': 'approved'}, method='patch').status_code, 409)
            self.assertEqual(Resource.objects.filter(slug=future_slug, category__slug='skills').count(), 1)
            self.assertTrue(AuditEvent.objects.filter(action='upload.approve', target=identity).exists())
            self.client.logout()
            self.assertNotContains(self.client.get('/api/bootstrap/'), future_slug)
            self.assertEqual(self.client.get(public_file).status_code, 401)
            self.client.force_login(self.member)
            self.assertContains(self.client.get('/api/bootstrap/'), future_slug)
            self.assertEqual(self.client.get('/api/uploads/').json()['items'][0]['review_note'], '审核通过')
            response = self.client.get(public_file)
            self.assertIn('attachment', response['Content-Disposition'])
            self.assertEqual(b''.join(response.streaming_content), content)
            response.close()
            Resource.objects.filter(slug=future_slug).update(visible=False)
            self.assertEqual(self.client.get(public_file).status_code, 404)

    def test_submission_validates_file_and_rejection_reason(self):
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            self.client.force_login(self.member)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            bad = self.submission_form(file=SimpleUploadedFile('invalid.md', b'\x00\xff'))
            self.assertEqual(self.client.post('/api/uploads/', bad).status_code, 403)
            bad = self.submission_form(file=SimpleUploadedFile('invalid.md', b'\x00\xff'))
            self.assertEqual(self.client.post('/api/uploads/', bad, HTTP_X_CSRFTOKEN=self.csrf).status_code, 400)
            bad = self.submission_form(category='tools', file_type='exe', file=SimpleUploadedFile('setup.exe', b'MZ'))
            self.assertEqual(self.client.post('/api/uploads/', bad, HTTP_X_CSRFTOKEN=self.csrf).status_code, 400)
            with override_settings(SUBMISSION_MAX_BYTES=3):
                response = self.client.post('/api/uploads/', self.submission_form(), HTTP_X_CSRFTOKEN=self.csrf)
                self.assertEqual(response.status_code, 400)
            self.assertFalse(UploadSubmission.objects.exists())
            self.assertEqual(list(Path(folder).iterdir()), [])
            submission = self.submit_example()
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            url = f"/api/admin/uploads/{submission['id']}/"
            self.assertEqual(self.write(url, {'status': 'rejected'}, method='patch').status_code, 400)
            response = self.write(url, {'status': 'rejected', 'review_note': '请补充运行说明'}, method='patch')
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json()['item']['published_slug'], '')
            self.assertFalse(Resource.objects.filter(submission__id=submission['id']).exists())
            self.client.force_login(self.member)
            item = self.client.get('/api/uploads/').json()['items'][0]
            self.assertEqual((item['status'], item['review_note']), ('rejected', '请补充运行说明'))

    def test_submission_category_and_format_matrix(self):
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        Category.objects.create(slug='custom', name='自定义分类')
        endpoint = '/api/uploads/'
        eligibility = {item['id']: item['file_types'] for item in self.client.get(endpoint).json()['categories']}
        self.assertEqual(set(eligibility), {'skills', 'tools'})
        self.assertEqual(eligibility['skills'], ['md'])
        self.assertTrue({'exe', 'py', 'bat', 'zip'}.issubset(eligibility['tools']))
        archive = io.BytesIO()
        with ZipFile(archive, 'w') as zipfile:
            zipfile.writestr('readme.txt', 'Test archive')
        executable = b'MZ' + bytes(58) + (64).to_bytes(4, 'little') + b'PE\x00\x00'
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            for category, kind, name, content, expected in (
                ('addins', 'md', 'skill.md', b'# Skill', 400),
                ('custom', 'py', 'tool.py', b'print(1)', 400),
                ('skills', 'zip', 'skill.zip', archive.getvalue(), 400),
                ('skills', 'md', 'skill.txt', b'# Skill', 400),
                ('tools', 'md', 'skill.md', b'# Skill', 400),
                ('tools', 'zip', 'tool.zip', b'not an archive', 400),
                ('tools', 'py', 'tool.py', b'\x00\xff', 400),
                ('skills', 'md', 'SKILL.MD', '# 中文'.encode('utf-8'), 201),
                ('tools', 'exe', 'tool.exe', executable, 201),
                ('tools', 'py', 'tool.py', b'print(1)\n', 201),
                ('tools', 'bat', 'tool.bat', '@echo off\r\necho 完成'.encode('gb18030'), 201),
                ('tools', 'ps1', 'tool.ps1', 'Write-Output "OK"'.encode('utf-16'), 201),
                ('tools', 'zip', 'tool.zip', archive.getvalue(), 201),
            ):
                with self.subTest(category=category, kind=kind, file=name):
                    form = self.submission_form(category=category, file_type=kind, file=SimpleUploadedFile(name, content))
                    response = self.client.post(endpoint, form, HTTP_X_CSRFTOKEN=self.csrf)
                    self.assertEqual(response.status_code, expected, response.content)
            self.assertEqual(UploadSubmission.objects.count(), 6)
            self.assertEqual(len(list((Path(folder) / 'submissions').iterdir())), 6)

    def test_admin_submission_formats_override_defaults(self):
        endpoint = '/api/admin/submission-formats/'
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        rules = {'skills': None, 'tools': [' .TAR.GZ ', 'dat', 'DAT']}
        self.assertEqual(self.write(endpoint, rules, method='patch').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {'skills': ['../exe'], 'tools': ['py']}, method='patch').status_code, 400)
        self.assertEqual(self.write(endpoint, {'skills': [], 'tools': None}, method='patch').status_code, 400)
        saved = self.write(endpoint, rules, method='patch')
        self.assertEqual(saved.json()['item'], {'skills': None, 'tools': ['tar.gz', 'dat']})
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        categories = self.client.get('/api/uploads/').json()['categories']
        self.assertEqual({item['id']: item['file_types'] for item in categories}, saved.json()['item'])
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            cases = [('skills', '*', 'file-without-extension', 201), ('skills', '*', 'guide.pdf', 201),
                     ('tools', 'tar.gz', 'package.tar.gz', 201), ('tools', 'dat', 'tool.dat', 201),
                     ('tools', 'exe', 'tool.exe', 400), ('addins', '*', 'tool.dat', 400)]
            for group, kind, name, expected in cases:
                form = self.submission_form(category=group, file_type=kind,
                                            file=SimpleUploadedFile(name, b'binary\x00fixture'))
                response = self.client.post('/api/uploads/', form, HTTP_X_CSRFTOKEN=self.csrf)
                self.assertEqual(response.status_code, expected, response.content)

    def test_approved_author_controls_only_guides_and_demo_media(self):
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            submitted = self.submit_example()
            identity = submitted['id']
            endpoint = f'/api/uploads/{identity}/guide/'
            self.assertFalse(submitted['can_edit_guide'])
            self.assertEqual(self.client.get(endpoint).status_code, 404)
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            reviewed = self.write(f'/api/admin/uploads/{identity}/', {'status': 'approved'}, method='patch')
            slug = reviewed.json()['item']['published_slug']
            self.assertEqual(self.client.get(endpoint).status_code, 404)
            self.client.force_login(self.member)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            self.assertTrue(self.client.get('/api/uploads/').json()['items'][0]['can_edit_guide'])
            initial = self.client.get(endpoint).json()
            first = initial['guides'][0]
            first.update(title='新功能', summary='新的使用说明', steps=['启动工具', '执行操作'])
            result = self.write(endpoint, {**initial, 'title': '企图修改资源名'}, method='patch')
            self.assertEqual(result.status_code, 200, result.content)
            self.assertEqual(result.json()['title'], submitted['title'])
            self.assertEqual(self.write(endpoint, initial, method='patch').status_code, 409)
            target = endpoint + first['id'] + '/media/'
            wrong = self.client.post(target, {'file': SimpleUploadedFile('fake.gif', b'<html>')}, HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(wrong.status_code, 400)
            gif = base64.b64decode('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7')
            upload = self.client.post(target, {'file': SimpleUploadedFile('演示.gif', gif)}, HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(upload.status_code, 201, upload.content)
            asset_id = upload.json()['id']
            self.assertEqual(self.client.get(endpoint).json()['guides'][0]['uploads'][0]['filename'], '演示.gif')
            reader = Client()
            reader.force_login(self.member)
            media = '/media/submission-tutorials/' + asset_id
            self.assertEqual(reader.get(media).status_code, 404)
            pending = next(r for r in reader.get('/api/bootstrap/').json()['public']['catalog'] if r['id'] == slug)
            self.assertNotIn('tutorials', pending['guides'][0])
            reviewer = Client()
            reviewer.force_login(self.admin)
            review_url = '/api/admin/shared-uploads/tutorial/' + asset_id + '/'
            self.assertEqual(reader.patch(review_url, {'status': 'approved'}, content_type='application/json').status_code, 403)
            self.assertEqual(reviewer.patch(review_url, {'status': 'approved'}, content_type='application/json').status_code, 200)
            resource = next(r for r in reader.get('/api/bootstrap/').json()['public']['catalog'] if r['id'] == slug)
            guide = resource['guides'][0]
            self.assertEqual((guide['title'], guide['steps']), (first['title'], first['steps']))
            media = guide['tutorials'][0]['src']
            response = reader.get(media, HTTP_RANGE='bytes=0-5')
            self.assertEqual((response.status_code, response['Content-Type']), (206, 'image/gif'))
            self.assertEqual(b''.join(response.streaming_content), gif[:6])
            response.close()
            reader.force_login(self.other)
            self.assertEqual(reader.delete(target + asset_id + '/').status_code, 404)
            Resource.objects.filter(slug=slug).update(visible=False)
            self.assertEqual(reader.get(media).status_code, 404)
            changed = self.client.get(endpoint).json()
            changed['guides'] = [{'title': '替代功能', 'summary': '说明', 'steps': ['开始'], 'note': ''}]
            with self.captureOnCommitCallbacks(execute=True):
                response = self.write(endpoint, changed, method='patch')
            self.assertEqual(response.status_code, 200, response.content)
            self.assertFalse(SubmissionTutorial.objects.filter(pk=asset_id).exists())
            self.assertEqual(list((Path(folder) / 'submission-tutorials').iterdir()), [])
            self.assertFalse(Resource.objects.get(slug=slug).visible)

    def test_tutorial_is_published_with_its_resource_and_keeps_its_guide_id(self):
        from site_core import tutorial_directory
        from .services import defaults

        baseline = defaults()
        with TemporaryDirectory() as temporary:
            root = Path(temporary).resolve()
            with override_settings(SITE_ROOT=root, RUNTIME_ROOT=root), patch('xyserver.services.defaults', return_value=baseline):
                submission = self.submit_example()
                slug = 'submission-' + submission['id'].replace('-', '')
                folder = root / tutorial_directory({'id': slug, 'category': 'skills'}, '01')
                folder.mkdir(parents=True)
                gif = base64.b64decode('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7')
                (folder / 'demo.gif').write_bytes(gif)
                (folder / 'notes.txt').write_text('private working note', encoding='utf-8')
                path = f'/media/tutorials/{slug}/01/demo.gif'
                self.assertEqual(self.client.get(path).status_code, 404)
                self.client.force_login(self.admin)
                self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
                review = f"/api/admin/uploads/{submission['id']}/"
                self.assertEqual(self.write(review, {'status': 'approved'}, method='patch').status_code, 200)
                listing = self.client.get('/api/admin/resources/').json()['items']
                resource = next(item for item in listing if item['id'] == slug)
                self.assertEqual(resource['guides'][0]['tutorial_directory'], folder.relative_to(root).as_posix())
                resource['guides'][0]['title'] = '改名后的功能'
                resource['guides'].insert(0, {'title': '另一项功能', 'summary': '说明', 'steps': ['开始'], 'note': ''})
                updated = self.write(f'/api/admin/resources/{slug}/', resource, method='patch')
                self.assertEqual(updated.status_code, 200, updated.content)
                self.client.logout()
                self.assertEqual(self.client.get(path).status_code, 401)
                self.client.force_login(self.member)
                public = self.client.get('/api/bootstrap/').json()['public']
                guides = next(item for item in public['catalog'] if item['id'] == slug)['guides']
                self.assertNotIn('tutorials', guides[0])
                self.assertEqual(guides[1]['id'], '01')
                self.assertEqual(guides[1]['tutorials'][0]['src'], path)
                response = self.client.get(path)
                self.assertEqual(response['Content-Type'], 'image/gif')
                self.assertEqual(b''.join(response.streaming_content), gif)
                response.close()
                self.assertEqual(self.client.get(path.replace('demo.gif', 'notes.txt')).status_code, 404)
                Resource.objects.filter(slug=slug).update(visible=False)
                self.assertEqual(self.client.get(path).status_code, 404)

    def test_download_entry_points_require_login_and_hide_payloads(self):
        remote = 'https://example.test/registered-download.zip'
        welcome = WelcomeDownload.objects.create(name='Protected download', category='tools', download_url=remote)
        skill = Resource.objects.get(slug='image-to-editable-ppt')
        filename = skill.data['filename']
        paths = {
            'skill': f'/downloads/resources/{skill.slug}',
            'attachment': f'/downloads/{filename}',
            'installer': '/downloads/addins/word/default',
            'cloud': '/downloads/addins/word/baidu',
            'welcome': f'/downloads/welcome/{welcome.pk}',
        }
        content = b'MZtest-installer'
        encoded = base64.b64encode(content).decode('ascii')
        packages = {'word': {'filename': 'WordUpdater_Setup.exe', 'base64': encoded}}
        from django.conf import settings
        from site_core import load, render
        source = settings.SITE_ROOT
        snapshot = render(vars(load(source / 'AA-Program/C3-XycabinSite_Configure.py')), source)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            program = root / 'AA-Program'
            downloads = root / 'build/preview/downloads'
            program.mkdir()
            downloads.mkdir(parents=True)
            (root / 'src').mkdir()
            for name in ('site_gate.js', 'site_api.js', 'site_auth.js'):
                (root / 'src' / name).write_bytes((source / 'src' / name).read_bytes())
            from site_core import ASSET_PATTERN
            import re
            delivery = re.sub(ASSET_PATTERN, lambda match: match[1] + json.dumps({'packages': packages}) + match[3],
                              snapshot, flags=re.S)
            (program / 'XyCabin.html').write_text(delivery, encoding='utf-8')
            (downloads / filename).write_bytes(b'test attachment')
            from .services import defaults
            baseline = defaults()
            with override_settings(SITE_ROOT=root), patch('xyserver.services.defaults', return_value=baseline):
                browser_client = Client(enforce_csrf_checks=True)
                guest_page = browser_client.get('/')
                self.assertNotContains(guest_page, encoded)
                self.assertContains(guest_page, 'id="login-gate"')
                self.assertNotContains(guest_page, 'id="site-data"')
                bootstrap_pattern = r'<script id="site-bootstrap" type="application/json">(.*?)</script>'
                guest_initial = json.loads(re.search(bootstrap_pattern, guest_page.content.decode())[1])
                self.assertIsNone(guest_initial['user'])
                self.assertEqual(set(guest_initial['public']), {'registration_enabled', 'email_verification_enabled'})
                self.assertIn(settings.CSRF_COOKIE_NAME, guest_page.cookies)
                invalid_login = self.write('/api/auth/login/', client=browser_client, token=guest_initial['csrf_token'])
                self.assertEqual(invalid_login.status_code, 400)
                bootstrap = self.client.get('/api/bootstrap/')
                self.assertNotContains(bootstrap, remote)
                self.assertNotContains(bootstrap, paths['welcome'])
                for url in paths.values():
                    denied = self.client.get(url)
                    self.assertEqual(denied.status_code, 401, url)
                    self.assertIn('no-store', denied['Cache-Control'])
                    self.assertNotIn('Location', denied)
                browser = self.client.get(paths['welcome'], HTTP_SEC_FETCH_MODE='navigate')
                self.assertRedirects(browser, '/?login=download', fetch_redirect_response=False)
                self.client.force_login(self.member)
                member_page = self.client.get('/')
                self.assertContains(member_page, '<h1 id="welcome-title"><span>')
                self.assertContains(member_page, 'data-text="nav_welcome">' + baseline['text']['nav_welcome'] + '</span>')
                self.assertContains(member_page, 'data-page="welcome" data-role="user"')
                self.assertContains(member_page, '<span id="account-name" class="account-name">' + self.member.username + '</span>')
                self.assertContains(member_page, '<div id="hero-stats" class="hero-meta"><div><strong')
                html = member_page.content.decode()
                self.assertRegex(html, r'<button id="register-open"[^>]+ hidden>')
                self.assertRegex(html, r'<a id="admin-nav"[^>]+ hidden>')
                page_data = json.loads(re.search(r'<script id="site-data" type="application/json">(.*?)</script>', html)[1])
                audio_scene = next(scene for scene in page_data['background']['scenes'] if scene['id'] == 'tranquility')
                audio_url = audio_scene['audio_url']
                self.assertNotIn('audio_base64', audio_scene)
                audio = self.client.get(audio_url)
                self.assertEqual(audio['Content-Type'], 'audio/mpeg')
                self.assertEqual(self.client.get(audio_url, HTTP_IF_NONE_MATCH=audio['ETag']).status_code, 304)
                self.assertEqual(browser_client.get(audio_url).status_code, 401)
                member_initial = json.loads(re.search(bootstrap_pattern, member_page.content.decode())[1])
                self.assertEqual(member_initial['user']['username'], self.member.username)
                self.assertIn(paths['welcome'], json.dumps(member_initial['public']))
                self.assertNotContains(member_page, encoded)
                self.assertContains(self.client.get('/api/bootstrap/'), paths['welcome'])
                for key, body in [('skill', b'test attachment'), ('attachment', b'test attachment'), ('installer', content)]:
                    response = self.client.get(paths[key])
                    self.assertEqual(response.status_code, 200)
                    self.assertTrue(response['Content-Disposition'].startswith('attachment;'))
                    self.assertEqual(b''.join(response.streaming_content), body)
                    response.close()
                self.assertRedirects(self.client.get(paths['welcome']), remote, fetch_redirect_response=False)
                self.assertEqual(self.client.get(paths['cloud']).status_code, 302)
                self.client.logout()
                self.assertEqual(self.client.head(paths['installer']).status_code, 401)

    def test_bootstrap_does_not_overwrite_existing_accounts_or_content(self):
        self.admin.set_password('ChangedPassword-123')
        self.admin.save()
        records = [{'username': self.admin.username, 'password': 'OriginalPassword-123', 'role': 'user'}]
        with patch('sys.stdin', io.StringIO(json.dumps(records))):
            call_command('bootstrap_site', accounts_stdin=True, stdout=io.StringIO())
        self.admin.refresh_from_db()
        self.assertTrue(self.admin.check_password('ChangedPassword-123'))
        self.assertTrue(self.admin.is_staff)

    def test_login_throttle(self):
        for _ in range(15):
            result = self.write('/api/auth/login/', {'username': 'member_test', 'password': 'wrong', 'captcha': 'AAAA', 'captcha_id': self.challenge()})
            self.assertEqual(result.status_code, 401)
        self.assertEqual(self.write('/api/auth/login/', {}).status_code, 429)


    def mail_payload(self, **changes):
        return {'from_email': 'sender@example.test', 'from_name': 'XyCabin', 'smtp_host': 'smtp.example.test',
                'smtp_port': 465, 'smtp_security': 'ssl', 'smtp_username': '',
                'auth_code': 'Isolated-mail-code-123', 'clear_auth_code': False, **changes}

    def test_mail_settings_require_admin_and_csrf(self):
        url = '/api/admin/mail-settings/'
        self.assertEqual(self.client.get(url).status_code, 401)
        self.login('member_test')
        self.assertEqual(self.client.get(url).status_code, 403)
        self.assertEqual(self.write(url, self.mail_payload(), method='patch').status_code, 403)
        self.login()
        self.assertEqual(self.client.patch(url, '{}', content_type='application/json').status_code, 403)

    def test_mail_defaults_and_verification_remain_disabled(self):
        self.disable_email_verification()
        self.login()
        response = self.client.get('/api/admin/mail-settings/').json()
        self.assertFalse(response['email_verification_enabled'])
        self.assertFalse(response['item']['configured'])
        self.assertFalse(response['item']['has_auth_code'])
        self.assertNotIn('auth_code', response['item'])
        self.assertNotIn('auth_code_encrypted', response['item'])

    def test_mail_settings_encrypt_and_never_send_on_save(self):
        self.disable_email_verification()
        self.login()
        with patch('smtplib.SMTP') as plain, patch('smtplib.SMTP_SSL') as secure:
            response = self.write('/api/admin/mail-settings/', self.mail_payload(email_verification_enabled=True), method='patch')
            self.assertEqual(response.status_code, 200, response.content)
            connection, sender = registration_mail_connection()
            plain.assert_not_called()
            secure.assert_not_called()
        self.assertEqual(connection.password, 'Isolated-mail-code-123')
        self.assertEqual(connection.username, 'sender@example.test')
        self.assertTrue(connection.use_ssl)
        self.assertFalse(connection.use_tls)
        self.assertIn('sender@example.test', sender)
        row = MailSettings.objects.get(key='main')
        self.assertNotIn('Isolated-mail-code-123', row.auth_code_encrypted)
        self.assertNotIn('Isolated-mail-code-123', response.content.decode())
        self.assertNotIn(row.auth_code_encrypted, response.content.decode())
        self.assertTrue(response.json()['item']['configured'])
        self.assertFalse(response.json()['email_verification_enabled'])
        self.assertFalse(self.client.get('/api/bootstrap/').json()['public']['email_verification_enabled'])
        self.assertEqual(AuditEvent.objects.filter(action='mail.settings.update').count(), 1)

    def test_mail_blank_keeps_code_and_changes_do_not_overwrite_site_settings(self):
        self.login()
        self.write('/api/admin/mail-settings/', self.mail_payload(), method='patch')
        original = MailSettings.objects.get().auth_code_encrypted
        before = SiteSettings.objects.get(key='main').data
        result = self.write('/api/admin/mail-settings/', self.mail_payload(auth_code='', from_name='New sender'), method='patch')
        self.assertEqual(result.status_code, 200)
        self.assertEqual(MailSettings.objects.get().auth_code_encrypted, original)
        self.assertEqual(SiteSettings.objects.get(key='main').data, before)
        self.assertEqual(self.client.get('/api/admin/mail-settings/').json()['item']['from_name'], 'New sender')

    def test_mail_secret_replace_clear_and_identity_guard(self):
        self.login()
        self.write('/api/admin/mail-settings/', self.mail_payload(), method='patch')
        changed = self.mail_payload(auth_code='', smtp_host='changed.example.test')
        self.assertEqual(self.write('/api/admin/mail-settings/', changed, method='patch').status_code, 400)
        self.assertEqual(MailSettings.objects.get().smtp_host, 'smtp.example.test')
        changed['auth_code'] = 'Replacement-code-456'
        self.assertEqual(self.write('/api/admin/mail-settings/', changed, method='patch').status_code, 200)
        self.assertEqual(registration_mail_connection()[0].password, 'Replacement-code-456')
        changed.update(auth_code='', clear_auth_code=True)
        result = self.write('/api/admin/mail-settings/', changed, method='patch')
        self.assertEqual(result.status_code, 200)
        self.assertFalse(result.json()['item']['has_auth_code'])
        self.assertEqual(MailSettings.objects.get().auth_code_encrypted, '')
        with self.assertRaises(ValidationError):
            registration_mail_connection()

    def test_mail_input_validation_and_draft_without_code(self):
        self.login()
        url = '/api/admin/mail-settings/'
        for changes in ({'from_email': 'bad'}, {'from_name': 'Name\r\nBcc:evil@example.test'},
                        {'smtp_host': 'https://smtp.example.test'}, {'smtp_host': 'smtp..example.test'},
                        {'smtp_port': True}, {'smtp_port': 0}, {'smtp_port': 65536},
                        {'smtp_security': 'none'}, {'clear_auth_code': 'yes'},
                        {'auth_code': 'bad\ncode'}, {'clear_auth_code': True}):
            response = self.write(url, self.mail_payload(**changes), method='patch')
            self.assertEqual(response.status_code, 400, (changes, response.content))
        response = self.write(url, self.mail_payload(auth_code=''), method='patch')
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json()['item']['configured'])

    def test_mail_secret_never_enters_public_or_general_settings(self):
        self.login()
        self.write('/api/admin/mail-settings/', self.mail_payload(), method='patch')
        self.write('/api/auth/logout/')
        public = self.client.get('/api/bootstrap/').content.decode()
        self.assertNotIn('sender@example.test', public)
        self.assertNotIn('Isolated-mail-code-123', public)
        self.assertNotIn('smtp.example.test', public)
        self.assertNotIn('auth_code_encrypted', public)

    def test_mail_starttls_and_unreadable_secret_fail_closed(self):
        self.login()
        self.write('/api/admin/mail-settings/', self.mail_payload(smtp_security='starttls', smtp_port=587), method='patch')
        connection, _ = registration_mail_connection()
        self.assertTrue(connection.use_tls)
        self.assertFalse(connection.use_ssl)
        self.assertEqual(connection.port, 587)
        with override_settings(SECRET_KEY='isolated-new-test-key'):
            with self.assertRaisesMessage(ValidationError, '重新保存授权码'):
                registration_mail_connection()
        MailSettings.objects.update(auth_code_encrypted='invalid-token')
        with self.assertRaises(ValidationError):
            registration_mail_connection()


    def send_test_email_code(self, email='verify@example.test', number=42):
        from django.core.mail import get_connection
        nonce = self.challenge('register')
        with patch('xyserver.mail_verification.registration_mail_connection', return_value=(get_connection('django.core.mail.backends.locmem.EmailBackend'), 'sender@example.test')), patch('xyserver.mail_verification.secrets.randbelow', return_value=number):
            response = self.write('/api/auth/email-code/', {'email': email, 'captcha': 'AAAA', 'captcha_id': nonce})
        return response, nonce

    def registration_payload(self, nonce, **changes):
        return {'username':'verified_member', 'password':'Verified-new-123', 'confirm':'Verified-new-123', 'email':'verify@example.test', 'email_code':'000042', 'captcha':'AAAA', 'captcha_id':nonce, **changes}

    def test_verified_registration_sends_real_message_to_test_backend(self):
        from django.core import mail
        response, nonce = self.send_test_email_code()
        self.assertEqual(response.status_code, 200)
        self.assertNotIn('000042', response.content.decode())
        self.assertEqual(mail.outbox[-1].to, ['verify@example.test'])
        self.assertIn('000042', mail.outbox[-1].body)
        self.assertNotIn('000042', EmailVerification.objects.get().code_digest)
        result = self.write('/api/auth/register/', self.registration_payload(nonce))
        self.assertEqual(result.status_code, 201, result.content)
        self.assertIsNone(result.json()['user'])
        self.assertTrue(User.objects.get(username='verified_member').email_verified)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.csrf = result.json()['csrf_token']
        self.assertEqual(self.write('/api/auth/register/', self.registration_payload(self.challenge('register'),username='replay_name')).status_code, 400)

    def test_registration_requires_email_code_when_enabled(self):
        result = self.write('/api/auth/register/', self.registration_payload(self.challenge('register'), email_code=''))
        self.assertEqual(result.status_code, 400)
        self.assertIn('email_code', result.json()['errors'])
        self.assertFalse(User.objects.filter(username='verified_member').exists())

    def test_email_code_wrong_attempt_limit_and_expiration(self):
        response, _ = self.send_test_email_code()
        self.assertEqual(response.status_code, 200)
        for i in range(5):
            result = self.write('/api/auth/register/', self.registration_payload(self.challenge('register'), email_code='111111'))
            self.assertEqual(result.status_code, 400)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(EmailVerification.objects.get().attempts, 5)
        row=EmailVerification.objects.get();row.consumed=False;row.expires_at=timezone.now()-timedelta(seconds=1);row.save()
        self.assertEqual(self.write('/api/auth/register/', self.registration_payload(self.challenge('register'))).status_code, 400)

    def test_email_code_is_bound_to_browser_and_recipient(self):
        response, _ = self.send_test_email_code()
        self.assertEqual(response.status_code, 200)
        nonce=self.challenge('register')
        wrong=self.write('/api/auth/register/', self.registration_payload(nonce,email='other@example.test'))
        self.assertEqual(wrong.status_code,400)
        outsider=Client(enforce_csrf_checks=True);token=outsider.get('/api/bootstrap/').json()['csrf_token']
        nonce=self.challenge('register',outsider)
        self.assertEqual(self.write('/api/auth/register/',self.registration_payload(nonce),client=outsider,token=token).status_code,400)

    def test_email_send_requires_csrf_and_valid_graphical_challenge(self):
        self.assertEqual(self.client.post('/api/auth/email-code/', '{}',content_type='application/json').status_code,403)
        self.assertEqual(self.write('/api/auth/email-code/',{'email':'verify@example.test'}).status_code,400)
        nonce=self.challenge('register')
        with patch('xyserver.mail_verification.registration_mail_connection') as connector:
            self.assertEqual(self.write('/api/auth/email-code/',{'email':'verify@example.test','captcha':'BAD','captcha_id':nonce}).status_code,400)
            connector.assert_not_called()

    def test_email_resend_cooldown_and_captcha_recipient_binding(self):
        from django.core.mail import get_connection
        response, nonce = self.send_test_email_code()
        self.assertEqual(response.status_code,200)
        with patch('xyserver.mail_verification.registration_mail_connection',return_value=(get_connection('django.core.mail.backends.locmem.EmailBackend'),'sender@example.test')):
            same=self.write('/api/auth/email-code/',{'email':'verify@example.test','captcha':'AAAA','captcha_id':nonce})
            self.assertEqual(same.status_code,429)
            self.assertEqual(same.json()['retry_after'],60)
            different=self.write('/api/auth/email-code/',{'email':'other@example.test','captcha':'AAAA','captcha_id':nonce})
            self.assertEqual(different.status_code,400)

    def test_resending_replaces_old_code_and_unique_failure_does_not_consume(self):
        self.send_test_email_code()
        Throttle.objects.update(expires_at=timezone.now()-timedelta(seconds=1))
        result,_=self.send_test_email_code(number=123456)
        self.assertEqual(result.status_code,200)
        self.assertEqual(self.write('/api/auth/register/',self.registration_payload(self.challenge('register'))).status_code,400)
        duplicate=self.write('/api/auth/register/',self.registration_payload(self.challenge('register'),email_code='123456',username='member_test'))
        self.assertEqual(duplicate.status_code,409)
        self.assertFalse(EmailVerification.objects.get().consumed)
        success=self.write('/api/auth/register/',self.registration_payload(self.challenge('register'),email_code='123456'))
        self.assertEqual(success.status_code,201)

    def test_email_delivery_failure_invalidates_code_without_exposing_smtp_details(self):
        from django.core.mail import get_connection
        from smtplib import SMTPAuthenticationError
        nonce=self.challenge('register')
        with patch('xyserver.mail_verification.registration_mail_connection',return_value=(get_connection('django.core.mail.backends.locmem.EmailBackend'),'sender@example.test')),patch('xyserver.mail_verification.EmailMessage.send',side_effect=SMTPAuthenticationError(535,b'private-provider-message')):
            response=self.write('/api/auth/email-code/',{'email':'verify@example.test','captcha':'AAAA','captcha_id':nonce})
        self.assertEqual(response.status_code,503)
        self.assertNotIn('private-provider-message',response.content.decode())
        self.assertTrue(EmailVerification.objects.get().consumed)

    def send_test_reset_code(self, email, number=42, client=None, token=None):
        from django.core.mail import get_connection
        nonce = self.challenge('reset', client)
        connection = get_connection('django.core.mail.backends.locmem.EmailBackend')
        with patch('xyserver.mail_verification.registration_mail_connection', return_value=(connection, 'sender@example.test')), patch('xyserver.mail_verification.secrets.randbelow', return_value=number):
            return self.write('/api/auth/reset-email-code/', {'email': email, 'captcha': 'AAAA', 'captcha_id': nonce}, client=client, token=token)

    def reset_payload(self, email, **changes):
        return {'email': email, 'email_code': '000042', 'password': 'Replaced-password-123',
                'confirm': 'Replaced-password-123', **changes}

    def test_password_reset_uses_smtp_and_revokes_old_password_sessions(self):
        from django.core import mail
        email = 'recovery@example.test'
        account = User.objects.create_user('recovery_user', email=email, email_verified=True, password='Initial-123')
        existing = Client()
        existing.force_login(account)
        self.assertIsNotNone(existing.get('/api/auth/session/').json()['user'])

        SiteSettings.objects.update(data={'registration_enabled': False, 'email_verification_enabled': False})
        response = self.send_test_reset_code(email)
        self.assertEqual(response.status_code, 200)
        self.assertNotIn('000042', response.content.decode())
        self.assertEqual(mail.outbox[-1].to, [email])
        self.assertIn('000042', mail.outbox[-1].body)
        self.assertIn('密码重置', mail.outbox[-1].subject)
        self.assertNotIn('000042', EmailVerification.objects.get().code_digest)

        endpoint = '/api/auth/reset-password/'
        self.assertEqual(self.write(endpoint, self.reset_payload(email, confirm='mismatch')).status_code, 400)
        self.assertFalse(EmailVerification.objects.get().consumed)
        self.assertEqual(self.write(endpoint, self.reset_payload(email)).status_code, 200)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(EmailVerification.objects.get().code_digest, '')
        self.assertIsNone(existing.get('/api/auth/session/').json()['user'])
        self.assertIsNone(self.client.get('/api/auth/session/').json()['user'])
        self.assertEqual(self.write(endpoint, self.reset_payload(email)).status_code, 400)
        account.refresh_from_db()
        self.assertFalse(account.check_password('Initial-123'))
        self.assertTrue(account.check_password('Replaced-password-123'))
        self.assertEqual(self.write('/api/auth/login/', {'username': account.username, 'password': 'Replaced-password-123',
                         'captcha': 'AAAA', 'captcha_id': self.challenge('login')}).status_code, 200)

    def test_reset_code_is_bound_to_the_browser_and_current_password(self):
        email = 'versioned@example.test'
        User.objects.create_user('versioned', email=email, email_verified=True, password='Initial-123')
        self.assertEqual(self.send_test_reset_code(email).status_code, 200)
        second = Client(enforce_csrf_checks=True)
        token = second.get('/api/bootstrap/').json()['csrf_token']
        endpoint = '/api/auth/reset-password/'
        self.assertEqual(self.write(endpoint, self.reset_payload(email), client=second, token=token).status_code, 400)
        Throttle.objects.update(expires_at=timezone.now()-timedelta(seconds=1))
        self.assertEqual(self.send_test_reset_code(email, number=123456, client=second, token=token).status_code, 200)
        self.assertEqual(self.write(endpoint, self.reset_payload(email)).status_code, 200)
        self.assertEqual(self.write(endpoint, self.reset_payload(email, email_code='123456'),
                                    client=second, token=token).status_code, 400)

    def test_reset_limits_wrong_attempts_and_expired_codes(self):
        email = 'limits@example.test'
        User.objects.create_user('reset_limits', email=email, email_verified=True, password='Initial-123')
        self.assertEqual(self.send_test_reset_code(email).status_code, 200)
        self.assertEqual(self.send_test_reset_code(email).status_code, 429)
        endpoint = '/api/auth/reset-password/'
        for _ in range(5):
            self.assertEqual(self.write(endpoint, self.reset_payload(email, email_code='000041')).status_code, 400)
        self.assertEqual(EmailVerification.objects.get().attempts, 5)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertEqual(self.write(endpoint, self.reset_payload(email)).status_code, 400)

        Throttle.objects.update(expires_at=timezone.now()-timedelta(seconds=1))
        self.assertEqual(self.send_test_reset_code(email).status_code, 200)
        EmailVerification.objects.update(expires_at=timezone.now()-timedelta(seconds=1))
        self.assertEqual(self.write(endpoint, self.reset_payload(email)).status_code, 400)

    def test_reset_send_hides_unverified_or_unknown_accounts(self):
        from django.core import mail
        known = 'known@example.test'
        unverified = 'unconfirmed@example.test'
        User.objects.create_user('known', email=known, email_verified=True)
        User.objects.create_user('unconfirmed', email=unverified)
        endpoint = '/api/auth/reset-email-code/'
        self.assertEqual(self.client.post(endpoint, '{}', content_type='application/json').status_code, 403)
        self.assertEqual(self.write(endpoint, {'email': known}).status_code, 400)
        expected = self.send_test_reset_code(known).json()
        for email in (unverified, 'missing@example.test'):
            response = self.send_test_reset_code(email)
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json(), expected)
        self.assertEqual(len(mail.outbox), 1)
        self.assertEqual(mail.outbox[0].to, [known])

    def test_sender_missing_or_registration_disabled_cannot_send(self):
        nonce=self.challenge('register')
        self.assertEqual(self.write('/api/auth/email-code/',{'email':'verify@example.test','captcha':'AAAA','captcha_id':nonce}).status_code,503)
        self.disable_email_verification()
        self.assertEqual(self.write('/api/auth/email-code/',{'email':'verify@example.test','captcha':'AAAA','captcha_id':self.challenge('register')}).status_code,403)

    def test_preview_framing_is_same_origin_only(self):
        self.use_generated_page()
        response=self.client.get('/?preview=sidebar')
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response['X-Frame-Options'],'SAMEORIGIN')
        self.assertEqual(response['Content-Security-Policy'],"frame-ancestors 'self'")
        self.assertEqual(self.client.get('/api/bootstrap/')['X-Frame-Options'],'DENY')
