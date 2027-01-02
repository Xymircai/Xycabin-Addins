import base64
import copy
import hashlib
import io
import json
from datetime import datetime, timedelta, timezone as dt_timezone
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

    def test_music_management_updates_playlist_and_protects_uploaded_audio(self):
        from django.conf import settings

        endpoint = '/api/admin/music/'
        member = Client()
        member.force_login(self.member)
        self.assertEqual(member.get(endpoint).status_code, 403)
        self.assertEqual(member.post(endpoint).status_code, 403)
        self.login()

        def playlist():
            return member.get('/api/bootstrap/').json()['public']['music_tracks']

        def save(url, audio=None, **updates):
            fields = {'name': '测试曲目', 'description': '试听版', 'position': '5', 'enabled': 'true', **updates}
            if audio is not None:
                fields['file'] = SimpleUploadedFile('preview.mp3', audio, content_type='audio/mpeg')
            return self.client.post(url, fields, HTTP_X_CSRFTOKEN=self.csrf)

        self.assertEqual([track['id'] for track in playlist()], ['tranquility', 'velvet_jazz', 'graceful_nocturne', 'sunny_stroll'])
        audio = (settings.SITE_ROOT / 'AB-Resource/D4-Music/背景音乐/HOYO-MiX - 尘世闲游.mp3').read_bytes()
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            self.assertEqual(save(endpoint, b'not audio' * 20).status_code, 400)
            # Ogg container renamed .mp3 (like common downloaded music) is accepted & served as audio/ogg
            ogg_bytes = b'OggS\x00\x02' + (b'\x00' * 160)
            ogg_created = save(endpoint, ogg_bytes, name='', position='3')
            self.assertEqual(ogg_created.status_code, 201, ogg_created.content)
            self.assertEqual(ogg_created.json()['item']['name'], 'preview')
            ogg_id = ogg_created.json()['item']['id']
            ogg_url = next(t['audio_url'] for t in playlist() if t['id'] == ogg_id)
            ogg_resp = member.get(ogg_url, HTTP_RANGE='bytes=0-15')
            self.assertEqual(ogg_resp.status_code, 206)
            self.assertEqual(ogg_resp['Content-Type'], 'audio/ogg')
            self.assertEqual(ogg_resp['X-Accel-Buffering'], 'no')
            with self.captureOnCommitCallbacks(execute=True):
                self.assertEqual(self.client.delete(endpoint + ogg_id + '/', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
            # Large ID3v2 cover art (>= 1KB) is stripped dynamically on stream while keeping audio intact
            id3_payload = b'\x00' * 2048
            syn = bytes(((len(id3_payload) >> shift) & 0x7f) for shift in (21, 14, 7, 0))
            big_id3_mp3 = b'ID3\x03\x00\x00' + syn + id3_payload + audio
            big_created = save(endpoint, big_id3_mp3, name='大封面测试', position='4')
            self.assertEqual(big_created.status_code, 201, big_created.content)
            big_id = big_created.json()['item']['id']
            big_track = next(t for t in playlist() if t['id'] == big_id)
            self.assertEqual(big_track.get('mime'), 'audio/mpeg')
            self.assertGreater(big_track.get('duration', 0), 10)
            big_resp = member.get(big_track['audio_url'], HTTP_RANGE='bytes=0-15')
            self.assertEqual(big_resp.status_code, 206)
            self.assertEqual(big_resp['X-Accel-Buffering'], 'no')
            self.assertTrue(big_resp.get('ETag'))
            self.assertTrue(float(big_resp.get('X-Audio-Duration', '0')) > 10)
            first_bytes = b''.join(big_resp.streaming_content)
            self.assertEqual(first_bytes[:2], b'\xff\xfb')
            self.assertEqual(member.get(big_track['audio_url'], HTTP_IF_NONE_MATCH=big_resp['ETag']).status_code, 304)
            with self.captureOnCommitCallbacks(execute=True):
                self.assertEqual(self.client.delete(endpoint + big_id + '/', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
            created = save(endpoint, audio)
            self.assertEqual(created.status_code, 201, created.content)
            detail = endpoint + created.json()['item']['id'] + '/'
            path = playlist()[0]['audio_url']
            self.assertEqual(Client().get(path).status_code, 401)
            response = member.get(path, HTTP_RANGE='bytes=0-99')
            self.assertEqual(response.status_code, 206)
            self.assertEqual(response['Content-Type'], 'audio/mpeg')
            self.assertEqual(b''.join(response.streaming_content), audio[:100])
            self.assertEqual(save(detail, name='改名后的曲目').status_code, 200)
            self.assertEqual(playlist()[0]['name'], '改名后的曲目')
            self.assertEqual(playlist()[0]['audio_url'], path)
            self.assertEqual(save(detail, enabled='false').status_code, 200)
            self.assertEqual(member.get(path).status_code, 404)

            with self.captureOnCommitCallbacks(execute=True):
                self.assertEqual(save(detail, audio).status_code, 200)
            new_path = playlist()[0]['audio_url']
            self.assertNotEqual(new_path, path)
            self.assertEqual(member.get(path).status_code, 404)
            with self.captureOnCommitCallbacks(execute=True):
                self.assertEqual(self.client.delete(detail, HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
            self.assertEqual(member.get(new_path).status_code, 404)
            self.assertFalse(list((Path(folder) / 'music').iterdir()))

        self.assertEqual(save(endpoint + 'velvet_jazz/', enabled='false').status_code, 200)
        self.assertEqual([track['id'] for track in playlist()], ['tranquility', 'graceful_nocturne', 'sunny_stroll'])
        # Delete a built-in track directly
        self.assertEqual(self.client.delete(endpoint + 'velvet_jazz/', HTTP_X_CSRFTOKEN=self.csrf).status_code, 200)
        self.assertEqual([track['id'] for track in self.client.get(endpoint).json()['items']], ['tranquility', 'graceful_nocturne', 'sunny_stroll'])
        # Reorder tracks via batch reorder endpoint
        batch_url = endpoint + 'batch/'
        b_re = self.client.post(batch_url, json.dumps({'action': 'reorder', 'ids': ['sunny_stroll', 'graceful_nocturne', 'tranquility']}),
                                content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(b_re.status_code, 200, b_re.content)
        self.assertEqual([track['id'] for track in self.client.get(endpoint).json()['items']], ['sunny_stroll', 'graceful_nocturne', 'tranquility'])
        self.assertEqual([track['position'] for track in self.client.get(endpoint).json()['items']], [10, 20, 30])
        self.assertEqual([track['id'] for track in playlist()], ['sunny_stroll', 'graceful_nocturne', 'tranquility'])
        # Batch disable, enable, and delete built-in tracks
        b_dis = self.client.post(batch_url, json.dumps({'action': 'disable', 'ids': ['graceful_nocturne', 'sunny_stroll']}),
                                 content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(b_dis.status_code, 200, b_dis.content)
        self.assertEqual([track['id'] for track in playlist()], ['tranquility'])
        b_en = self.client.post(batch_url, json.dumps({'action': 'enable', 'ids': ['graceful_nocturne']}),
                                content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(b_en.status_code, 200, b_en.content)
        self.assertEqual([track['id'] for track in playlist()], ['graceful_nocturne', 'tranquility'])
        b_del = self.client.post(batch_url, json.dumps({'action': 'delete', 'ids': ['graceful_nocturne', 'sunny_stroll']}),
                                 content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(b_del.status_code, 200, b_del.content)
        self.assertEqual([track['id'] for track in self.client.get(endpoint).json()['items']], ['tranquility'])
        self.assertEqual([track['id'] for track in playlist()], ['tranquility'])
        # Site-wide default music & SFX volume settings
        defaults_url = endpoint + 'defaults/'
        self.assertEqual(member.patch(defaults_url, json.dumps({'background_volume': 15, 'effects_volume': 55}),
                                      content_type='application/json').status_code, 403)
        bad = self.client.patch(defaults_url, json.dumps({'background_volume': 120, 'effects_volume': 20}),
                                content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(bad.status_code, 400)
        ok = self.client.patch(defaults_url, json.dumps({'background_volume': 15, 'effects_volume': 65}),
                               content_type='application/json', HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(ok.status_code, 200, ok.content)
        saved_def = ok.json()['defaults']
        self.assertEqual((saved_def['background_volume'], saved_def['effects_volume'], saved_def['revision']), (15, 65, 1))
        boot_def = member.get('/api/bootstrap/').json()['public']['music_defaults']
        self.assertEqual((boot_def['background_volume'], boot_def['effects_volume'], boot_def['revision']), (15, 65, 1))

        self.assertEqual(boot_def['mode'],'list')
        for mode in ['list','single','shuffle','sequence']:
            res=self.write(defaults_url,dict(background_volume=20,effects_volume=50,mode=mode,autoplay=False),'patch')
            self.assertEqual(res.status_code,200,res.content)
            live=member.get('/api/music/preferences/').json()
            self.assertEqual((live['mode'],live['autoplay']),(mode,False))
        for bad in [dict(mode='unknown'),dict(autoplay='true')]:
            res=self.write(defaults_url,dict(background_volume=20,effects_volume=50,**bad),'patch')
            self.assertEqual(res.status_code,400)

    def test_admin_case_media(self):
        url='/api/admin/resources/word/media/watermark/'
        self.client.force_login(self.member)
        self.assertEqual(self.client.get(url).status_code,403)
        self.client.force_login(self.admin)
        self.csrf=self.client.get('/api/bootstrap/').json()['csrf_token']
        def upload(name,content,replace=''):
            return self.client.post(url,{'file':SimpleUploadedFile(name,content),'replace':replace},HTTP_X_CSRFTOKEN=self.csrf)
        self.assertEqual(upload('a.png',b'bad').status_code,400)
        first=upload('a.png',b'\x89PNG\r\n\x1a\nsample')
        self.assertEqual(first.status_code,200,first.content)
        a=first.json()['items'][0]['id']
        b=upload('b.jpg',b'\xff\xd8\xffsample').json()['items'][1]['id']
        self.assertEqual(self.write(url,{'order':[b,b]},'patch').status_code,400)
        self.assertEqual(self.write(url,{'order':[b,a]},'patch').json()['items'][0]['id'],b)
        c=upload('c.mp4',b'\x00\x00\x00\x18ftypisom',b).json()['items'][0]['id']
        products=self.client.get('/api/bootstrap/').json()['public']['products']
        guides=next(p for p in products if p['id']=='word')['guides']
        tutorial=next(g for g in guides if g['id']=='watermark')['tutorials'][0]
        self.assertEqual(tutorial['kind'],'video')
        self.assertTrue(tutorial['src'].endswith(c))
        self.assertEqual(Client().get(tutorial['src']).status_code,401)
        self.assertEqual(self.client.get(tutorial['src'],HTTP_RANGE='bytes=0-4').status_code,206)
        self.assertEqual(self.write(url,{'id':c},'delete').status_code,200)
        self.assertEqual(self.client.get(tutorial['src']).status_code,404)
        self.assertEqual(self.client.get('/api/admin/rail-counts/').status_code,200)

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

    def test_favicon_is_public_and_matches_the_embedded_icon(self):
        self.use_generated_page()
        response = self.client.get('/favicon.ico')
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response['Content-Type'], 'image/vnd.microsoft.icon')
        self.addCleanup(response.close)
        icon = b''.join(response.streaming_content)
        self.assertTrue(icon.startswith(b'\x00\x00\x01\x00'))
        from django.conf import settings
        from site_core import FAVICON_FILE
        self.assertEqual(icon, (settings.SITE_ROOT / FAVICON_FILE).read_bytes())
        encoded = base64.b64encode(icon).decode('ascii')
        self.assertContains(self.client.get('/'), f'href="data:image/vnd.microsoft.icon;base64,{encoded}"')
        self.assertEqual(self.client.head('/favicon.ico').status_code, 200)

    def test_gate_bootstrap_only_contains_auth_settings_and_icon(self):
        data = self.client.get('/api/bootstrap/').json()
        self.assertIsNone(data['user'])
        self.assertEqual(set(data['public']), {'registration_enabled', 'email_verification_enabled', 'site'})
        self.assertEqual(data['public']['site'], {'brand_icon': 'axis'})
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
            Resource.objects.filter(slug='excel').update(
                updated_at=datetime(2026, 12, 20, 6, 43, 19, tzinfo=dt_timezone.utc))
            Resource.objects.filter(slug='word').update(
                updated_at=datetime(2026, 12, 19, 12, 33, 46, tzinfo=dt_timezone.utc))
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
                'excel': {'version': '0.9.9.8', 'download_page': '/#guide/excel/downloads', 'notes': '表格更新',
                          'published_on': '2026-12-20', 'published_at': '2026-12-20T14:43:19+08:00',
                          'releases': [{'version': '0.9.9.8', 'published_on': '2026-12-20',
                                        'published_at': '2026-12-20T14:43:19+08:00'}]},
                'word': {'version': '0.9.9.7', 'download_page': '/#guide/word/downloads', 'notes': '文字更新',
                         'published_on': '2026-12-19', 'published_at': '2026-12-19T20:33:46+08:00',
                         'releases': [{'version': '0.9.9.7', 'published_on': '2026-12-19',
                                       'published_at': '2026-12-19T20:33:46+08:00'}]},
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

    def test_registration_accepts_short_and_unicode_usernames_with_a_15_character_limit(self):
        self.disable_email_verification()
        password = 'NewPassword-123'
        endpoint = '/api/auth/register/'
        for index, username in enumerate(('杨浩', '杨', 'Ａ 浩·+🚀', '🙂' * 15)):
            with self.subTest(username=username):
                result = self.write(endpoint, {'username': username, 'password': password, 'confirm': password,
                    'email': f'new-{index}@example.test', 'captcha': 'AAAA', 'captcha_id': self.challenge('register')})
                self.assertEqual(result.status_code, 201, result.content)
                self.assertTrue(User.objects.filter(username=username).exists())
        for username in ('🙂' * 16, '   ', '杨\x00浩'):
            with self.subTest(rejected=username):
                result = self.write(endpoint, {'username': username, 'password': password, 'confirm': password,
                    'email': 'rejected@example.test', 'captcha': 'AAAA', 'captcha_id': self.challenge('register')})
                self.assertEqual(result.status_code, 400)
                self.assertIn('username', result.json()['errors'])
        account = User.objects.get(username='Ａ 浩·+🚀')
        account.registration_status, account.is_active = User.RegistrationStatus.APPROVED, True
        account.save()
        result = self.write('/api/auth/login/', {'username': account.username, 'password': password,
                                                 'captcha': 'AAAA', 'captcha_id': self.challenge()})
        self.assertEqual(result.status_code, 200, result.content)
        self.assertEqual(result.json()['user']['username'], 'Ａ 浩·+🚀')
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        result = self.write(f'/api/admin/users/{account.pk}/', self.user_payload(account, active=False), method='patch')
        self.assertEqual(result.status_code, 200, result.content)
        self.assertFalse(User.objects.get(pk=account.pk).is_active)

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
        removed = User.objects.get(pk=identity)
        self.assertFalse(removed.is_active)
        self.assertIsNotNone(removed.removed_at)
        self.assertNotIn(identity, [row['id'] for row in self.client.get('/api/admin/users/').json()['items']])

    def test_admin_accepts_same_usernames_as_registration(self):
        self.login()
        for index, username in enumerate(('杨浩', '杨', 'Ａ 浩·+🚀', '🙂' * 15)):
            with self.subTest(username=username):
                result = self.write('/api/admin/users/', {'username': username, 'email': f'admin-user-{index}@example.test',
                                                          'password': 'Managed-12345', 'role': 'user', 'active': True})
                self.assertEqual(result.status_code, 201, result.content)
                self.assertEqual(result.json()['item']['username'], username)
                self.assertTrue(User.objects.filter(username=username).exists())
        for username in ('🙂' * 16, '   ', '杨\x00浩'):
            with self.subTest(rejected=username):
                result = self.write('/api/admin/users/', {'username': username, 'email': 'rejected-admin@example.test',
                                                          'password': 'Managed-12345', 'role': 'user', 'active': True})
                self.assertEqual(result.status_code, 400, result.content)
                self.assertIn('username', result.json()['errors'])
        identity = User.objects.get(username='杨浩').pk
        result = self.write(f'/api/admin/users/{identity}/', {'username': '浩杨', 'email': '', 'role': 'user', 'active': True}, method='patch')
        self.assertEqual(result.status_code, 200, result.content)
        self.assertEqual(result.json()['item']['username'], '浩杨')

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

    def test_superadmin_can_edit_own_account_and_controls_roles(self):
        protected = User.objects.create_superuser('protected_admin', password='Protected-Test-123',
                                                  email='protected@example.test')
        protected_url = f'/api/admin/users/{protected.pk}/'
        member_url = f'/api/admin/users/{self.member.pk}/'
        self.login()
        self.assertNotIn(protected.pk, [item['id'] for item in self.client.get('/api/admin/users/').json()['items']])
        self.assertEqual(self.client.get('/api/admin/users/', {'q': protected.username}).json()['total'], 0)
        self.assertEqual(self.client.get('/api/admin/users/', {'q': protected.email}).json()['total'], 0)
        self.assertEqual(self.client.get('/api/admin/overview/').json()['administrators'], 2)
        self.assertEqual(self.write(protected_url + 'registration/', {'action': 'retry-email'}).status_code, 404)
        self.assertEqual(self.write(protected_url, method='delete').status_code, 404)
        self.assertEqual(self.write(protected_url, self.user_payload(protected), method='patch').status_code, 404)
        self.assertEqual(self.write(member_url, self.user_payload(self.member, role='admin'), method='patch').status_code, 403)
        self.client.force_login(protected)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        other = User.objects.create_superuser('second_owner', password='Second-Test-123')
        accounts = self.client.get('/api/admin/users/').json()['items']
        self.assertEqual(accounts[0]['id'], protected.pk)
        self.assertEqual(accounts[0]['role'], 'superadmin')
        self.assertNotIn(other.pk, [item['id'] for item in accounts])
        self.assertEqual(self.write(protected_url, method='delete').status_code, 400)
        self.assertEqual(self.write(protected_url, self.user_payload(protected, role='user'), method='patch').status_code, 400)
        self.assertEqual(self.write(protected_url, self.user_payload(protected, role='superadmin', active=False),
                                    method='patch').status_code, 400)
        other_session = Client()
        other_session.force_login(protected)
        self.assertEqual(self.write(protected_url, {'username': 'renamed_owner', 'email': 'owner@example.test'},
                                    method='patch').status_code, 400)
        changed = self.write(protected_url, {'username': 'renamed_owner',
                                             'password': 'Updated-Password-123'}, method='patch')
        self.assertEqual(changed.status_code, 200)
        self.assertEqual(changed.json()['item']['username'], 'renamed_owner')
        self.assertTrue(changed.json()['item']['is_superuser'])
        self.assertEqual(self.client.get('/api/auth/session/').json()['user']['username'], 'renamed_owner')
        self.assertIsNone(other_session.get('/api/auth/session/').json()['user'])
        protected.refresh_from_db()
        self.assertEqual(protected.email, 'protected@example.test')
        self.assertTrue(protected.check_password('Updated-Password-123'))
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
            from .release_assets import asset_entry
            metadata['published_at'] = '2026-12-22T16:56:01Z'
            entry, _ = asset_entry(metadata, 'WordUpdater_Setup.exe')
            self.assertEqual(entry['published_on'], '2026-12-23')
            self.assertEqual(entry['published_at'], '2026-12-23T00:56:01+08:00')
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
        self.use_generated_page()
        url = '/api/admin/release-downloads/word/'
        content = b'local file bytes'

        def upload(version, data=content, filename='WordUpdater notes.txt'):
            return self.client.post(url, {'version': version, 'file': SimpleUploadedFile(filename, data),
                                          'release_notes': '1. 更新说明'},
                                    HTTP_X_CSRFTOKEN=self.csrf)

        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(upload('1.2.3.4').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        original_time = timezone.now() - timedelta(days=2)
        Resource.objects.filter(slug='word').update(updated_at=original_time)
        initial_excel = next(p for p in self.client.get('/api/bootstrap/').json()['public']['products']
                             if p['id'] == 'excel')
        excel_version = initial_excel.get('download_version', initial_excel['version'])
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)), \
                patch('xyserver.release_assets.open_github', side_effect=AssertionError('Unexpected GitHub request')):
            self.assertEqual(upload('1.2.3.4').status_code, 400)
            result = upload('1.2.3')
            self.assertEqual(result.status_code, 200)
            self.assertEqual(result.json()['item']['source'], 'local-upload')
            product = self.client.get('/api/bootstrap/').json()['public']['products'][0]
            self.assertEqual(product['versions'][0]['version'], '1.2.3')
            self.assertEqual(product['versions'][0]['summary'], '1. 更新说明')
            first_published_at = product['versions'][0]['published_at']
            self.assertEqual(datetime.fromisoformat(first_published_at).utcoffset(), timedelta(hours=8))
            self.assertEqual(self.client.get('/update/manifest.json').json()['products']['word']['published_at'],
                             first_published_at)
            updated_time = Resource.objects.get(slug='word').updated_at
            self.assertGreater(updated_time, original_time)
            self.assertEqual(upload('bad-version').status_code, 400)
            self.assertEqual(upload('1.2.4', b'').status_code, 400)
            self.assertEqual(Resource.objects.get(slug='word').updated_at, updated_time)
            self.assertEqual(upload('1.2.4', b'plain bytes', 'extensionless').status_code, 200)
            download = self.client.get('/downloads/resources/word')
            self.assertEqual(b''.join(download.streaming_content), b'plain bytes')
            self.assertIn('extensionless', download['Content-Disposition'])
            self.assertEqual(download['Content-Type'], 'application/octet-stream')
            download.close()
            self.assertEqual(self.client.get('/update/manifest.json').json()['products']['word']['version'], '1.2.4.0')
            self.assertEqual(self.client.get('/updates/word.json').json()['version'], '1.2.4')
            self.assertEqual(self.client.get('/update/manifest.json').json()['files']['resource:word']['version'], '1.2.4')
            response = self.client.get('/')
            self.assertContains(response, '<div id="hero-stats" class="hero-meta"><div><strong class="num">1.2.4</strong>')
            versions = {p['id']: p.get('download_version', p['version'])
                        for p in self.client.get('/api/bootstrap/').json()['public']['products']}
            self.assertEqual(versions, {'word': '1.2.4', 'excel': excel_version})
            from xyserver.release_assets import registry
            saved_entry = registry()['word']
            self.assertEqual(self.write(url, {'version': '1.2.6'}, method='patch').status_code, 200)
            self.assertEqual(registry()['word'], saved_entry)
            download = self.client.get('/downloads/resources/word')
            self.assertEqual(b''.join(download.streaming_content), b'plain bytes')
            self.assertIn('extensionless', download['Content-Disposition'])
            download.close()
            self.assertEqual(self.client.get('/updates/word.json').json()['version'], '1.2.6')
            patched_manifest = self.client.get('/update/manifest.json').json()['products']['word']
            self.assertEqual(patched_manifest['published_at'], saved_entry['published_at'])
            self.assertEqual(patched_manifest['published_on'], saved_entry['published_on'])
            patched_history = {entry['version']: entry for entry in patched_manifest['releases']}
            self.assertEqual(patched_history['1.2.6']['published_at'], saved_entry['published_at'])
            self.assertEqual(patched_history['1.2.4']['published_at'], saved_entry['published_at'])
            self.assertContains(self.client.get('/'), '1.2.6')
            self.assertEqual(upload('1.2.7', b'new bytes').status_code, 200)
            latest_manifest = self.client.get('/update/manifest.json').json()['products']['word']
            latest_history = {entry['version']: entry for entry in latest_manifest['releases']}
            self.assertEqual(latest_history['1.2.4']['published_at'], saved_entry['published_at'])
            self.assertEqual(latest_manifest['published_at'], registry()['word']['published_at'])
            self.assertEqual(self.client.get('/updates/word.json').json()['version'], '1.2.7')

    def test_lighthouse_operations_read_cloud_metrics_and_keep_cached_values_on_error(self):
        from django.core.cache import cache
        from xyserver import lighthouse

        quota_url = '/api/admin/operations/quota/'
        renewal_url = '/api/admin/operations/renewal/'
        now = timezone.now()
        instance = 'lhins-fixture'

        def package(start, end, total, used):
            return {'StartTime': (now + timedelta(days=start)).isoformat(),
                    'EndTime': (now + timedelta(days=end)).isoformat(),
                    'TrafficPackageTotal': total, 'TrafficUsed': used,
                    'TrafficPackageRemaining': total - used}

        packages = [package(-7, 7, 300, 50), package(-1, 1, 100, 100), package(-10, -3, 100, 1)]
        traffic_reply = {'InstanceTrafficPackageSet': [
            {'InstanceId': 'lhins-other', 'TrafficPackageSet': [package(-1, 1, 9000, 10)]},
            {'InstanceId': instance, 'TrafficPackageSet': packages},
        ]}
        expiry = (now + timedelta(days=120)).isoformat()
        expiry_reply = {'InstanceSet': [{'InstanceId': instance, 'ExpiredTime': expiry}]}
        variables = {'XYCABIN_TENCENT_REGION': 'ap-shanghai', 'XYCABIN_TENCENT_INSTANCE_ID': instance,
                     'TENCENTCLOUD_SECRET_ID': 'test-id', 'TENCENTCLOUD_SECRET_KEY': 'test-key'}
        cache.clear()
        self.addCleanup(cache.clear)
        with (patch.dict('os.environ', variables, clear=False),
              patch.object(lighthouse, 'request', side_effect=[traffic_reply, expiry_reply, TimeoutError]) as request):
            self.client.force_login(self.member)
            self.assertEqual(self.client.get(quota_url).status_code, 403)
            request.assert_not_called()
            self.client.force_login(self.admin)
            quota = self.client.get(quota_url)
            traffic = quota.json()['traffic']
            self.assertEqual(traffic['state'], 'current')
            self.assertEqual(traffic['value'], {'used': 150, 'total': 400, 'available': 250,
                                                'period_end': (now + timedelta(days=1)).isoformat()})
            self.assertNotContains(quota, 'test-key')
            self.assertEqual(self.client.get(quota_url).json()['traffic'], traffic)
            self.assertEqual(request.call_count, 1)
            self.assertEqual(self.client.get(renewal_url).json()['server_expiry']['value'], expiry)
            self.assertEqual(request.call_count, 2)
            read_cache = cache.get
            def last_success(key):
                return read_cache(key) if key.endswith(':last-success') else None

            with (patch.object(cache, 'get', side_effect=last_success),
                  patch.object(cache, 'add', return_value=True)):
                with self.assertLogs('xyserver.lighthouse', level='WARNING'):
                    stale = self.client.get(quota_url).json()['traffic']
            self.assertEqual(stale, {**traffic, 'state': 'stale'})
        with (patch.dict('os.environ', {**variables, 'TENCENTCLOUD_SECRET_KEY': ''}, clear=False),
              patch.object(lighthouse, 'request') as request):
            self.assertEqual(self.client.get(quota_url).json()['traffic'], {'state': 'not_configured'})
            request.assert_not_called()

    def test_disk_cleanup_keeps_active_files_and_clears_rebuildable_caches(self):
        import os
        url = '/api/admin/operations/disk-cleanup/'
        self.client.force_login(self.member)
        self.assertEqual(self.client.get(url).status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        from xyserver.views import read_site_delivery

        with TemporaryDirectory() as directory, override_settings(RUNTIME_ROOT=Path(directory), SITE_ROOT=Path(directory)):
            root = Path(directory)
            page = root / 'page.html'
            page.write_text('<script id="installer-assets" type="application/json">{"packages":{}}</script>', encoding='utf-8')
            self.assertEqual(read_site_delivery(page, 0, 0)[1], {})
            cache = root / 'AC-Original Code/src/xyserver/__pycache__/operations.cpython-312.pyc'
            cache.parent.mkdir(parents=True)
            cache.write_bytes(b'bytecode')
            unrelated = root / 'uploaded.cpython-312.pyc'
            unrelated.write_bytes(b'keep')
            stale = root / '.attachment-leftover'
            recent = root / '.attachment-in-progress'
            attachment = root / 'release-downloads' / 'word' / ('a' * 64) / 'installer.exe'
            attachment.parent.mkdir(parents=True)
            staged = attachment.with_name('.staging-leftover')
            for path in (stale, recent, attachment, staged):
                path.write_bytes(b'1234')
            past = (timezone.now() - timedelta(days=3)).timestamp()
            for path in (stale, staged, attachment):
                os.utime(path, (past, past))
            candidates = {item['name']: item for item in self.client.get(url).json()['items']}
            for candidate in (stale, staged, cache):
                self.assertIn(candidate.name, candidates)
            for active in (recent, unrelated):
                self.assertNotIn(active.name, candidates)
            self.assertTrue(stale.exists())
            selected = [candidates[stale.name]['id'], candidates[cache.name]['id'], 'memory_cache']
            response = self.write(url, {'items': selected})
            self.assertEqual(response.status_code, 200)
            counts = response.json()
            self.assertGreaterEqual(counts.pop('memory_cache'), 1)
            self.assertEqual(counts, {'removed': 2, 'bytes': 12, 'skipped': 0, 'failed': 0})
            self.assertEqual(read_site_delivery.cache_info().currsize, 0)
            for kept in (unrelated, staged, recent, attachment):
                self.assertTrue(kept.exists())
            self.assertFalse(cache.exists())
            self.assertFalse(stale.exists())
            self.assertEqual(self.write(url, {'items': [selected[0]]}).json()['skipped'], 1)

    def test_disk_history_requires_admin_and_explicit_confirmation(self):
        from xyserver import disk_inventory
        url = '/api/admin/operations/disk-cleanup/'
        key = 'history:' + 'a' * 64
        with patch.object(disk_inventory, 'host_storage') as helper:
            self.client.force_login(self.member)
            self.assertEqual(self.client.get(url).status_code, 403)
            helper.assert_not_called()
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            helper.return_value = {'items': [{'id': key, 'kind': 'history', 'size': 100}]}
            listing = self.client.get(url).json()
            self.assertTrue(listing['history_available'])
            self.assertIn(key, [item['id'] for item in listing['items']])
            helper.assert_called_once_with('candidates')
            helper.reset_mock()
            self.assertEqual(self.write(url, {'items': [key]}).status_code, 400)
            helper.assert_not_called()
            helper.return_value = {'removed': 1, 'skipped': 0, 'failed': 0, 'bytes': 100}
            cleaned = self.write(url, {'items': [key, key], 'confirm_history': True}).json()
            self.assertEqual((cleaned['removed'], cleaned['bytes']), (1, 100))
            helper.assert_called_once_with([key])
            helper.return_value = None
            self.assertFalse(self.client.get(url).json()['history_available'])

    def test_deployment_cleanup_requires_explicit_confirmation_and_uses_host_worker(self):
        from xyserver import disk_inventory
        url = '/api/admin/operations/disk-cleanup/'
        key = 'deployment:' + 'b' * 64
        with patch.object(disk_inventory, 'host_storage') as helper:
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            helper.return_value = {'deployment_available': True, 'items': [
                {'id': key, 'kind': 'deployment', 'deployment_type': 'archive', 'size': 4096}
            ]}
            listing = self.client.get(url).json()
            self.assertTrue(listing['deployment_available'])
            self.assertIn(key, [item['id'] for item in listing['items']])
            helper.reset_mock()
            self.assertEqual(self.write(url, {'items': [key], 'confirm_history': True}).status_code, 400)
            helper.assert_not_called()
            helper.return_value = {'removed': 1, 'skipped': 0, 'failed': 0, 'bytes': 4096}
            result = self.write(url, {'items': [key], 'confirm_deployment': True}).json()
            self.assertEqual((result['removed'], result['bytes']), (1, 4096))
            helper.assert_called_once_with([key])
            helper.return_value = {'items': []}
            self.assertFalse(self.client.get(url).json()['deployment_available'])

    def test_empty_sudoers_cleanup_requires_admin_and_its_own_confirmation(self):
        from xyserver import disk_inventory
        url = '/api/admin/operations/disk-cleanup/'
        key = 'sudoers_empty:' + 'c' * 64
        with patch.object(disk_inventory, 'host_storage') as helper:
            self.client.force_login(self.member)
            self.assertEqual(self.client.get(url).status_code, 403)
            helper.assert_not_called()
            self.client.force_login(self.admin)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            helper.return_value = {'empty_sudoers_available': True, 'items': [
                {'id': key, 'kind': 'sudoers_empty', 'size': 0}
            ]}
            listing = self.client.get(url).json()
            self.assertTrue(listing['empty_sudoers_available'])
            self.assertIn(key, [item['id'] for item in listing['items']])
            helper.reset_mock()
            self.assertEqual(self.write(url, {'items': [key], 'confirm_deployment': True}).status_code, 400)
            self.assertEqual(self.write(url, {
                'items': ['sudoers_empty:/tmp/snap-private-tmp'], 'confirm_empty_sudoers': True,
            }).status_code, 400)
            helper.assert_not_called()
            helper.return_value = {'removed': 1, 'skipped': 0, 'failed': 0, 'bytes': 0}
            cleaned = self.write(url, {'items': [key], 'confirm_empty_sudoers': True}).json()
            self.assertEqual((cleaned['removed'], cleaned['bytes']), (1, 0))
            helper.assert_called_once_with([key])
            helper.return_value = {'items': []}
            self.assertFalse(self.client.get(url).json()['empty_sudoers_available'])

    def test_disk_and_memory_details_account_for_reported_capacity(self):
        from xyserver import disk_inventory, operations

        self.client.force_login(self.admin)
        with TemporaryDirectory() as directory:
            mount = Path(directory).resolve()
            site = mount / 'site'
            runtime = site / 'data'
            runtime.mkdir(parents=True)
            (mount / 'system').mkdir()
            (mount / 'system' / 'package.bin').write_bytes(b'files')
            (mount / 'var' / 'log').mkdir(parents=True)
            (mount / 'var' / 'log' / 'app.log').write_bytes(b'logs')
            asset = runtime / 'fixture.blob'
            asset.write_bytes(b'resource')
            with (override_settings(SITE_ROOT=site, RUNTIME_ROOT=runtime),
                  patch.object(disk_inventory, 'mount_root', return_value=mount),
                  patch.object(disk_inventory, 'website_locations', return_value={
                      site: 'website', runtime: 'website', asset: 'skills'
                  })):
                disk = self.client.get('/api/admin/operations/disk/').json()
                self.assertEqual(disk['state'], 'ready')
                self.assertGreater(disk['buckets']['skills'], 0)
                self.assertIn('/system', [entry['path'] for entry in disk['folders']])
                logs = next(entry for entry in disk['folders'] if entry['path'] == '/var/log')
                self.assertEqual(logs['category'], '系统与服务日志')
                self.assertGreater(logs['bytes'], 0)
                self.assertEqual(sum(disk['buckets'].values())+disk['other_files']+disk['unattributed'], disk['used'])
                self.assertEqual(disk['used']+disk['available']+disk['reserved'], disk['total'])
                disk_inventory.invalidate()
        memory = operations.memory_status()
        self.assertEqual(sum(memory['breakdown'].values()), memory['total'])
        self.assertEqual(memory['used'] + memory['breakdown']['free'], memory['total'])

    def test_resource_management_size_and_legacy_attachment_uploader(self):
        from .release_assets import REGISTRY_KEY, release_file

        self.login()
        with TemporaryDirectory() as directory, override_settings(RUNTIME_ROOT=Path(directory)):
            entry = {'filename': 'WordUpdater_Setup.exe', 'tag': '1.0.4', 'sha256': 'a' * 64,
                     'size': 3, 'source': 'local-upload'}
            attachment = release_file('word', entry)
            attachment.parent.mkdir(parents=True)
            attachment.write_bytes(b'test file')
            SiteSettings.objects.update_or_create(key=REGISTRY_KEY, defaults={'data': {'word': entry}})
            AuditEvent.objects.create(actor=self.admin, action='release.replace', target='word')
            package = {'excel': {'filename': 'Excel_Iterate_Setup.exe', 'bytes': 123}}
            with patch('xyserver.views.site_delivery', return_value=('', package)):
                response = self.client.get('/api/admin/resources/')
            rows = {row['id']: row for row in response.json()['items']}
            self.assertEqual((rows['word']['size'], rows['word']['owner']), (9, self.admin.username))
            self.assertEqual((rows['excel']['size'], rows['excel']['owner']), (123, '系统内置'))

    def test_renewal_credentials_require_superadmin_and_current_password(self):
        url = '/api/admin/operations/renewal/domain/credentials/'
        ordinary = Client()
        ordinary.force_login(self.admin)
        self.assertEqual(ordinary.post(url, {'password': 'preview-admin'}, content_type='application/json').status_code, 403)
        superadmin = User.objects.create_superuser('renewal-owner', password='preview-admin')
        ordinary.force_login(superadmin)
        fake = {'XYCABIN_DOMAIN_RENEW_USERNAME': 'preview-domain', 'XYCABIN_DOMAIN_RENEW_PASSWORD': 'local-demo'}
        with patch.dict('os.environ', fake):
            self.assertNotContains(ordinary.get('/api/admin/operations/renewal/'), 'local-demo')
            self.assertEqual(ordinary.post(url, {'password': 'wrong'}, content_type='application/json').status_code, 403)
            result = ordinary.post(url, {'password': 'preview-admin'}, content_type='application/json')
            self.assertEqual(result.json(), {'username': 'preview-domain', 'password': 'local-demo'})
            self.assertIn('no-store', result.headers['Cache-Control'])

    def test_renewal_domain_expiry_comes_from_server_environment(self):
        self.login()
        stored = SiteSettings.objects.get(key='main')
        stored.data['domain_expiry_local'] = '2027-01-01T12:00'
        stored.save(update_fields=['data'])
        expiry = '2027-11-14T18:50:37+08:00'
        with patch.dict('os.environ', {'XYCABIN_DOMAIN_EXPIRES_AT': expiry}):
            self.assertEqual(self.client.get('/api/admin/operations/renewal/').json()['domain_expiry'], expiry)
        with patch.dict('os.environ', {'XYCABIN_DOMAIN_EXPIRES_AT': ''}):
            self.assertIsNone(self.client.get('/api/admin/operations/renewal/').json()['domain_expiry'])
        self.assertNotIn('domain_expiry_local', self.client.get('/api/admin/settings/').json()['item'])

    def test_aliyun_expiry_overrides_manual_and_keeps_last_success(self):
        from django.core.cache import cache
        from xyserver import aliyun_domain

        self.login()
        url = '/api/admin/operations/renewal/'
        expiry = '2028-11-14T10:50:37+00:00'
        manual = '2027-11-14T18:50:37+08:00'
        credentials = {
            'XYCABIN_ALIYUN_DOMAIN': 'example.test',
            'ALIBABA_CLOUD_ACCESS_KEY_ID': 'local-test-id',
            'ALIBABA_CLOUD_ACCESS_KEY_SECRET': 'local-test-secret',
            'XYCABIN_DOMAIN_EXPIRES_AT': manual,
        }
        cache.clear()
        self.addCleanup(cache.clear)
        with (patch.dict('os.environ', credentials),
              patch.object(aliyun_domain, 'query_expiry', side_effect=[expiry, TimeoutError('local-test-secret')]) as query):
            payload = self.client.get(url).json()
            self.assertEqual(payload['domain_expiry'], expiry)
            self.assertEqual(payload['domain_expiry_status']['state'], 'current')
            self.assertNotIn('local-test-secret', str(payload))
            self.assertEqual(self.client.get(url).json(), payload)
            query.assert_called_once_with('example.test', 'local-test-id', 'local-test-secret')

            original_get = cache.get
            with patch.object(cache, 'get', side_effect=lambda key: (
                    original_get(key) if key.endswith(':last-success') or not key.startswith('aliyun-domain:') else None
            )), self.assertLogs('xyserver.aliyun_domain', level='WARNING') as log:
                stale = self.client.get(url).json()
            self.assertEqual(stale['domain_expiry'], expiry)
            self.assertEqual(stale['domain_expiry_status']['state'], 'stale')
            self.assertNotIn('local-test-secret', ' '.join(log.output))
            self.assertEqual(query.call_count, 2)

        cache.clear()
        with (patch.dict('os.environ', credentials),
              patch.object(aliyun_domain, 'query_expiry', side_effect=TimeoutError),
              self.assertLogs('xyserver.aliyun_domain', level='WARNING')):
            fallback = self.client.get(url).json()
        self.assertEqual(fallback['domain_expiry'], manual)
        self.assertEqual(fallback['domain_expiry_status']['state'], 'fallback')

    def test_renewal_urls_support_provider_specific_https_console_links(self):
        from xyserver.operations import renewal_link

        link = 'https://dc.console.aliyun.com/?domain=example.test'
        default = (
            'https://dc.console.aliyun.com/next/index?spm=5176.12818093_47.resourceCenter.1.57ea2cc9c0HwgD'
            '#/domain-list/all?type='
        )
        for value, expected in ((link, link), ('http://dc.console.aliyun.com/', default),
                                ('https://dc.console.aliyun.com.example.test/', default)):
            with patch.dict('os.environ', {'XYCABIN_DOMAIN_RENEW_URL': value}):
                self.assertEqual(renewal_link('XYCABIN_DOMAIN_RENEW_URL', default, 'aliyun.com'), expected)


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
        hidden = ['tools', 'category/custom-pane', 'learning', 'links']
        Category.objects.create(slug='custom-pane', name='自定义导航分类')
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {'hidden': hidden}, method='patch').status_code, 403)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(endpoint, {'hidden': [[]]}, method='patch').status_code, 400)
        self.assertEqual(self.write(endpoint, {'hidden': ['unknown-page']}, method='patch').status_code, 400)
        SiteSettings.objects.create(key='navigation_pane', data={'hidden': ['welcome', 'tools', 'admin']})
        self.assertEqual(self.client.get(endpoint).json()['hidden'], ['welcome', 'tools'])
        self.assertEqual(self.write(endpoint, {'hidden': hidden}, method='patch').status_code, 200)
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(set(public['navigation_hidden']), set(hidden))
        self.assertIn('tools', [category['id'] for category in public['categories']])
        self.assertIn('custom-pane', [category['id'] for category in public['categories']])
        self.assertEqual(self.write('/api/admin/categories/custom-pane/', method='delete').status_code, 200)
        self.assertNotIn('category/custom-pane', self.client.get(endpoint).json()['hidden'])

    def test_web_directory_defaults_and_admin_save(self):
        url = '/api/admin/web-directory/'
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.client.get(url).status_code, 403)
        groups = self.client.get('/api/bootstrap/').json()['public']['web_directory']
        self.assertEqual([group['name'] for group in groups], ['知识导航', '工具导航', 'Agent 应用', '团队空间'])
        self.assertEqual(sum(len(group['links']) for group in groups), 17)
        agent_urls = {item['url'] for item in groups[2]['links']}
        self.assertTrue({'https://claude.ai/', 'https://qoder.com/'} <= agent_urls)
        self.assertEqual(groups[1]['links'][0]['url'], 'https://download.rsmchina.com.cn/#/login')
        self.assertEqual(self.write(url, {'groups': [], 'revision': 0}, method='patch').status_code, 403)
        self.login()
        original = self.client.get(url).json()
        entry = {'name': '清单', 'description': '', 'url': 'https://example.test/a'}
        group = {'name': '审计资料', 'links': [entry]}
        for link in ('javascript:alert(1)', 'https://name:pass@example.test', 'https://example.test:bad'):
            invalid = {**group, 'links': [{**entry, 'url': link}]}
            self.assertEqual(self.write(url, {'groups': [invalid], 'revision': 0}, method='patch').status_code, 400)
        self.assertEqual(self.client.get(url).json(), original)
        saved = self.write(url, {'groups': [group], 'revision': 0}, method='patch')
        self.assertEqual(saved.status_code, 200)
        self.assertEqual(saved.json()['revision'], 1)
        self.assertEqual(self.write(url, {'groups': [], 'revision': 0}, method='patch').status_code, 409)
        self.assertEqual(self.client.get('/api/bootstrap/').json()['public']['web_directory'], [group])
        self.assertEqual(self.write(url, {'groups': [], 'revision': 1}, method='patch').status_code, 200)
        self.assertEqual(self.client.get('/api/bootstrap/').json()['public']['web_directory'], [])

    def test_ensure_web_directory_entries_preserves_custom_links(self):
        from .services import ensure_web_directory_entries, web_directory_settings
        custom_groups = [
            {'name': '知识导航', 'links': [{'name': '企查查', 'description': '查询', 'url': 'https://www.qcc.com/'}]},
            {'name': 'Agent 应用', 'links': [
                {'name': 'GitHub', 'description': '代码', 'url': 'https://github.com/'},
                {'name': 'CustomOne', 'description': '自定义1', 'url': 'https://custom-one.example/', 'badge': 'C1'},
                {'name': 'CustomTwo', 'description': '自定义2', 'url': 'https://custom-two.example/'},
            ]},
        ]
        SiteSettings.objects.update_or_create(key='web_directory', defaults={'data': {'groups': custom_groups, 'revision': 5}})
        added = ensure_web_directory_entries('Agent 应用')
        self.assertEqual(added, ['Claude', 'Qoder'])
        after = web_directory_settings()
        self.assertEqual(after['revision'], 6)
        agent = next(g for g in after['groups'] if g['name'] == 'Agent 应用')
        self.assertEqual(agent['links'][:3], custom_groups[1]['links'])
        self.assertEqual([x['url'] for x in agent['links']], [
            'https://github.com/', 'https://custom-one.example/', 'https://custom-two.example/',
            'https://claude.ai/', 'https://qoder.com/',
        ])
        # Second call is idempotent and does not bump revision or duplicate entries.
        self.assertEqual(ensure_web_directory_entries('Agent 应用'), [])
        self.assertEqual(web_directory_settings()['revision'], 6)

    def test_public_update_manifest_follows_active_download_sources(self):
        url = '/update/manifest.json'
        guest = Client()
        with (TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)),
              patch('xyserver.views.site_delivery', return_value=('', {'excel': {'version': '0.9.9.7'}}))):
            from .release_assets import RELEASE_ASSETS, release_file
            Resource.objects.filter(slug='word').update(
                updated_at=datetime(2026, 12, 19, 12, 33, 46, tzinfo=dt_timezone.utc))
            Resource.objects.filter(slug='excel').update(
                updated_at=datetime(2026, 12, 20, 6, 43, 19, tzinfo=dt_timezone.utc))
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
            self.assertEqual(data['products']['word']['published_on'], '2026-12-19')
            self.assertEqual(data['products']['excel']['published_on'], '2026-12-20')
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
            data['direct_download_version'] = '0.9.10'
            self.assertEqual(self.write(settings_url, data, method='patch').status_code, 200)
            direct_product = guest.get(url).json()['products']['word']
            self.assertEqual(direct_product['version'], '0.9.10.0')
            self.assertEqual(direct_product['published_on'], '2026-12-19')
            self.assertEqual(self.write(settings_url, {'direct_download_url': 'https://example.test/changed.exe'},
                                        method='patch').status_code, 200)
            self.assertNotIn('word', guest.get(url).json()['products'])

    def test_update_manifest_uses_admin_modified_date_in_publication_timezone(self):
        Resource.objects.filter(slug='word').update(
            updated_at=datetime(2026, 12, 31, 18, 0, tzinfo=dt_timezone.utc))
        Resource.objects.filter(slug='excel').update(
            updated_at=datetime(2026, 12, 31, 15, 59, 59, tzinfo=dt_timezone.utc))
        products = Client().get('/update/manifest.json').json()['products']
        self.assertEqual(products['word']['published_on'], '2027-01-01')
        self.assertEqual(products['word']['published_at'], '2027-01-01T02:00:00+08:00')
        self.assertEqual(products['excel']['published_on'], '2026-12-31')
        self.assertEqual(products['excel']['published_at'], '2026-12-31T23:59:59+08:00')
        self.assertEqual(products['excel']['releases'][0]['published_at'], '2026-12-31T23:59:59+08:00')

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
        self.assertEqual(mail.outbox[0].subject, 'FinAxis 注册审核通过')
        self.assertIn('FinAxis 注册申请', mail.outbox[0].body)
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
        settings.data.update(site_title='AuditCabin', site_intro='打开 XyCabin 指南')
        settings.save(update_fields=['data'])
        product = Resource.objects.get(slug='word')
        product.data['versions'][0]['summary'] = 'XyCabin 使用指南'
        product.save(update_fields=['data'])
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(public['site']['title'], 'FinAxis')
        self.assertEqual(public['site']['intro'], '打开 FinAxis 指南')
        word = next(item for item in public['products'] if item['id'] == 'word')
        self.assertEqual(word['versions'][0]['summary'], 'FinAxis 使用指南')
        settings.refresh_from_db()
        self.assertEqual(settings.data['site_title'], 'AuditCabin')
        settings.data.update(site_title='XyCabin', site_intro='打开 AuditCabin 指南')
        settings.save(update_fields=['data'])
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(public['site']['title'], 'FinAxis')
        self.assertEqual(public['site']['intro'], '打开 FinAxis 指南')

    def test_brand_icon_requires_welcome_and_only_changes_icon(self):
        endpoint = '/api/admin/brand-icon/'
        def save(icon, **extra):
            return self.write(endpoint, dict(brand_icon=icon, **extra), method='patch')
        self.assertEqual(save('prism').status_code, 401)
        User.objects.filter(pk=self.admin.pk).update(grants=['site'])
        User.objects.filter(pk=self.other.pk).update(grants=['welcome'])
        for account in (self.member, self.admin, self.other):
            self.client.force_login(account)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            if account != self.other:
                self.assertEqual(save('prism').status_code, 403)
        self.assertEqual(self.client.patch(endpoint, '{}', content_type='application/json').status_code, 403)
        existing = {'site_title': '自定义站名', 'session_hours': 7, 'brand_icon': 'retired'}
        SiteSettings.objects.filter(key='main').update(data=existing)
        self.assertEqual(self.client.get('/api/admin/welcome-downloads/').json()['brand_icon'], 'axis')
        for invalid in ('other', 'Axis', '', [], {}, None):
            self.assertEqual(save(invalid).status_code, 400)
        self.assertEqual(save('prism', site_title='未授权改名').status_code, 400)
        self.assertEqual(SiteSettings.objects.get(key='main').data, existing)
        visitor = Client()
        for icon in ('ribbon', 'axis', 'prism'):
            self.assertEqual(save(icon).json(), {'brand_icon': icon})
            self.assertEqual(self.client.get('/api/admin/welcome-downloads/').json()['brand_icon'], icon)
            self.assertEqual(self.client.get('/api/auth/session/').json()['brand_icon'], icon)
            self.assertEqual(self.client.get('/api/auth/session/?music=1').json()['brand_icon'], icon)
            self.assertEqual(visitor.get('/api/bootstrap/').json()['public']['site'], {'brand_icon': icon})
            site = self.client.get('/api/bootstrap/').json()['public']['site']
            self.assertEqual((site['title'], site['brand_icon']), ('自定义站名', icon))
        self.assertEqual(SiteSettings.objects.get(key='main').data, {**existing, 'brand_icon': 'prism'})
        self.assertEqual(AuditEvent.objects.filter(action='brand_icon.update', actor=self.other).count(), 3)
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write('/api/admin/settings/', {'brand_icon': 'axis'}, 'patch').status_code, 403)
        self.assertEqual(self.write('/api/admin/settings/', {'site_title': '新站名'}, 'patch').status_code, 200)
        self.assertEqual(SiteSettings.objects.get(key='main').data['brand_icon'], 'prism')
        self.assertEqual(visitor.post('/api/guest/').status_code, 200)
        site = visitor.get('/api/bootstrap/').json()['public']['site']
        self.assertEqual((site['title'], site['brand_icon']), ('新站名', 'prism'))

    def test_category_resource_and_guides_crud_reflects_public_site(self):
        self.login()
        category = {'id': 'new-tools', 'name': '新分类', 'caption': '说明', 'icon': 'tools', 'position': 5, 'visible': True}
        self.assertEqual(self.write('/api/admin/categories/', category).status_code, 201)
        resource = {'id': 'new-resource', 'category': 'new-tools', 'name': '新资源', 'version': '1.0.0', 'summary': '摘要', 'purpose': '介绍', 'filename': 'new.zip', 'download_url': 'https://example.test/new.zip', 'position': 5, 'visible': True, 'guides': [{'title': '新功能', 'summary': '说明', 'steps': ['步骤一'], 'note': ''}]}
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

    def test_new_catalog_uses_shared_folders_and_submission_flow(self):
        self.login()
        slug = 'audit-template-library'
        category = {'id': slug, 'name': '审计模板', 'icon': 'tools', 'position': 30, 'visible': True}
        self.assertEqual(self.write('/api/admin/categories/', category).status_code, 201)
        endpoint = f'/api/catalog/{slug}/'
        folder = self.write(endpoint, {'name': '工作底稿'}).json()['item']['id']
        self.assertEqual(self.client.get(endpoint).json()['items'][0]['size'], 0)
        self.assertEqual(self.client.get('/api/catalog/skills/', {'parent': folder}).status_code, 404)
        self.assertEqual(self.client.get(endpoint, {'group': 'type'}).json()['groups'], [{'group_key': '文件夹', 'count': 1}])
        self.assertEqual(self.write(f'/api/admin/categories/{slug}/', method='delete').status_code, 400)
        with TemporaryDirectory() as runtime, override_settings(RUNTIME_ROOT=Path(runtime)):
            self.client.force_login(self.member)
            self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
            options = self.client.get('/api/uploads/').json()['categories']
            self.assertIn(slug, [item['id'] for item in options])
            content = b'print("template")'
            response = self.client.post('/api/uploads/', self.submission_form(
                category=slug, file_type='py', file=SimpleUploadedFile('template.py', content)),
                HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(response.status_code, 201, response.content)
            self.login()
            identity = response.json()['item']['id']
            review = self.write(f'/api/admin/uploads/{identity}/', {'status': 'approved'}, method='patch')
            self.assertEqual(review.status_code, 200, review.content)
            resource = review.json()['item']['published_slug']
            self.assertEqual(self.write(endpoint + f'resource-{resource}/move/', {'parent': folder}).status_code, 200)
            self.assertEqual(self.client.get(endpoint).json()['items'][0]['size'], len(content))
            self.assertEqual(self.client.get(endpoint, {'parent': folder}).json()['items'][0]['resource'], resource)

    def test_category_tabs_are_opt_in_and_independent_of_sidebar(self):
        self.login()
        endpoint = '/api/admin/categories/'
        data = dict(id='team', name='自定义', icon='tools', position=5, visible=True)
        self.assertFalse(self.write(endpoint, data).json()['item']['show_in_nav'])
        url = endpoint + 'team/'
        self.assertEqual(self.write(url, dict(data, show_in_nav=1), method='patch').status_code, 400)
        self.assertTrue(self.write(url, dict(data, show_in_nav=True), method='patch').json()['item']['show_in_nav'])
        self.assertTrue(self.write(url, data, method='patch').json()['item']['show_in_nav'])
        self.write('/api/admin/navigation-pane/', {'hidden': ['category/team']}, method='patch')
        public = self.client.get('/api/bootstrap/').json()['public']
        self.assertEqual(public['navigation_hidden'], ['category/team'])
        self.assertEqual([c['id'] for c in public['categories'] if c['show_in_nav']],
                         list(Category.objects.filter(visible=True).values_list('slug', flat=True)))
        self.write(url, dict(data, visible=False), method='patch')
        self.assertNotIn('team', [c['id'] for c in self.client.get('/api/bootstrap/').json()['public']['categories']])
        self.assertEqual(self.write(endpoint + 'skills/groups/', {}).status_code, 404)
        self.assertEqual(self.write('/api/admin/resources/ppt-master/group/', {}, method='patch').status_code, 404)

    def test_catalog_group_preview_uses_visible_names_and_counts_across_pages(self):
        self.login()
        cat = Category.objects.create(slug='custom', name='自定义')
        url = '/api/catalog/custom/'
        folder = self.write(url, {'name': '文件夹', 'index_number': '10'}).json()['item']['id']
        Resource.objects.bulk_create([
            Resource(slug=f'link-{i}', category=cat, data={'name': f'链接{i}', 'filename': 'a.zip'},
                     visible=i < 32, library_index='2' if i == 0 else '') for i in range(33)])
        fields = ['index', 'type', 'owner', 'size', 'modified', 'name']
        query = {'group': fields, 'group_value': '', 'page': 2}
        result = self.client.get(url, query).json()
        self.assertEqual(result['groups'], [{'group_key': '2', 'count': 1}, {'group_key': '10', 'count': 1},
                                            {'group_key': '', 'count': 31}])
        self.assertEqual((result['total'], result['pages'], len(result['items'])), (31, 2, 1))
        path = result['items'][0]['group_path']
        self.assertEqual(path[:4], ['', 'ZIP', '未记录', '5'])
        self.assertEqual(len(path), 6)
        self.assertIn({'path': path[:4], 'count': 31}, result['group_counts'])
        desc = self.client.get(url, {'group': 'index', 'group_order': 'desc'}).json()
        self.assertEqual([g['group_key'] for g in desc['groups']], ['10', '2', ''])
        self.assertEqual(desc['items'][0]['id'], folder)
        self.assertEqual(self.client.get(url, {'manage': '1', 'group': 'name'}).status_code, 400)
        self.assertEqual(self.client.get(url, {'group': ['name', 'name']}).status_code, 400)
        User.objects.filter(pk=self.admin.pk).update(first_name='新昵称')
        rows = self.client.get(url, {'group': ['owner', 'size'], 'q': '文件夹'}).json()['items']
        self.assertEqual(rows[0]['group_path'], [rows[0]['person']['name'], '0'])
        self.assertEqual(rows[0]['owner'], '新昵称')

    def test_catalog_library_reuses_approved_resources_and_keeps_folders_scoped(self):
        skills = '/api/catalog/skills/'
        tools = '/api/catalog/tools/'
        resource = skills + 'resource-ppt-master/'
        self.assertEqual(self.client.get(skills).status_code, 401)
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        self.assertEqual(self.write(skills, {'name': '图稿'}).status_code, 403)
        self.assertEqual(self.write(resource, {'name': '图稿'}, method='patch').status_code, 403)
        self.login()
        folder = self.write(skills, {'name': '图稿', 'index_number': '2'}).json()['item']['id']
        self.assertEqual(self.write(tools, {'name': '图稿'}).status_code, 201)
        self.assertEqual(self.client.get('/api/learning/', {'parent': folder}).status_code, 404)
        self.assertEqual(self.client.get(tools, {'parent': folder}).status_code, 404)
        self.assertEqual(self.write(resource, {'name': '演示资料', 'index_number': '10'}, method='patch').status_code, 200)
        listing = self.client.get(skills, {'sort': 'index', 'direction': 'desc'}).json()
        self.assertEqual(listing['items'][0]['name'], '演示资料')
        self.assertEqual(listing['items'][1]['kind'], 'folder')
        default_listing = self.client.get(skills).json()['items']
        self.assertEqual([item['index_number'] for item in default_listing[:2]], ['2', '10'])
        self.assertEqual(self.write(resource + 'move/', {'parent': folder}).status_code, 200)
        self.assertEqual(self.client.get(skills, {'parent': folder}).json()['items'][0]['index_number'], '10')
        self.assertEqual(self.write(skills + folder + '/', method='delete').status_code, 409)
        result = self.write(skills + 'batch-delete/', {'items': ['resource-ppt-master']})
        self.assertTrue(result.json()['items'][0]['ok'])
        self.assertEqual(self.write(skills + folder + '/', method='delete').status_code, 200)
        result = self.write('/api/admin/recycle/batch-restore/', {'items': [
            {'type': 'resource', 'id': 'ppt-master'}, {'type': 'folder', 'id': folder}]})
        self.assertTrue(all(row['ok'] for row in result.json()['items']))
        self.assertEqual(self.client.get(skills, {'parent': folder}).json()['items'][0]['resource'], 'ppt-master')

    def test_catalog_folder_size_includes_nested_attachments(self):
        from .release_assets import replace_release

        self.login()
        endpoint = '/api/catalog/skills/'
        parent = self.write(endpoint, {'name': '材料'}).json()['item']['id']
        child = self.write(endpoint, {'name': '示例', 'parent': parent}).json()['item']['id']
        self.assertEqual(self.write(endpoint + 'resource-ppt-master/move/', {'parent': child}).status_code, 200)
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            replace_release('ppt-master', SimpleUploadedFile('slides.zip', b'slide files'), '6.8.1', self.admin)
            folders = self.client.get(endpoint).json()['items']
            self.assertEqual(folders[0]['size'], 11)
            Resource.objects.filter(slug='ppt-master').update(audience='admin')
            reader = Client()
            reader.force_login(self.member)
            self.assertEqual(reader.get(endpoint).json()['items'][0]['size'], 0)

    def test_resource_visibility_and_password_apply_to_catalog_manifest_and_download_aliases(self):
        self.use_generated_page()
        row = Resource.objects.get(slug='ppt-master')
        welcome = WelcomeDownload.objects.filter(resource_slug=row.slug).first()
        welcome.download_url = 'https://example.com/test-resource.zip'
        welcome.save(update_fields=['download_url'])
        row.data['direct_download_url'] = 'https://example.com/test-resource.zip'
        row.save(update_fields=['data'])
        admin = Client()
        admin.force_login(self.admin)
        policy = f'/api/admin/download-policy/resource/{row.slug}/'
        settings = {'audience': 'selected', 'users': [self.member.username], 'password': 'test-resource-71'}
        self.assertEqual(admin.patch(policy, settings, content_type='application/json').status_code, 200)
        unlisted = Client()
        unlisted.force_login(User.objects.create_user('unlisted'))
        listed = Client()
        listed.force_login(self.member)
        direct = f'/downloads/resources/{row.slug}'
        alias = f'/downloads/welcome/{welcome.pk}'
        manifest = '/update/manifest.json'
        bootstrap = '/api/bootstrap/'
        for target in (direct, alias):
            self.assertEqual(unlisted.get(target).status_code, 404)
            self.assertEqual(listed.get(target).status_code, 423)
        self.assertNotIn('resource:ppt-master', unlisted.get(manifest).json()['files'])
        self.assertNotIn(row.slug, [item['id'] for item in unlisted.get(bootstrap).json()['public']['catalog']])
        self.assertNotIn(b'PPT Master', unlisted.get('/').content)
        self.assertNotIn(row.slug, [item.get('resource') for item in unlisted.get('/api/catalog/skills/').json()['items']])
        catalog = listed.get('/api/catalog/skills/').json()['items']
        entry = next(item for item in catalog if item.get('resource') == row.slug)
        self.assertEqual((entry['download_status'], entry['visibility_status']), ('direct', 'direct'))
        self.assertNotIn('users', entry)
        for downloads in (listed.get(bootstrap).json()['public']['welcome_downloads'],
                          admin.get('/api/admin/welcome-downloads/').json()['items']):
            entry = next(item for item in downloads if item['id'] == welcome.pk)
            self.assertEqual((entry['download_status'], entry['visibility_status']), ('inherited', 'inherited'))
        access = f'/api/download-access/welcome/{welcome.pk}/'
        self.assertEqual(listed.get(access).json(), {'locked': True})
        self.assertEqual(listed.post(access, {'password': 'test-resource-71'}, content_type='application/json').status_code, 200)
        self.assertEqual(listed.get(direct).status_code, 302)
        self.assertEqual(listed.get(alias).status_code, 302)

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
                'version': '1.0.0', 'index_number': 'A-01', 'description': '用于测试发布与审核。',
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

    def test_submission_metadata_is_required_only_for_exe_zip_and_md(self):
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        archive = io.BytesIO()
        with ZipFile(archive, 'w') as zipfile:
            zipfile.writestr('readme.txt', 'Test archive')
        executable = b'MZ' + bytes(58) + (64).to_bytes(4, 'little') + b'PE\x00\x00'
        cases = (('skills', 'md', 'skill.md', b'# Skill'), ('tools', 'exe', 'tool.exe', executable),
                 ('tools', 'zip', 'tool.zip', archive.getvalue()))
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            for category, kind, name, content in cases:
                with self.subTest(missing=name):
                    form = self.submission_form(category=category, file_type=kind, file=SimpleUploadedFile(name, content))
                    for key in ('version', 'index_number', 'description'):
                        form.pop(key)
                    response = self.client.post('/api/uploads/', form, HTTP_X_CSRFTOKEN=self.csrf)
                    self.assertEqual(response.status_code, 400, response.content)
            for category, kind, name, content in cases:
                with self.subTest(complete=name):
                    response = self.client.post('/api/uploads/', self.submission_form(
                        category=category, file_type=kind, file=SimpleUploadedFile(name, content)),
                        HTTP_X_CSRFTOKEN=self.csrf)
                    self.assertEqual(response.status_code, 201, response.content)
                    item = response.json()['item']
                    self.assertEqual((item['version'], item['description']), ('1.0.0', '用于测试发布与审核。'))
                    self.assertEqual(UploadSubmission.objects.get(pk=item['id']).target_index, 'A-01')
            form = self.submission_form(category='tools', file_type='py', file=SimpleUploadedFile('tool.py', b'print(1)'))
            for key in ('version', 'index_number', 'description'):
                form.pop(key)
            response = self.client.post('/api/uploads/', form, HTTP_X_CSRFTOKEN=self.csrf)
            self.assertEqual(response.status_code, 201, response.content)
            item = response.json()['item']
            self.assertEqual((item['version'], item['description']), ('', ''))
            self.assertEqual(UploadSubmission.objects.get(pk=item['id']).target_index, '')

    def test_submission_category_and_format_matrix(self):
        self.client.force_login(self.member)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        Category.objects.create(slug='custom', name='自定义分类')
        endpoint = '/api/uploads/'
        eligibility = {item['id']: item['file_types'] for item in self.client.get(endpoint).json()['categories']}
        self.assertEqual(set(eligibility), {'skills', 'tools', 'custom'})
        self.assertEqual(eligibility['skills'], ['md'])
        self.assertTrue({'exe', 'py', 'bat', 'zip'}.issubset(eligibility['tools']))
        self.assertEqual(eligibility['custom'], eligibility['tools'])
        archive = io.BytesIO()
        with ZipFile(archive, 'w') as zipfile:
            zipfile.writestr('readme.txt', 'Test archive')
        executable = b'MZ' + bytes(58) + (64).to_bytes(4, 'little') + b'PE\x00\x00'
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            for category, kind, name, content, expected in (
                ('addins', 'md', 'skill.md', b'# Skill', 400),
                ('custom', 'py', 'tool.py', b'print(1)', 201),
                ('custom', 'md', 'skill.md', b'# Skill', 400),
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
            self.assertEqual(UploadSubmission.objects.count(), 7)
            self.assertEqual(len(list((Path(folder) / 'submissions').iterdir())), 7)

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
        for category in categories:
            catalog_rules = self.client.get(f"/api/catalog/{category['id']}/").json()['upload_rules']
            self.assertEqual(catalog_rules['file_types'], category['file_types'])
        with TemporaryDirectory() as folder, override_settings(RUNTIME_ROOT=Path(folder)):
            cases = [('skills', '*', 'file-without-extension', 201), ('skills', '*', 'guide.pdf', 201),
                     ('tools', 'tar.gz', 'package.tar.gz', 201), ('tools', 'dat', 'tool.dat', 201),
                     ('tools', 'dat', 'package.tar.gz', 400), ('tools', '', 'tool.dat', 400),
                     ('tools', 'exe', 'tool.exe', 400), ('addins', '*', 'tool.dat', 400)]
            for group, kind, name, expected in cases:
                paths = ['/api/uploads/']
                if group != 'addins':
                    paths.append(f'/api/catalog/{group}/')
                for path in paths:
                    with self.subTest(path=path, selected_type=kind, filename=name):
                        form = self.submission_form(category=group, file_type=kind,
                                                    file=SimpleUploadedFile(name, b'binary\x00fixture'))
                        response = self.client.post(path, form, HTTP_X_CSRFTOKEN=self.csrf)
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
            downloads = root / 'AD-Temporary Space/build/preview/downloads'
            program.mkdir()
            downloads.mkdir(parents=True)
            relative_src = Path('AC-Original Code/src')
            (root / relative_src).mkdir(parents=True)
            for name in ('site_motion.js', 'site_gate.js', 'site_api.js', 'site_auth.js'):
                (root / relative_src / name).write_bytes((source / relative_src / name).read_bytes())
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
                self.assertEqual(set(guest_initial['public']), {'registration_enabled', 'email_verification_enabled', 'site'})
                self.assertEqual(guest_initial['public']['site'], {'brand_icon': 'axis'})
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
                audio_scene = next(scene for scene in page_data['background']['scenes'] if scene.get('audio_url'))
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

    def sign_in_mail_owner(self):
        owner = User.objects.create_superuser('mail_owner', 'owner@example.test', 'UnitTest-strong-123',
                                              email_verified=True)
        self.client.force_login(owner)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']

    def test_mail_settings_require_admin_and_csrf(self):
        url = '/api/admin/mail-settings/'
        self.assertEqual(self.client.get(url).status_code, 401)
        self.login('member_test')
        self.assertEqual(self.client.get(url).status_code, 403)
        self.assertEqual(self.write(url, self.mail_payload(), method='patch').status_code, 403)
        self.sign_in_mail_owner()
        self.assertEqual(self.client.patch(url, '{}', content_type='application/json').status_code, 403)

    def test_delegated_mail_permission_is_read_only(self):
        url = '/api/admin/mail-settings/'
        self.sign_in_mail_owner()
        self.assertEqual(self.write(url, self.mail_payload(), method='patch').status_code, 200)
        original = MailSettings.objects.values().get()
        self.admin.grants = ['mail']
        self.admin.save()
        self.client.force_login(self.admin)
        self.csrf = self.client.get('/api/auth/session/').json()['csrf_token']
        profile = self.client.get(url).json()['item']
        self.assertTrue(profile['configured'] and profile['has_auth_code'])
        self.assertNotIn('auth_code', profile)
        self.assertNotIn('auth_code_encrypted', profile)
        for changes in ({'smtp_host': 'new.example.test'}, {'auth_code': '', 'clear_auth_code': True}):
            denied = self.write(url, self.mail_payload(**changes), method='patch')
            self.assertEqual(denied.status_code, 403)
            self.assertIn('权限', denied.json()['message'])
        self.assertEqual(MailSettings.objects.values().get(), original)
        self.assertEqual(AuditEvent.objects.filter(action='mail.settings.update').count(), 1)
        self.admin.grants = ['site']
        self.admin.save()
        self.assertEqual(self.client.get(url).status_code, 403)
        self.assertEqual(self.write(url, self.mail_payload(), method='patch').status_code, 403)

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
        self.sign_in_mail_owner()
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
        self.assertEqual(response.json()['item']['from_name'], 'FinAxis')
        row = MailSettings.objects.get(key='main')
        self.assertNotIn('Isolated-mail-code-123', row.auth_code_encrypted)
        self.assertNotIn('Isolated-mail-code-123', response.content.decode())
        self.assertNotIn(row.auth_code_encrypted, response.content.decode())
        self.assertTrue(response.json()['item']['configured'])
        self.assertFalse(response.json()['email_verification_enabled'])
        self.assertFalse(self.client.get('/api/bootstrap/').json()['public']['email_verification_enabled'])
        self.assertEqual(AuditEvent.objects.filter(action='mail.settings.update').count(), 1)

    def test_mail_blank_keeps_code_and_changes_do_not_overwrite_site_settings(self):
        self.sign_in_mail_owner()
        self.write('/api/admin/mail-settings/', self.mail_payload(), method='patch')
        original = MailSettings.objects.get().auth_code_encrypted
        before = SiteSettings.objects.get(key='main').data
        result = self.write('/api/admin/mail-settings/', self.mail_payload(auth_code='', from_name='New sender'), method='patch')
        self.assertEqual(result.status_code, 200)
        self.assertEqual(MailSettings.objects.get().auth_code_encrypted, original)
        self.assertEqual(SiteSettings.objects.get(key='main').data, before)
        self.assertEqual(self.client.get('/api/admin/mail-settings/').json()['item']['from_name'], 'New sender')

    def test_mail_secret_replace_clear_and_identity_guard(self):
        self.sign_in_mail_owner()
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
        self.sign_in_mail_owner()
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
        self.sign_in_mail_owner()
        self.write('/api/admin/mail-settings/', self.mail_payload(), method='patch')
        self.write('/api/auth/logout/')
        public = self.client.get('/api/bootstrap/').content.decode()
        self.assertNotIn('sender@example.test', public)
        self.assertNotIn('Isolated-mail-code-123', public)
        self.assertNotIn('smtp.example.test', public)
        self.assertNotIn('auth_code_encrypted', public)

    def test_mail_starttls_and_unreadable_secret_fail_closed(self):
        self.sign_in_mail_owner()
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

    def test_gate_footer_and_authenticated_controls(self):
        self.use_generated_page()
        gate = self.client.get('/').content.decode()
        self.assertIn('class="site-registration" href="https://beian.miit.gov.cn/"', gate)
        self.assertIn('@keyframes auth-wave', gate)
        self.assertIn('/api/auth/verify-email-code/', gate)
        self.assertNotIn('<nav class="footer-links"', gate)
        self.assertNotIn('function editAvatar(', gate)
        self.client.force_login(self.member)
        for url in ('/', '/?cabin_inline=1'):
            page = self.client.get(url).content.decode()
            self.assertIn('<nav class="footer-links"', page)
            self.assertIn('data-route="#welcome/updates"', page)
            self.assertIn('id="footer-top"', page)

    def test_new_password_rules_and_legacy_login(self):
        from django.contrib.auth.password_validation import validate_password
        from django.core.exceptions import ValidationError
        for password in ('中文密码测试12', 'abc12345', 'abc!中文测试', '123456!', 'x'*63 + '1!'):
            with self.subTest(password=password), self.assertRaises(ValidationError):
                validate_password(password)
        for password in ('六个汉字测试1。', '1234567_', '😀'*62 + '１!'):
            validate_password(password)
        result = self.write('/api/auth/register/', self.registration_payload(
            self.challenge('register'), password='abc12345', confirm='abc12345'))
        self.assertIn('password', result.json()['errors'])
        User.objects.create_user('legacy', password='onlytext')
        result = self.write('/api/auth/login/', dict(username='legacy', password='onlytext',
                            captcha='AAAA', captcha_id=self.challenge()))
        self.assertEqual(result.status_code, 200)

    def preview_code(self, purpose='register', email='verify@example.test', code='000042'):
        return self.write('/api/auth/verify-email-code/', dict(purpose=purpose, email=email, code=code))

    def test_code_preview_bound_and_only_redeemed_on_submit(self):
        self.assertEqual(self.client.post('/api/auth/verify-email-code/', '{}', content_type='application/json').status_code, 403)
        _, nonce = self.send_test_email_code()
        self.assertEqual(self.preview_code('invalid').status_code, 400)
        self.assertEqual(self.preview_code(code='１２３４５６').status_code, 400)
        self.assertFalse(self.preview_code('reset').json()['verified'])
        self.assertFalse(self.preview_code(email='other@example.test').json()['verified'])
        self.assertEqual(self.preview_code('profile').status_code, 403)
        self.assertEqual(self.preview_code('activate').status_code, 403)
        for _ in range(2):
            result = self.preview_code().json()
            self.assertTrue(result['verified'])
            self.assertTrue(0 < result['expires_in'] <= 600)
        row = EmailVerification.objects.get()
        self.assertFalse(row.consumed)
        self.assertEqual(row.attempts, 0)
        self.assertEqual(self.write('/api/auth/register/', self.registration_payload(nonce)).status_code, 201)
        self.assertFalse(self.preview_code().json()['verified'])
        self.assertTrue(EmailVerification.objects.get().consumed)

    def test_preview_and_submit_share_five_errors_and_expiry(self):
        _, nonce = self.send_test_email_code()
        self.assertEqual(self.preview_code(code='111111').json()['remaining'], 4)
        self.assertEqual(self.write('/api/auth/register/', self.registration_payload(nonce, email_code='111111')).status_code, 400)
        for left in (2, 1, 0):
            self.assertEqual(self.preview_code(code='111111').json()['remaining'], left)
        self.assertTrue(EmailVerification.objects.get().consumed)
        self.assertFalse(self.preview_code().json()['verified'])
        Throttle.objects.update(expires_at=timezone.now()-timedelta(seconds=1))
        _, nonce = self.send_test_email_code(number=43)
        self.assertFalse(self.preview_code().json()['verified'])
        self.assertTrue(self.preview_code(code='000043').json()['verified'])
        EmailVerification.objects.update(expires_at=timezone.now())
        self.assertFalse(self.preview_code(code='000043').json()['verified'])
        self.assertEqual(self.write('/api/auth/register/', self.registration_payload(nonce, email_code='000043')).status_code, 400)

    def test_preview_reset_masks_unknown_address_and_never_uses_registration(self):
        known = 'known@example.test'
        User.objects.create_user('known', email=known, email_verified=True)
        results = []
        for email in (known, 'missing@example.test'):
            self.assertEqual(self.send_test_reset_code(email).status_code, 200)
            if email == known:
                self.assertTrue(self.preview_code('reset', email).json()['verified'])
            else:
                self.assertEqual(self.write('/api/auth/reset-password/', self.reset_payload(email)).status_code, 400)
                # A formal rejection must use up the same attempt as a preview.
            if email == known:
                self.preview_code('reset', email, '000041')
            results.append([self.preview_code('reset', email, '000041').json() for _ in range(5)])
        self.assertEqual(results[0], results[1])
        self.assertEqual([row['remaining'] for row in results[0]], [3, 2, 1, 0, 0])

    def test_verified_registration_sends_real_message_to_test_backend(self):
        from django.core import mail
        response, nonce = self.send_test_email_code()
        self.assertEqual(response.status_code, 200)
        self.assertNotIn('000042', response.content.decode())
        self.assertEqual(mail.outbox[-1].to, ['verify@example.test'])
        self.assertEqual(mail.outbox[-1].subject, 'FinAxis 注册验证码')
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
        self.assertEqual(mail.outbox[-1].subject, 'FinAxis 密码重置验证码')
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
