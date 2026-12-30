"""Integration checks use an isolated runtime, database and backup directory."""
from contextlib import closing
import io
import json
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from django.contrib.auth.hashers import check_password, make_password
from django.core.exceptions import ValidationError
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, TestCase, override_settings
from django.utils import timezone as clock

from . import invoice_ocr, mail_settings, music_library, project_graph, services as s
from .models import (AuditEvent, Category, FolderInvoicePolicy, FolderRule, LearningItem,
                     MailSettings, ProjectMap, Resource, SiteSettings, User, WelcomeDownload)


class BackupTests(TestCase):
    base = '/api/admin/config-backups/'

    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.root = User.objects.create_user('root', is_staff=True, is_superuser=True)
        cls.staff = User.objects.create_user('staff', is_staff=True, grants=['site', 'mail', 'users'])
        cls.member = User.objects.create_user('member')

    def setUp(self):
        self.runtime = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.enterContext(override_settings(RUNTIME_ROOT=self.runtime))
        self.enterContext(patch.dict(os.environ, XYCABIN_CONFIG_BACKUP_DIR=''))
        self.client.force_login(self.root)

    def post(self, suffix='', **data):
        return self.client.post(self.base + suffix, data, content_type='application/json')

    def backup(self):
        response = self.post(note='测试')
        self.assertEqual(response.status_code, 201, response.content)
        return dict(category='manual', filename=response.json()['filename'])

    def restore(self, source, *modules):
        return self.post('restore/', **source, confirm='恢复配置', modules=list(modules) or list(s.CONFIG_MODULES))

    def test_brand_icon_backup_and_older_site_snapshots(self):
        s._save_setting('main', {'brand_icon': 'ribbon', 'site_title': '我的站点'})
        source = self.backup()
        s._save_setting('main', {'brand_icon': 'axis', 'session_hours': 8})
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(s.system_settings()['brand_icon'], 'ribbon')
        self.assertEqual(s.system_settings()['session_hours'], 8)
        captured = s._capture_config()
        captured['site']['brand_icon'] = 'unknown'
        with self.assertRaises(ValidationError):
            s._validate_config(captured)
        del captured['site']['brand_icon']
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(s._make_snapshot(captured)))
        s._save_setting('main', {'brand_icon': 'prism'})
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(s.system_settings()['site_title'], '我的站点')
        self.assertEqual(s.system_settings()['brand_icon'], 'prism')

    def test_site_backup_restores_shortcuts_without_private_projects(self):
        field = s.PROJECT_SHORTCUTS_KEY
        custom = {'child': 'Insert', 'parallel': 'Alt+P', 'join': 'Ctrl+Shift+J'}
        self.assertEqual(s._capture_config()['site'][field], project_graph.DEFAULT_SHORTCUTS)
        s._save_setting(field, custom)
        s._save_setting('main', {'session_hours': 8})
        project = ProjectMap.objects.create(owner=self.member, title='private-title',
            graph={'nodes': [{'prompt': 'private-instructions', 'files': [{'text': 'private-file'}]}]},
            progress={'nodes': {'n1': {'text': 'private-result'}}})
        source = self.backup()
        raw = (s.config_backup_root() / 'manual' / source['filename']).read_bytes()
        self.assertNotIn(b'private-', raw)
        self.assertNotIn(str(project.pk).encode(), raw)
        doc = s._parse_snapshot(raw)
        self.assertEqual(doc['schema_version'], 1)
        self.assertEqual(s._redacted(doc)['modules']['site'][field], project_graph.shortcuts(custom))
        s._save_setting(field, project_graph.DEFAULT_SHORTCUTS)
        preview = self.post('preview/', **source).json()['modules']
        self.assertEqual([(m['key'], m['fields']) for m in preview if m['changed']], [('site', [field])])
        self.assertEqual(self.restore(source, 'login').status_code, 200)
        self.assertEqual(SiteSettings.objects.get(key=field).data, project_graph.DEFAULT_SHORTCUTS)
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(SiteSettings.objects.get(key=field).data, project_graph.shortcuts(custom))
        self.assertNotIn(field, SiteSettings.objects.get(key='main').data)
        self.assertEqual(self.restore(dict(category='pre-restore', filename='pre-restore-latest.json'),
                                      'site').status_code, 200)
        self.assertEqual(SiteSettings.objects.get(key=field).data, project_graph.DEFAULT_SHORTCUTS)
        self.assertEqual(ProjectMap.objects.get(pk=project.pk).progress, project.progress)

    def test_legacy_site_backup_retains_shortcuts_and_rejects_invalid_values(self):
        field = s.PROJECT_SHORTCUTS_KEY
        source = self.backup()
        captured = s._capture_config()
        del captured['site'][field]
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(s._make_snapshot(captured)))
        custom = {'child': 'Insert', 'parallel': 'Alt+P', 'join': 'Ctrl+Shift+J'}
        s._save_setting(field, custom)
        s._save_setting('main', {'site_title': '更新后'})
        preview = self.post('preview/', **source).json()['modules']
        self.assertEqual(next(m for m in preview if m['key'] == 'site')['fields'], ['site_title'])
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(SiteSettings.objects.get(key=field).data, custom)
        self.assertNotEqual(s.system_settings()['site_title'], '更新后')
        for invalid in (None, {}, ['Tab'], {**custom, 'child': 'Ctrl+W'},
                        {**custom, 'join': 'Insert'}, {**custom, 'unknown': 'Tab'}):
            captured['site'][field] = invalid
            path.write_bytes(s._encoded(s._make_snapshot(captured)))
            self.assertEqual(self.post('preview/', **source).status_code, 400)
            self.assertEqual(self.restore(source, 'site').status_code, 400)
            self.assertEqual(SiteSettings.objects.get(key=field).data, custom)
        s._save_setting(field, {})
        self.assertEqual(self.post(note='无效配置').status_code, 400)

    def test_project_attachment_size_restore_and_legacy_snapshot(self):
        field = s.PROJECT_LIMIT_KEY
        self.assertEqual(s._capture_config()['site'][field], 5)
        s._save_setting(field, 15)
        source = self.backup()
        s._save_setting(field, 6)
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(s._capture_config()['site'][field], 15)
        captured = s._capture_config()
        captured['site'][field] = 21
        with self.assertRaises(ValidationError):
            s._validate_config(captured)
        del captured['site'][field]
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(s._make_snapshot(captured)))
        s._save_setting(field, 9)
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(s._capture_config()['site'][field], 9)

    def test_project_model_restore_and_three_shortcut_snapshot(self):
        field = s.PROJECT_MODELS_KEY
        custom = {**project_graph.PRESETS, 'glm': ['model-from-backup']}
        s._save_setting(field, custom)
        source = self.backup()
        s._save_setting(field, project_graph.PRESETS)
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertEqual(s._capture_config()['site'][field], custom)
        captured = s._capture_config()
        del captured['site'][field]
        legacy = {'child': 'Insert', 'parallel': 'Ctrl+0', 'join': 'Ctrl+Shift+Z'}
        captured['site'][s.PROJECT_SHORTCUTS_KEY] = legacy
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(s._make_snapshot(captured)))
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        restored = s._capture_config()['site']
        self.assertEqual(restored[field], project_graph.PRESETS)
        keys = restored[s.PROJECT_SHORTCUTS_KEY]
        self.assertEqual(len(keys), 11)
        self.assertEqual(keys['parallel'], ['Ctrl+0', ''])
        self.assertEqual(keys['delete'], ['Delete', 'Backspace'])
        self.assertNotIn(field, s.system_settings())

    def test_attachment_limit_backup_excludes_file_indexes(self):
        s._save_setting('submission_formats', {'skills': None, 'tools': ['zip'], 'attachment_max_mb': 37})
        s._save_setting('fidx:' + 'a'*24, {'target': 'file:private', 'items': []})
        source = self.backup()
        captured = s._capture_config()
        self.assertEqual(captured['formats']['attachment_max_mb'], 37)
        self.assertNotIn('file:private', json.dumps(captured))
        s._save_setting('submission_formats', {'skills': None, 'tools': ['zip'], 'attachment_max_mb': 0})
        self.assertEqual(self.restore(source, 'formats').status_code, 200)
        self.assertEqual(s._capture_config()['formats']['attachment_max_mb'], 37)
        self.assertTrue(SiteSettings.objects.filter(key='fidx:' + 'a'*24).exists())
        del captured['formats']['attachment_max_mb']
        s._validate_config(captured)
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(s._make_snapshot(captured)))
        s._save_setting('submission_formats', {'skills': None, 'tools': None, 'attachment_max_mb': 12})
        self.assertEqual(self.restore(source, 'formats').status_code, 200)
        self.assertEqual(s._capture_config()['formats'], {'skills': None, 'tools': ['zip'], 'attachment_max_mb': 12})

    def test_admin_only(self):
        for user, expected in [(None, 401), (self.member, 403), (self.staff, 403)]:
            client = Client()
            if user:
                client.force_login(user)
            for method, url in [('get', ''), ('post', ''), ('post', 'preview/'), ('post', 'restore/'),
                                ('delete', 'manual/a.json/'), ('get', 'manual/a.json/download/?mode=full')]:
                self.assertEqual(getattr(client, method)(self.base + url).status_code, expected)
        self.assertFalse(s.config_backup_root().exists())

    def test_avatar_batch_and_trash(self):
        rev = 'a' * 32
        pk = self.member.pk
        (self.runtime / 'avatars').mkdir()
        (self.runtime / 'avatars' / f'{pk}-{rev}.png').write_bytes(b'image')
        s._save_setting(s.avatar_key(pk), {'revision': rev})
        path = '/api/admin/users/'
        rows = self.client.get(path).json()['items']
        public = next(u['avatar'] for u in rows if u['id'] == pk)
        self.assertEqual(public, f'/media/avatars/{pk}/{rev}')
        with closing(self.client.get(public)) as response:
            self.assertEqual(response.status_code, 200)
        User.objects.filter(pk=pk).update(removed_at=clock.now(), is_active=False)
        private = self.client.get(path + '?trash=1').json()['items'][0]['avatar']
        self.assertEqual(private, f'/api/avatars/{pk}/{rev}')
        self.assertEqual(self.client.get(public).status_code, 404)
        self.assertEqual(Client().get(private).status_code, 404)
        self.client.force_login(self.staff)
        self.assertEqual(self.client.get(private).status_code, 404)
        User.objects.filter(pk=self.staff.pk).update(grants=['users', 'restore'])
        with closing(self.client.get(private)) as response:
            self.assertEqual(response.status_code, 200)
            self.assertIn('no-store', response['Cache-Control'])

    def test_retention_across_months_and_utc_midnight(self):
        start = datetime(2026, 1, 31, 16, 5, tzinfo=timezone.utc)
        days = []
        folder = s.config_backup_root() / 'auto'
        for i in range(93):
            now = start + timedelta(days=i)
            day = (now + timedelta(hours=8)).date()
            days.append(day)
            name = s.run_scheduled_config_backup(now)
            self.assertTrue(name.startswith(day.strftime('auto-%Y%m%d-0005')))
            expected = days[-7:] + [x for x in days[:-7] if x.day in (1, 15)][-2:]
            self.assertEqual(sorted(p.name[5:13] for p in folder.iterdir()), sorted(d.strftime('%Y%m%d') for d in expected))
        original = (folder / name).read_bytes()
        s._save_setting('main', {'site_title': '误改'})
        self.assertEqual(name, s.run_scheduled_config_backup(now + timedelta(hours=21)))
        self.assertEqual(original, (folder / name).read_bytes())
        self.backup()
        self.backup()
        self.assertEqual(len(list(folder.iterdir())), 9)

    @override_settings(PRODUCTION=True)
    def test_no_production_fallback(self):
        with patch.dict(os.environ, XYCABIN_CONFIG_BACKUP_DIR=str(self.runtime / 'missing')):
            self.assertEqual(s.list_config_backups()['status'], 'unconfigured')
            with self.assertRaises(ValidationError):
                s.run_scheduled_config_backup()
        self.assertFalse(any(self.runtime.iterdir()))

    def test_delete_and_paths(self):
        source = self.backup()
        name = source['filename']
        self.assertEqual(self.post(note='a' * 121).status_code, 400)
        self.assertEqual(self.post('preview/', category='manual', filename='../' + name).status_code, 400)
        for key in ('auto/' + s.run_scheduled_config_backup(), 'pre-restore/pre-restore-latest.json'):
            self.assertEqual(self.client.delete(self.base + key + '/').status_code, 400)
        self.assertEqual(self.client.delete(self.base + 'manual/' + name + '/').status_code, 200)
        self.assertFalse(self.client.get(self.base).json()['manual'])

    def test_reject_untrusted_uploads_and_invalid_types(self):
        doc = s._make_snapshot(s._capture_config())
        bad = json.loads(s._encoded(doc))
        bad['modules']['login']['session_hours'] = True
        bad.pop('signature')
        bad.pop('sha256')
        for raw in (b'\xff', b'null', b'x' * (2 * 1024 * 1024 + 1), s._encoded(s._seal(bad)),
                    s._encoded(dict(doc, signature='x')), s._encoded(dict(doc, schema_version=2))):
            response = self.client.post(self.base + 'preview/', {'file': SimpleUploadedFile('input.json', raw)})
            self.assertEqual(response.status_code, 400, response.content)

    def test_restore_rechecks_and_protects_before_writes(self):
        source = self.backup()
        s._save_setting('main', {'site_title': '当前标题', 'session_hours': 18})
        preview = self.post('preview/', **source).json()
        self.assertEqual(len(preview['modules']), 13)
        self.assertEqual({m['key'] for m in preview['modules'] if m['changed']}, {'site', 'login'})
        for extra in [dict(confirm=' 恢复配置'), dict(confirm='恢复配置', preview_token='stale')]:
            self.assertEqual(self.post('restore/', **source, modules=['site'], **extra).status_code, 400)
        with patch.object(s, '_write_snapshot', side_effect=OSError('full')):
            self.assertEqual(self.restore(source, 'site').status_code, 400)
        self.assertEqual(s.system_settings()['site_title'], '当前标题')
        self.assertEqual(self.restore(source, 'site').status_code, 200)
        self.assertNotEqual(s.system_settings()['site_title'], '当前标题')
        self.assertEqual(s.system_settings()['session_hours'], 18)
        emergency = dict(category='pre-restore', filename='pre-restore-latest.json')
        self.assertEqual(self.restore(emergency).status_code, 200)
        self.assertEqual(s.system_settings()['site_title'], '当前标题')
        self.assertEqual(len(self.client.get(self.base).json()['pre_restore']), 1)
        self.assertEqual(AuditEvent.objects.filter(action='config_backup.restore').count(), 2)

    def test_rollback_on_write_failure(self):
        source = self.backup()
        s._save_setting('main', {'site_title': '不能丢失'})
        s._save_setting('account_retention', {'days': 50})
        path = s.config_backup_root() / 'pre-restore' / 'pre-restore-latest.json'
        previous = s._encoded(s._make_snapshot(s._capture_config(), note='不要覆盖'))
        path.write_bytes(previous)
        with patch.object(s, '_save_setting', side_effect=ValidationError('test')):
            self.assertEqual(self.restore(source).status_code, 400)
        self.assertEqual(path.read_bytes(), previous)
        self.assertEqual(s.system_settings()['site_title'], '不能丢失')
        self.assertFalse(AuditEvent.objects.filter(action='config_backup.restore').exists())

    def test_export_import_credentials_and_exclusions(self):
        item = WelcomeDownload.objects.create(name='欢迎')
        resource = Resource.objects.get(slug='word')
        folder = LearningItem.objects.create(name='目录', name_key='目录', kind='folder')
        LearningItem.objects.create(name='excluded-file', name_key='file', kind='file')
        for k in ('avatar:2', 'daybook:2', 'release_attachments'):
            s._save_setting(k, {'ignored': 'excluded-private'})

        def change(value):
            mail_settings.save_profile(dict(smtp_host='mail.example.org', smtp_port=465, smtp_security='ssl',
                                            from_email='me@example.org', auth_code=value), self.root)
            invoice_ocr.save_baidu_config(dict(ak=value, sk=value, separate_verify=True, verify_ak=value, verify_sk=value))
            hashed = make_password(value)
            for obj in (item, resource, folder):
                obj.download_password = hashed
                obj.save()
        change('original')
        source = self.backup()
        url = self.base + 'manual/' + source['filename'] + '/download/'
        full = self.client.get(url + '?mode=full').content
        redacted = self.client.get(url).content
        self.assertNotIn(b'excluded-', full)
        self.assertNotIn(b'original', full)
        self.assertNotIn(b'encrypted', redacted)
        self.assertNotIn(b'download_password', redacted)
        self.assertNotIn(b'ak_hint', redacted)
        self.assertTrue(AuditEvent.objects.filter(action='config_backup.download_full').exists())
        change('current')
        for raw, expected in ((redacted, 'current'), (full, 'original')):
            data = {'file': SimpleUploadedFile('backup.json', raw), 'modules': list(s.CONFIG_MODULES), 'confirm': '恢复配置'}
            response = self.client.post(self.base + 'restore/', data)
            self.assertEqual(response.status_code, 200, response.content)
            self.assertEqual(mail_settings.cipher().decrypt(MailSettings.objects.get().auth_code_encrypted.encode()).decode(), expected)
            for service in ('verify', 'ocr'):
                self.assertEqual(invoice_ocr.resolve_credentials(service), (expected, expected))
            for obj in (item, resource, folder):
                obj.refresh_from_db()
                self.assertTrue(check_password(expected, obj.download_password))

    def test_missing_references_and_new_rows(self):
        folder = LearningItem.objects.create(name='移除', name_key='移除', kind='folder')
        FolderInvoicePolicy.objects.create(folder=folder, options={'daily': 8})
        res = Resource.objects.get(slug='word')
        res.library_folder = folder
        res.save()
        res.permitted_users.add(self.member)
        missing = dict(id='track', enabled=True, name='遗失', position=1, builtin=False,
                       file_key='a'*32, description='')
        s._save_setting(music_library.KEY, {'tracks': {'track': missing}})
        source = self.backup()
        folder.delete()
        User.objects.filter(pk=self.member.pk).update(removed_at=clock.now())
        cat = Category.objects.create(slug='new', name='新增')
        new = Resource.objects.create(slug='new-item', category=cat, data={'name': '新增'})
        rule = FolderRule.objects.create(name='新增规则', fields=[])
        s._save_setting(music_library.KEY, {'tracks': {'new': dict(missing, id='new', file_key='b'*32)}})
        result = self.restore(source)
        self.assertEqual(result.status_code, 200, result.content)
        self.assertEqual(len(result.json()['skipped']), 5)
        res.refresh_from_db()
        self.assertIsNone(res.library_folder)
        self.assertFalse(res.permitted_users.exists())
        self.assertEqual(Resource.objects.get(pk=new.pk).category, cat)
        self.assertTrue(FolderRule.objects.filter(pk=rule.pk).exists())
        self.assertEqual(list(SiteSettings.objects.get(key=music_library.KEY).data['tracks']), ['new'])

    def test_redacted_mail_must_not_forward_a_retained_password(self):
        payload = dict(smtp_host='mail.example.org', smtp_port=465, smtp_security='ssl',
                       from_email='me@example.org', auth_code='before')
        mail_settings.save_profile(payload, self.root)
        source = self.backup()
        raw = s.download_config_backup(self.root, 'manual', source['filename'], 'redacted')
        mail_settings.save_profile(dict(payload, smtp_host='new.example.org', auth_code='new'), self.root)
        response = self.client.post(self.base + 'restore/', dict(file=SimpleUploadedFile('input.json', raw),
                                                                 modules=['mail'], confirm='恢复配置'))
        self.assertTrue(response.json()['skipped'])
        self.assertEqual(MailSettings.objects.get().smtp_host, 'new.example.org')

    def test_stale_preview_and_corrupted_snapshot(self):
        source = self.backup()
        token = self.post('preview/', **source).json()['preview_token']
        s._save_setting('main', {'site_title': '他人刚保存的值'})
        self.assertEqual(self.restore(dict(source, preview_token=token), 'site').status_code, 400)
        self.assertEqual(s.system_settings()['site_title'], '他人刚保存的值')
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(b'{}')
        self.assertTrue(self.client.get(self.base).json()['manual'][0]['invalid'])
        self.assertEqual(self.restore(source).status_code, 400)

    def test_legacy_catalog_verified_before_normalization(self):
        cat = Category.objects.create(slug='legacy', name='旧分类', show_in_nav=True)
        source = self.backup()
        modules = s._capture_config()
        catalog = modules['catalog']
        self.assertEqual(set(catalog), {'categories', 'resources'})
        catalog['groups'] = {'1': dict(category_id=cat.pk, name='历史', position=1)}
        catalog['resource_groups'] = []
        for row in catalog['categories'].values():
            del row['show_in_nav']
        for row in catalog['resources'].values():
            self.assertNotIn('group_id', row)
            row['group_id'] = 1
        doc = s._make_snapshot(modules)
        path = s.config_backup_root() / 'manual' / source['filename']
        path.write_bytes(s._encoded(doc))
        self.assertEqual(self.restore(source, 'catalog').status_code, 200)
        cat.refresh_from_db()
        self.assertFalse(cat.show_in_nav)
        normalized = s.download_config_backup(self.root, 'manual', source['filename'], 'full')
        self.assertNotIn('groups', s._parse_snapshot(normalized)['modules']['catalog'])
        catalog['groups'].clear()
        path.write_bytes(s._encoded(doc))
        self.assertEqual(self.restore(source, 'catalog').status_code, 400)

    def test_round_trip_all_modules(self):
        rule = FolderRule.objects.create(name='原规则', fields=[dict(label='日期', required=True)])
        folder = LearningItem.objects.create(name='目录', name_key='目录', kind='folder', folder_rule=rule, rule_mode='custom')
        FolderInvoicePolicy.objects.create(folder=folder, options={'manual': False}, grants={'publication': 'manual'})
        cat = Category.objects.create(slug='custom-nav', name='展示', show_in_nav=True)
        resource = Resource.objects.create(slug='link', category=cat, data={'name': '链接'})
        welcome = WelcomeDownload.objects.create(resource_slug=resource.slug)
        welcome.permitted_users.add(self.member)
        music_library.save_audio_defaults(dict(background_volume=62, effects_volume=53), self.root)
        before = s._capture_config()
        source = self.backup()
        for k, values in [('main', dict(site_title='改名', session_hours=50)), ('submission_formats', dict(skills=None, tools=None)),
                          ('navigation_pane', dict(hidden=['learning'])), ('web_directory', dict(groups=[], revision=4)),
                          ('resource_recycle', dict(days=20)), ('grant_templates', dict(test=['site']))]:
            s._save_setting(k, values)
        mail_settings.save_profile(dict(smtp_host='mail.example.org', smtp_port=465, smtp_security='ssl',
                                        from_email='me@example.org'), self.root)
        music_library.save_audio_defaults(dict(background_volume=10, effects_volume=10), self.root)
        welcome.delete()
        Category.objects.filter(pk=cat.pk).update(caption='改名', show_in_nav=False)
        Resource.objects.filter(pk=resource.pk).update(visible=False)
        FolderInvoicePolicy.objects.update(options={})
        folder.rule_mode = 'none'
        folder.save()
        rule.delete()
        self.assertTrue(all(x['changed'] for x in self.post('preview/', **source).json()['modules']))
        result = self.restore(source)
        self.assertEqual(result.status_code, 200, result.content)
        self.assertEqual(s._capture_config(), before)

