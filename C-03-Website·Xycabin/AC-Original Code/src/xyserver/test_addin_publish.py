"""Exercise the standalone client wire format against isolated Django records and keys."""
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat
from django.core.cache import cache
from django.core.management import call_command
from django.test import Client, TestCase, override_settings

from tools import publish_addins as cli
from . import addin_publish, release_assets
from .addin_protocol import BASE, digest, fingerprint, signed_request
from .models import AuditEvent, User


class AddinPublishTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=StringIO())
        cls.owner = User.objects.create_superuser('test-owner', password='local!2026')

    def setUp(self):
        self.client = Client(enforce_csrf_checks=True)
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.enterContext(override_settings(RUNTIME_ROOT=self.root))
        self.key = Ed25519PrivateKey.generate()
        public = self.key.public_key().public_bytes(Encoding.OpenSSH, PublicFormat.OpenSSH)
        self.enterContext(patch.object(addin_publish, 'DEVICES', (public,)))
        cache.clear()
        self.addCleanup(cache.clear)

    def send(self, packet, expected=200):
        method, path, headers, body = packet
        with self.captureOnCommitCallbacks(execute=True):
            result = self.client.generic(method, path, body, headers=headers, secure=True)
        self.assertEqual(result.status_code, expected, result.content[:300])
        return result.json()

    def packet(self, version='2.0.1', mode='create', notes='1. 说明。', binary=b'MZdata', slug='word'):
        return signed_request(self.key, slug, version, mode, notes, binary)

    def test_no_session_fallback_or_replay(self):
        self.client.force_login(self.owner)
        self.assertEqual(self.client.get(BASE, secure=True).status_code, 403)
        self.send(signed_request(Ed25519PrivateKey.generate()), 403)
        status = signed_request(self.key)
        self.assertEqual(set(self.send(status)['releases']), {'word', 'excel'})
        self.send(status, 403)
        self.send(self.packet(slug='ppt-master'), 404)
        with patch('xyserver.addin_protocol.time.time', return_value=1):
            expired = self.packet()
        self.send(expired, 403)
        method, path, headers, body = self.packet()
        self.send((method, BASE + 'excel/', headers, body), 403)
        self.send((method, path, headers, body[:-1] + b'X'), 400)
        self.send((method, path, headers, body), 403)
        method, path, headers, body = self.packet()
        self.send((method, path, headers, b'2' + body[1:]), 400)
        self.send(self.packet(binary=b'not-an-installer'), 400)
        self.assertFalse(release_assets.registry())
        self.assertFalse(list(self.root.iterdir()))

    def test_failed_request_limit(self):
        for _ in range(12):
            self.assertEqual(self.client.get(BASE, secure=True).status_code, 403)
        self.assertEqual(self.client.get(BASE, secure=True).status_code, 429)

    def test_matching_only_and_owner_required(self):
        self.send(self.packet(mode='replace'), 400)
        self.send(self.packet(mode='notes-only', binary=b''), 400)
        self.send(self.packet(mode='notes-only'), 400)
        self.send(self.packet(version='01.2.0'), 400)
        User.objects.create_superuser('other')
        self.send(self.packet(), 400)
        self.assertFalse(release_assets.registry())

    def test_rotation_idempotence_notes_replacement_manifest_and_audit(self):
        for i in range(1, 5):
            version = f'2.0.{i}'
            result = self.send(self.packet(version, binary=b'MZ' + version.encode()))
            self.assertEqual(result['result'], 'create')
        items = result['releases']['word']
        self.assertEqual([r['version'] for r in items], ['2.0.4', '2.0.3', '2.0.2'])
        self.assertEqual(len(list(self.root.rglob('*.exe'))), 3)
        self.assertEqual(self.send(self.packet('2.0.4'))['result'], 'skipped')
        self.send(self.packet('1.9.9'), 400)
        notes = '1. 修改。\n2. 测试。'
        updated = self.send(self.packet('2.0.4', 'notes-only', notes, b''))['releases']['word'][0]
        self.assertEqual(updated, dict(items[0], notes=notes))
        updated = self.send(self.packet('2.0.4', 'replace', notes))['releases']['word'][0]
        self.assertEqual(updated['sha256'], digest(b'MZdata'))
        entry = release_assets.registry()['word']
        self.assertEqual(entry['uploader_id'], self.owner.pk)
        self.assertEqual(release_assets.release_file('word', entry).read_bytes(), b'MZdata')
        self.assertEqual(self.client.get('/updates/word.json').json()['notes'], notes)
        product = self.client.get('/update/manifest.json').json()['products']['word']
        self.assertEqual(product['version'], '2.0.4.0')
        self.assertEqual(product['notes'], notes)
        self.assertTrue(product['published_at'].endswith('+08:00'))
        self.assertTrue(AuditEvent.objects.filter(actor=self.owner, action='release.automation.replace',
                         target='word/2.0.4/' + fingerprint(self.key.public_key())).exists())

    def test_cli_validates_before_publishing_and_skips_duplicates(self):
        def local(slug):
            return dict(slug=slug, version='2.1.2', notes='1. 更新。', binary=b'MZ' + slug.encode())

        def remote(key, **kwargs):
            return self.send(signed_request(key, **kwargs))

        with patch.object(cli, 'signing_key', return_value=self.key), patch.object(cli, 'request', side_effect=remote) as http, \
                patch.object(cli, 'local_release', side_effect=local), patch('sys.stdout', new=StringIO()):
            cli.publish(cli.SLUGS, 'create', True)
            self.assertEqual(http.call_count, 1)
            cli.publish(cli.SLUGS, 'create', False)
            self.assertEqual(http.call_count, 4)
            cli.publish(cli.SLUGS, 'create', False)
            self.assertEqual(http.call_count, 5)
            cli.publish(['excel'], 'notes-only', False)
            self.assertEqual(http.call_args.kwargs['binary'], b'')

    def test_reject_unverified_installer_or_summary(self):
        notes = '1. 新增；2. 修订。'
        self.assertEqual(cli.release_notes(notes), '1. 新增。\n2. 修订。')
        self.assertEqual(cli.release_notes('1. 第一条。 2. 优化体验 3. 后续说明'), '1. 第一条。\n2. 优化体验\n3. 后续说明')
        chapter = f'| 1.2.3 | {notes} |\n**第 1 轮 · 交付 1.2.3**\n退出码 0。a.exe 为 2 字节，SHA-256 为 ' + digest(b'MZ')
        cli.check_delivery(chapter, 'a.exe', '1.2.3', notes, b'MZ')
        for invalid in (chapter.replace('1.2.3', '1.0.0'), chapter.replace('新增', '删除'),
                        chapter.replace('退出码 0', '退出码 1'), chapter.replace('2 字节', '3 字节'),
                        chapter.replace(digest(b'MZ'), '0' * 64)):
            with self.assertRaises(ValueError):
                cli.check_delivery(invalid, 'a.exe', '1.2.3', notes, b'MZ')
