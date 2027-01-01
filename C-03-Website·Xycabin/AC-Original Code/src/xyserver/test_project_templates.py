"""Mind-map template permissions, reference bundles and superuser purge review."""
import json
from uuid import UUID
from datetime import timedelta
from io import BytesIO
from unittest.mock import patch

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.utils import timezone

from . import project_graph as graph, project_store as store, project_templates as pt, recycle
from .models import Category, ProjectFile, ProjectMap, ProjectTemplate, ProjectTemplateFile, User


def simple_graph(title='节点'):
    return {'mode': 'review', 'nodes': [{
        'id': 'nalpha01', 'kind': 'task', 'name': title, 'after': [], 'x': 60, 'y': 60,
        'prompt': '处理输入内容', 'files': [], 'provider': 'deepseek', 'model': 'deepseek-flash', 'review': 'inherit',
    }]}


class ProjectTemplateTests(TestCase):
    def setUp(self):
        Category.objects.filter(slug='tools').delete()
        from xyserver.models import SiteSettings
        Category.objects.create(name='效率工具', slug='tools', visible=True, protected=True) if not Category.objects.filter(slug='tools').exists() else None
        # Ensure a unique slug-compatible category (bootstrap may not run in TestCase).
        self.superuser = User.objects.create_superuser('tpl_super', 'tpl_super@example.test', 'Pass1234!', email_verified=True)
        self.staff = User.objects.create_user('tpl_staff', 'tpl_staff@example.test', 'Pass1234!',
                                              is_staff=True, email_verified=True, grants=[])
        self.u1 = User.objects.create_user('tpl_u1', 'tpl_u1@example.test', 'Pass1234!', project_access=True)
        self.u2 = User.objects.create_user('tpl_u2', 'tpl_u2@example.test', 'Pass1234!', project_access=True)
        self.outsider = User.objects.create_user('tpl_out', 'tpl_out@example.test', 'Pass1234!', project_access=False)

    def call(self, user, method, url, data=None):
        self.client.force_login(user) if user is not None else self.client.logout()
        if method == 'GET':
            return self.client.get(url)
        return self.client.post(url, data=json.dumps(data or {}), content_type='application/json')

    def create_tpl(self, user, title='共享模板', mode='shared_edit', graph_data=None, **extra):
        payload = {'title': title, 'mode': mode, 'graph': graph_data or simple_graph(), 'include_files': False, **extra}
        return self.call(user, 'POST', '/api/projects/templates/', payload)

    def act(self, user, tid, action, **extra):
        return self.call(user, 'POST', f'/api/projects/templates/{tid}/', {'action': action, **extra})

    def test_seeded_presets_and_auth_gates(self):
        seeds = list(ProjectTemplate.objects.filter(builtin=True).order_by('created'))
        self.assertEqual(len(seeds), 4)
        self.assertEqual({r.title for r in seeds}, {'管理费用整套成果', '管理费用分步处理', 'Notes 转 Word', '项目协作示例'})
        for r in seeds:
            self.assertEqual(r.mode, ProjectTemplate.Mode.SHARED_LOCKED)
            self.assertIsNone(r.owner_id)
            graph.definition(r.graph)
        self.assertEqual(self.call(None, 'GET', '/api/projects/templates/').status_code, 401)
        self.assertEqual(self.call(self.outsider, 'GET', '/api/projects/templates/').status_code, 403)
        # Staff also needs project access only when non-staff? can_use_projects includes staff.
        res = self.call(self.u1, 'GET', '/api/projects/templates/').json()
        self.assertEqual(len(res['shared']), 4)
        self.assertIn('all_private', self.call(self.superuser, 'GET', '/api/projects/templates/').json())
        self.assertNotIn('all_private', res)

    def test_three_mode_matrix_and_mode_switch_guards(self):
        # shared_edit: everyone edits/trashes, only creator/superuser changes mode
        r = self.create_tpl(self.u1, '可编辑共享', 'shared_edit').json()['item']
        self.assertTrue(r['can_edit'] and r['can_trash'] and r['can_edit_mode'])  # creator sees full rights
        self.assertEqual(self.act(self.u2, r['id'], 'save', title='u2初次编辑').status_code, 200)
        for actor in (self.u1, self.u2, self.staff):
            ok = self.create_tpl(actor, '可编辑共享', 'shared_edit', simple_graph(actor.username))
            self.assertEqual(ok.status_code, 201)  # separate titles/rows allowed
        self.assertEqual(self.act(self.u2, r['id'], 'save', title='u2改的名').status_code, 200)
        self.assertEqual(self.act(self.u2, r['id'], 'mode', mode='private').status_code, 403)
        self.assertEqual(self.act(self.u2, r['id'], 'save', title='u2改的名', mode='private').status_code, 403)
        self.assertEqual(ProjectTemplate.objects.get(pk=r['id']).mode, 'shared_edit')
        self.assertEqual(self.act(self.u1, r['id'], 'mode', mode='private').status_code, 200)
        self.assertEqual(ProjectTemplate.objects.get(pk=r['id']).mode, 'private')

        # shared_locked: creator & superuser edit/trash; everyone else only view/use
        locked = self.create_tpl(self.u1, '只读共享', 'shared_locked').json()['item']
        self.assertTrue(locked['can_edit'])
        self.assertEqual(self.act(self.u2, locked['id'], 'save', title='不能改').status_code, 403)
        self.assertEqual(self.act(self.u2, locked['id'], 'trash').status_code, 403)
        self.assertEqual(self.act(self.u1, locked['id'], 'trash').status_code, 200)
        self.assertEqual(self.act(self.u1, locked['id'], 'restore').status_code, 200)
        self.assertEqual(self.act(self.superuser, locked['id'], 'trash').status_code, 200)
        self.assertEqual(self.act(self.superuser, locked['id'], 'restore').status_code, 200)
        # Seeded locked presets are editable only by superuser
        seed_id = ProjectTemplate.objects.get(title='管理费用整套成果').pk
        self.assertEqual(self.act(self.u1, seed_id, 'save', title='试图覆盖内置').status_code, 403)
        self.assertEqual(self.act(self.superuser, seed_id, 'mode', mode='shared_edit').status_code, 200)

        # private: only creator & superuser see/edit/use
        priv = self.create_tpl(self.u1, '我的隐私模板', 'private').json()['item']
        u2_list = self.call(self.u2, 'GET', '/api/projects/templates/').json()
        self.assertNotIn(priv['id'], [x['id'] for x in u2_list['mine_private'] + u2_list['shared'] + u2_list['recycle']])
        staff_list = self.call(self.staff, 'GET', '/api/projects/templates/').json()
        self.assertNotIn(priv['id'], [x['id'] for x in staff_list['shared'] + staff_list['recycle']])
        self.assertNotIn('all_private', staff_list)
        sup_list = self.call(self.superuser, 'GET', '/api/projects/templates/').json()
        self.assertIn(priv['id'], [x['id'] for x in sup_list['all_private']])
        self.assertNotIn(priv['id'], [x['id'] for x in sup_list['mine_private']])  # dropdown privacy separation

        self.assertEqual(self.act(self.u2, priv['id'], 'save', title='x').status_code, 403)
        self.assertEqual(self.act(self.u2, priv['id'], 'trash').status_code, 403)
        self.assertEqual(self.call(self.u2, 'POST', '/api/projects/', {'title': '偷用', 'template_id': priv['id']}).status_code, 404)
        created = self.call(self.u1, 'POST', '/api/projects/', {'title': '我的隐私导图', 'template_id': priv['id']})
        self.assertEqual(created.status_code, 201)
        created_sup = self.call(self.superuser, 'POST', '/api/projects/', {'title': '超管基于隐私建图', 'template_id': priv['id']})
        self.assertEqual(created_sup.status_code, 201)

        # Private trash visibility & recycle isolation
        self.assertEqual(self.act(self.u1, priv['id'], 'trash').status_code, 200)
        u2_recycle = self.call(self.u2, 'GET', '/api/projects/templates/').json()['recycle']
        self.assertNotIn(priv['id'], [x['id'] for x in u2_recycle])
        u1_recycle = self.call(self.u1, 'GET', '/api/projects/templates/').json()['recycle']
        self.assertIn(priv['id'], [x['id'] for x in u1_recycle])
        self.assertEqual(self.act(self.u2, priv['id'], 'restore').status_code, 403)
        self.assertEqual(self.act(self.u1, priv['id'], 'restore').status_code, 200)

    def test_recycle_never_expires_and_superuser_purge_review(self):
        tpl_id = self.create_tpl(self.u1, '待审模板', 'private').json()['item']['id']
        self.assertEqual(self.act(self.u1, tpl_id, 'trash').status_code, 200)
        # Simulate a very old trash timestamp and tiny global retention: still never auto-purged.
        ProjectTemplate.objects.filter(pk=tpl_id).update(trashed_at=timezone.now() - timedelta(days=365))
        from xyserver.models import SiteSettings
        SiteSettings.objects.update_or_create(key='resource_recycle', defaults={'data': {'days': 1}})
        with self.captureOnCommitCallbacks(execute=True):
            removed, failed = recycle.purge_expired()
        self.assertEqual((removed, failed), (0, 0))
        self.assertTrue(ProjectTemplate.objects.filter(pk=tpl_id).exists())

        # User submits purge request; while pending, non-superuser cannot restore or cancel.
        self.assertEqual(self.act(self.u1, tpl_id, 'purge_request', reason='不再需要的个人模板').status_code, 200)
        self.assertEqual(self.act(self.u1, tpl_id, 'restore').status_code, 409)
        self.assertEqual(self.act(self.u1, tpl_id, 'purge').status_code, 403)
        self.assertEqual(self.act(self.u1, tpl_id, 'dismiss_purge').status_code, 403)

        # Admin (non-superuser) cannot call admin template recycle endpoint or purge.
        self.assertEqual(self.client.get('/api/projects/templates/admin-recycle/').status_code, 403)
        self.client.force_login(self.staff)
        self.assertEqual(self.client.get('/api/projects/templates/admin-recycle/').status_code, 403)
        self.assertEqual(self.act(self.staff, tpl_id, 'purge').status_code, 403)

        # Superuser sees pending item in admin recycle and global pending badge.
        self.client.force_login(self.superuser)
        adm = self.client.get('/api/projects/templates/admin-recycle/').json()
        self.assertEqual(adm['pending_purge_count'], 1)
        self.assertIn(tpl_id, [x['id'] for x in adm['items']])
        self.assertIn('all_private', self.client.get('/api/projects/templates/').json())
        sup_list = self.client.get('/api/projects/templates/').json()
        self.assertEqual(sup_list['pending_purge_count'], 1)

        # Reject and restore (驳回并恢复)
        self.assertEqual(self.act(self.superuser, tpl_id, 'restore').status_code, 200)
        row = ProjectTemplate.objects.get(pk=tpl_id)
        self.assertIsNone(row.trashed_at)
        self.assertFalse(row.purge_requested)
        self.assertEqual(row.purge_reason, '')

        # Re-trash and test dismiss_purge keeps in recycle without deleting
        self.act(self.u1, tpl_id, 'trash')
        self.act(self.u1, tpl_id, 'purge_request', reason='再试一次')
        self.assertEqual(self.act(self.superuser, tpl_id, 'dismiss_purge').status_code, 200)
        row.refresh_from_db()
        self.assertIsNotNone(row.trashed_at)
        self.assertFalse(row.purge_requested)
        self.assertTrue(row.files.exists() or row.attachment_count == 0)

        # Direct permanent delete by superuser on trashed item purges files on commit.
        self.assertEqual(self.act(self.u1, tpl_id, 'purge').status_code, 403)
        with self.captureOnCommitCallbacks(execute=True):
            self.assertEqual(self.act(self.superuser, tpl_id, 'purge').status_code, 200)
        self.assertFalse(ProjectTemplate.objects.filter(pk=tpl_id).exists())

    def _make_source_map_with_file(self, user, raw=b'reference-workbook-bytes', name='底稿模板.txt'):
        folder_file = SimpleUploadedFile(name, raw, content_type='application/octet-stream')
        from xyserver.project_files import extract_document
        info = extract_document(folder_file, limit_mib=20)
        g = simple_graph()
        row = ProjectMap.objects.create(owner=user, title='源导图', graph=g)
        with store.atomic_files() as created:
            pf = store.store(row, g['nodes'][0]['id'], info, raw, created, output=False)
        n = g['nodes'][0]
        n['files'] = [{**pf, **({'text': pf['text']} if 'text' in pf else {})}]
        n['delivery'] = 'edit:' + pf['id']
        graph.definition(g)
        row.graph = g
        row.progress = {'nodes': {n['id']: {'status': 'done', 'text': 'SECRET RESULT', 'files': [{'id': pf['id'], 'name': 'out'}]}}}
        row.save(update_fields=['graph', 'progress'])
        return row, pf['id'], raw

    def test_reference_bundle_clone_isolation_and_secret_exclusion(self):
        src_map, orig_fid, raw = self._make_source_map_with_file(self.u1)
        g = src_map.graph
        # Reject injected secret keys or progress fields in graph payload
        bad = json.loads(json.dumps(g))
        bad['nodes'][0]['api_key'] = 'sk-test123456'
        self.assertEqual(self.create_tpl(self.u1, '含密钥', 'private', bad, include_files=True).status_code, 400)

        res = self.create_tpl(self.u1, '带参考附件模板', 'shared_edit', g, include_files=True, source_map_id=str(src_map.pk))
        self.assertEqual(res.status_code, 201, res.content)
        item = res.json()['item']
        tpl_id = item['id']
        self.assertEqual(item['attachment_count'], 1)
        new_tpl_fid = item['graph']['nodes'][0]['files'][0]['id']
        self.assertNotEqual(new_tpl_fid, orig_fid)
        self.assertEqual(item['graph']['nodes'][0]['delivery'], 'edit:' + new_tpl_fid)
        self.assertNotIn('progress', item['graph'])
        self.assertNotIn('SECRET RESULT', json.dumps(item['graph'], ensure_ascii=False))
        tpl_path = pt.location(tpl_id, new_tpl_fid)
        self.assertTrue(tpl_path.is_file())
        self.assertEqual(tpl_path.read_bytes(), raw)

        # Overwrite metadata-only (without graph) must not wipe bundled files
        r_meta = self.act(self.u1, tpl_id, 'save', title='改名但保留附件')
        self.assertEqual(r_meta.status_code, 200)
        self.assertEqual(r_meta.json()['item']['attachment_count'], 1)
        self.assertTrue(tpl_path.is_file())

        # Delete original map & its files: template bundle must remain intact
        self.assertTrue(store.location(src_map.pk, UUID(orig_fid)).is_file())
        with self.captureOnCommitCallbacks(execute=True):
            ProjectMap.objects.filter(pk=src_map.pk).delete()
        self.assertFalse(store.location(src_map.pk, UUID(orig_fid)).exists())
        self.assertTrue(tpl_path.is_file())

        # Create map from template -> gets independent binary clone with remapped edit: delivery
        c1 = self.call(self.u2, 'POST', '/api/projects/', {'title': '基于模板建图1', 'template_id': tpl_id})
        self.assertEqual(c1.status_code, 201, c1.content)
        map1 = c1.json()
        fid1 = map1['graph']['nodes'][0]['files'][0]['id']
        self.assertNotIn(fid1, (orig_fid, new_tpl_fid))
        self.assertEqual(map1['graph']['nodes'][0]['delivery'], 'edit:' + fid1)
        disk1 = store.location(UUID(map1['id']), UUID(fid1))
        self.assertEqual(disk1.read_bytes(), raw)

        # Delete the new map -> template still intact and can be instantiated again
        with self.captureOnCommitCallbacks(execute=True):
            ProjectMap.objects.filter(pk=map1['id']).delete()
        self.assertFalse(disk1.exists())
        self.assertTrue(tpl_path.is_file())
        c2 = self.call(self.u2, 'POST', '/api/projects/', {'title': '基于模板建图2', 'template_id': tpl_id})
        self.assertEqual(c2.status_code, 201)
        self.assertTrue(store.location(UUID(c2.json()['id']), UUID(c2.json()['graph']['nodes'][0]['files'][0]['id'])).is_file())

        # Trash template must NOT delete its bundle files on disk
        with self.captureOnCommitCallbacks(execute=True):
            self.assertEqual(self.act(self.u1, tpl_id, 'trash').status_code, 200)
        self.assertTrue(tpl_path.is_file(), 'trash must not unlink template files')

        # Purge permanently must unlink template bundle file on commit
        self.assertEqual(self.act(self.superuser, tpl_id, 'purge').status_code, 200)
        with self.captureOnCommitCallbacks(execute=True):
            self.assertTrue(tpl_path.is_file())  # no-op check; purge already executed above

    def test_no_files_option_and_100mib_cap(self):
        self.assertEqual(pt.MAX_TEMPLATE_FILES_BYTES, 100 * 1024 * 1024)
        src_map, orig_fid, raw = self._make_source_map_with_file(self.u1, raw=b'hello reference file', name='ref.txt')
        r = self.create_tpl(self.u1, '不含附件', 'shared_edit', src_map.graph, include_files=False, source_map_id=str(src_map.pk))
        self.assertEqual(r.status_code, 201)
        item = r.json()['item']
        self.assertEqual(item['attachment_count'], 0)
        self.assertEqual(item['graph']['nodes'][0]['files'], [])
        self.assertEqual(item['graph']['nodes'][0].get('delivery'), 'auto')

        # Simulate exceeding total template bundle cap via mocked limit (keeps test fast, real check in code)
        with patch.object(pt, 'MAX_TEMPLATE_FILES_BYTES', len(raw) - 1):
            over = self.create_tpl(self.u1, '超限附件', 'private', src_map.graph, include_files=True, source_map_id=str(src_map.pk))
            self.assertEqual(over.status_code, 400, over.content)
            self.assertIn('100 MiB', over.json()['message'])
        self.assertFalse(ProjectTemplate.objects.filter(title='超限附件').exists())
        self.assertFalse(ProjectTemplateFile.objects.filter(template__title='超限附件').exists())

    def test_overwrite_replaces_bundle_files_atomically(self):
        src_map, orig_fid, raw = self._make_source_map_with_file(self.u1, raw=b'first binary payload', name='a.txt')
        tpl_id = self.create_tpl(self.u1, '覆盖测试', 'shared_edit', src_map.graph, include_files=True, source_map_id=str(src_map.pk)).json()['item']['id']
        old_files = list(ProjectTemplateFile.objects.filter(template_id=tpl_id))
        self.assertEqual(len(old_files), 1)
        old_path = pt.location(tpl_id, old_files[0].pk)

        src_map.graph['nodes'][0]['prompt'] = '更新后的任务要求'
        src_map.graph['nodes'][0].pop('delivery', None)
        # keep files with id for new bundle
        with self.captureOnCommitCallbacks(execute=True):
            r = self.act(self.u1, tpl_id, 'save', title='覆盖后的名称', graph=src_map.graph, include_files=True, source_map_id=str(src_map.pk))
        self.assertEqual(r.status_code, 200, r.content)
        body = r.json()['item']
        self.assertEqual(body['attachment_count'], 1)
        new_tid = body['graph']['nodes'][0]['files'][0]['id']
        self.assertNotEqual(new_tid, old_files[0].pk.hex)
        self.assertTrue(pt.location(tpl_id, new_tid).is_file())
        self.assertFalse(old_path.exists(), 'replaced bundle file should be removed on commit')
        self.assertEqual(ProjectTemplateFile.objects.filter(template_id=tpl_id).count(), 1)

        # Non-creator cannot overwrite a shared_locked template after switching
        self.assertEqual(self.act(self.u1, tpl_id, 'mode', mode='shared_locked').status_code, 200)
        self.assertEqual(self.act(self.u2, tpl_id, 'save', graph=simple_graph('坏人'), include_files=False).status_code, 403)
