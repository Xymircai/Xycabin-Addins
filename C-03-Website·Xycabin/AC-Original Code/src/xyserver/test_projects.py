"""Private project API, dispatch and model adapters. All providers are simulated."""
import json
from datetime import timedelta
from threading import Barrier
from types import SimpleNamespace
from unittest.mock import patch

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, SimpleTestCase, TestCase
from django.utils import timezone

from . import project_agents as agents, project_graph as graph, project_jobs as jobs
from .models import Category, ProjectMap, User

MAPS = '/api/projects/'
FILES = MAPS + 'attachment/'
TEST = MAPS + 'test/'
SHORTCUTS = '/api/admin/project-shortcuts/'
KEY = 'sk-local-testing-only'


def task(key, *after, provider='deepseek', **extra):
    node = dict(kind='task', id=key, name=key, x=0, y=0, after=list(after),
                prompt='分析', files=[], provider=provider, review='inherit',
                model='' if provider == 'manual' else 'model-test')
    return {**node, **extra}


def completion(text, tokens=11):
    return {'choices': [{'message': {'content': text}, 'finish_reason': 'stop'}],
            'usage': {'total_tokens': tokens}}


class ProjectTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        cls.owner = User.objects.create_user('planner', project_access=True)
        cls.other = User.objects.create_user('reviewer', project_access=True)
        cls.staff = User.objects.create_user('editor', is_staff=True, grants=['welcome'])
        cls.admin = User.objects.create_user('administrator', is_staff=True, is_superuser=True)
        Category.objects.update_or_create(slug='tools', defaults={'name': '效率工具', 'visible': True})

    def setUp(self):
        self.client.force_login(self.owner)
        self.enterContext(patch('socket.create_connection', side_effect=AssertionError('禁止联网')))
        self.request = self.enterContext(patch.object(agents, '_request', return_value=completion('结果')))
        # Keep database work on the TestCase transaction's thread. Node workers use
        # the real bounded executor and the fake, network-free model adapter above.
        self.enterContext(patch.object(jobs, 'Thread',
            side_effect=lambda target, args, **kw: SimpleNamespace(start=lambda: target(*args))))
        self.enterContext(patch.object(jobs, 'close_old_connections'))
        self.enterContext(patch.object(jobs, 'connections'))

    def post(self, path, payload, status=200):
        response = self.client.post(path, payload, content_type='application/json')
        self.assertEqual(response.status_code, status, response.content)
        return response.json()

    def create(self, *nodes, mode='auto'):
        result = self.post(MAPS, {'title': '私有项目', 'graph': {'mode': mode, 'nodes': list(nodes)}}, 201)
        self.url = MAPS + result['id'] + '/'
        self.rows = ProjectMap.objects.filter(pk=result['id'])
        return result

    def get(self):
        response = self.client.get(self.url)
        self.assertEqual(response.status_code, 200, response.content)
        return response.json()

    def act(self, action, status=200, **fields):
        payload = {'revision': self.get()['revision'], 'action': action, **fields}
        return self.post(self.url, payload, status)

    def execute(self, action='start', **fields):
        with self.captureOnCommitCallbacks(execute=True):
            self.assertTrue(self.act(action, keys={'deepseek': KEY}, **fields)['running'])
            self.request.assert_not_called()
        saved = self.get()
        self.assertFalse(saved['running'])
        self.assertNotIn(KEY, json.dumps(saved))
        self.request.reset_mock()
        return saved['progress']

    def test_access_requires_sign_in_csrf_and_visible_tools(self):
        self.create(task('n1'))
        strict = Client(enforce_csrf_checks=True)
        strict.force_login(self.owner)
        self.assertEqual(strict.post(self.url, {}, content_type='application/json').status_code, 403)
        for status in (401, 403):
            if status == 401:
                self.client.logout()
            else:
                self.client.force_login(self.owner)
                Category.objects.filter(slug='tools').update(visible=False)
            for path in (MAPS, self.url):
                self.assertEqual(self.client.get(path).status_code, status)
            for path in (MAPS, self.url, TEST, FILES):
                self.post(path, {}, status)
        self.request.assert_not_called()

    def test_capabilities_and_invalid_node_parameters(self):
        providers = self.client.get(MAPS).json()['providers']
        self.assertEqual(len(providers), 7)
        for vendor, info in providers.items():
            self.assertTrue(info['docs'].startswith('https://'))
            self.assertEqual(info['model'], agents.PRESETS[vendor][0])
            for model in agents.PRESETS[vendor]:
                self.assertIn(model, info['levels'])
                for level in info['levels'][model]:
                    self.assertIsInstance(agents.options(vendor, model, level), dict)
        for invalid in (dict(thinking='off', provider='glm', model='glm-5.4'),
                        dict(thinking='low', provider='openai', model='gpt-4.1'),
                        dict(thinking='off', provider='openai', model='gpt-6.3-astra'),
                        dict(thinking='medium'), dict(thinking={}), dict(max_tokens=65537),
                        dict(max_tokens=-1), dict(max_tokens=True), dict(max_tokens='4096'),
                        dict(max_tokens=1.2), dict(provider='manual', thinking='high')):
            self.post(MAPS, {'title': '错误', 'graph': {'mode': 'auto', 'nodes': [task('na', **invalid)]}}, 400)
        self.request.assert_not_called()

    def test_reasoning_approval_isolation_and_option_invalidation(self):
        self.create(task('na', thinking='max', max_tokens=65536, model='deepseek-v4-pro'),
                    task('nb', 'na'), mode='review')
        first = completion('最终值')
        first['choices'][0]['message']['reasoning_content'] = '仅供查看' + KEY
        calls = []

        def respond(provider, key, body):
            calls.append(body)
            return first if len(calls) == 1 else completion('下游')
        self.request.side_effect = respond
        progress = self.execute()
        self.assertEqual(calls[0]['model'], 'deepseek-v4-pro')
        self.assertEqual(calls[0]['reasoning_effort'], 'max')
        self.assertEqual(calls[0]['max_tokens'], 65536)
        self.assertEqual(progress['nodes']['na']['reasoning'], '仅供查看[密钥已隐藏]')
        result = self.act('approve', node='na', text='复核值')
        self.assertIn('reasoning', result['progress']['nodes']['na'])
        self.execute()
        self.assertNotIn('仅供查看', str(calls[1]))
        self.assertIn('复核值', str(calls[1]))
        self.assertNotIn('thinking', calls[1])
        self.assertNotIn('reasoning_effort', calls[1])
        definition = result['graph']
        definition['nodes'][1].update(thinking='default', max_tokens=0)
        saved = self.act('save', title='兼容', graph=definition)
        self.assertEqual(len(saved['progress']['nodes']), 2)
        definition['nodes'][0]['max_tokens'] = 4096
        saved = self.act('save', title='调整', graph=definition)
        self.assertFalse(saved['progress']['nodes'])

    def test_document_result_keeps_reasoning_separate(self):
        self.create(task('na', delivery='txt', thinking='off'))
        reply = completion(json.dumps({'summary': '成果', 'files': [{'name': 'test.txt', 'content': '交付'}]}))
        reply['choices'][0]['message']['reasoning_content'] = '生成说明'
        self.request.return_value = reply
        result = self.execute()['nodes']['na']
        self.assertEqual(result['reasoning'], '生成说明')
        self.assertEqual(result['text'], '成果')
        self.assertEqual(result['files'][0]['name'], 'test.txt')

    def test_closed_beta_checks_every_entry_before_processing(self):
        self.create(task('na'))
        blocked = User.objects.create_user('ordinary')
        for user, expected in [(None, 401), (blocked, 403)]:
            if user:
                self.client.force_login(user)
            else:
                self.client.logout()
            for path in (MAPS, self.url, self.url+'bundle/', self.url+'files/abc/'):
                self.assertEqual(self.client.get(path).status_code, expected, path)
            for path in (MAPS, self.url, MAPS+'order/', FILES, TEST, MAPS+'models/'):
                self.post(path, {'action': 'start', 'project_access': True}, expected)
        self.request.assert_not_called()
        for user in (self.owner, self.staff, self.admin, User.objects.create_user('empty', is_staff=True, grants=[])):
            self.client.force_login(user)
            self.assertTrue(self.client.get('/api/auth/session/').json()['user']['can_use_projects'])
            self.assertEqual(self.client.get(MAPS).status_code, 200)

    def test_only_superuser_can_grant_and_revoke_without_promoting(self):
        from .models import AuditEvent
        member = User.objects.create_user('beta')
        endpoint = f'/api/admin/users/{member.pk}/'
        editor = Client()
        def update(access, **fields):
            return editor.patch(endpoint, {'active': True, 'username': member.username,
                                'project_access': access, **fields}, content_type='application/json')
        editor.force_login(User.objects.create_user('account_admin', is_staff=True, grants=['users','state']))
        self.assertEqual(update(True).status_code, 403)
        self.client.force_login(member)
        self.assertEqual(self.client.get(MAPS).status_code, 403)
        editor.force_login(self.admin)
        for invalid in ('false', 1, None):
            self.assertEqual(update(invalid).status_code, 400)
        self.assertEqual(update(True).status_code, 200)
        member.refresh_from_db()
        self.assertTrue(member.project_access)
        self.assertFalse(member.is_staff or member.grants)
        self.assertEqual(self.client.get('/api/admin/users/').status_code, 403)
        self.private_storage()
        self.create(task('na'))
        self.attach('test.txt', b'private')
        self.act('start', keys={'deepseek': KEY})
        current = self.rows.get()
        self.assertTrue(current.run)
        self.assertEqual(update(False).status_code, 200)
        self.assertIsNone(self.rows.get().run)
        self.assertIsNone(jobs.cycle(current.pk, current.run, '', [], 1))
        self.assertEqual(self.client.get(self.url).status_code, 403)
        self.assertFalse(self.client.get('/api/auth/session/').json()['user']['can_use_projects'])
        self.assertEqual(update(True).status_code, 200)
        self.assertEqual(self.get()['graph']['nodes'][0]['files'][0]['text'], 'private')
        self.assertEqual(AuditEvent.objects.filter(action='project.revoke', target=str(member.pk)).count(), 1)
        self.request.assert_not_called()

    def test_project_grant_cleared_by_promotion_demotion_and_removal(self):
        from . import console
        self.client.force_login(self.admin)
        path = f'/api/admin/users/{self.owner.pk}/'
        def role(value):
            response = self.client.patch(path, {'username':self.owner.username, 'role':value,
                                         'permissions':[]},content_type='application/json')
            self.assertEqual(response.status_code,200,response.content)
            self.owner.refresh_from_db()
        role('admin')
        self.assertFalse(self.owner.project_access)
        self.assertTrue(self.owner.can_use_projects)
        role('user')
        self.assertFalse(self.owner.can_use_projects)
        console.remove(self.other, self.admin)
        self.assertFalse(self.other.project_access)
        self.assertFalse(self.other.can_use_projects)

    def test_private_even_from_administrators(self):
        original = self.create(task('n1', prompt='仅创建者可见'))
        item, = self.client.get(MAPS).json()['maps']
        self.assertEqual(item['id'], original['id'])
        self.assertNotIn('graph', item)
        self.assertNotIn('progress', item)
        for other in (self.other, self.staff, self.admin):
            self.client.force_login(other)
            self.assertEqual(self.client.get(MAPS).json()['maps'], [])
            self.assertEqual(self.client.get(self.url).status_code, 404)
            for action in ('delete', 'start', 'reset', 'save'):
                self.post(self.url, {**original, 'action': action, 'title': '其他账号'}, 404)
        self.client.force_login(self.owner)
        self.assertEqual(self.get(), original)

    def test_stale_updates_and_conditional_poll(self):
        first = self.create(task('n1'))
        self.assertEqual(self.client.get(self.url, {'revision': first['revision']}).json(), {'unchanged': True})
        self.act('delete', 409, revision=True)
        saved = self.act('save', title='新标题', graph=first['graph'])
        self.assertGreater(saved['revision'], first['revision'])
        self.assertEqual(self.client.get(self.url, {'revision': first['revision']}).json(), saved)
        for action in ('delete', 'reset', 'start', 'save'):
            self.post(self.url, {**first, 'action': action}, 409)
        self.assertEqual(self.get(), saved)
        self.assertTrue(self.act('delete')['deleted'])
        self.assertEqual(self.client.get(self.url).status_code, 404)

    def test_bad_graphs_do_not_persist_or_run(self):
        for nodes in ([task('n1', 'n2'), task('n2', 'n1')], [task('n1', 'n0')],
                      [task('n1'), task('n1')], [task('n1', api_key=KEY)],
                      [task('n1', status='done')], [task('n1', model=KEY)],
                      [task('n1', provider='custom')], [task('n1', x=True)],
                      [task('n1', prompt='字' * 12001)],
                      [task('n1', files=[{'name': 'a', 'size': 1, 'text': '字' * 30001}])],
                      [task(f'n{i}') for i in range(graph.MAX_NODES + 1)]):
            self.post(MAPS, {'title': '错误', 'graph': {'mode': 'auto', 'nodes': nodes}}, 400)
        self.assertFalse(ProjectMap.objects.exists())
        empty = self.create()
        self.act('start', 400)
        self.assertEqual(self.get(), empty)
        saved = self.create(task('n1'), task('n2', 'n1'))
        self.act('start', 400, keys={})
        self.act('start', 400, keys={'deepseek': KEY}, node='n2')
        self.act('approve', 400, node='n1', text='越过运行')
        self.assertEqual(self.get(), saved)
        self.request.assert_not_called()

    def test_manual_confirmation_and_invalidating_only_affected_results(self):
        first = self.create(task('n1', provider='manual'), task('n2', 'n1'), task('n3'))
        states = self.execute()['nodes']
        self.assertEqual(states['n1']['status'], 'manual')
        self.assertNotIn('n2', states)
        self.act('approve', 400, node='n1', text='  ')
        self.act('approve', node='n1', text='已核对')
        self.act('approve', 400, node='n1', text='重复提交')
        done = self.execute()['nodes']
        self.assertTrue(done['n1']['confirmed'])
        self.assertEqual(done['n2']['status'], 'done')
        prompt = first['graph']
        prompt['nodes'][0]['x'] = 222
        moved = self.act('save', graph=prompt, title='移动')
        self.assertEqual(moved['progress']['nodes'], done)
        prompt['nodes'][0]['prompt'] = '更新上游'
        changed = self.act('save', graph=prompt, title='修改')
        self.assertEqual(changed['progress']['nodes'], {'n3': done['n3']})
        self.assertEqual(self.act('reset')['progress'], {})

    def test_parallel_join_and_attachment_reach_downstream_once(self):
        raw = '收入,金额\n收入,100'.encode()
        upload = self.client.post(FILES, {'file': SimpleUploadedFile('核算.csv', raw)})
        self.assertEqual(upload.status_code, 200, upload.content)
        file = upload.json()['file']
        self.assertEqual(file, {'name': '核算.csv', 'text': raw.decode(), 'size': len(raw)})
        self.assertEqual(self.client.post(FILES, {}).status_code, 400)
        self.assertEqual(self.client.post(FILES, {'file': SimpleUploadedFile('bad.exe', b'x')}).status_code, 400)
        join = dict(kind='join', id='nJoin', name='汇总', x=1, y=1, after=['na', 'nb'])
        self.create(task('nout', 'nJoin', 'na', files=[file]), join, task('nb'), task('na'))
        barrier = Barrier(2)
        inputs = {}

        def reply(provider, key, payload):
            prompt = json.loads(payload['messages'][-1]['content'])
            name = prompt['当前任务']
            inputs[name] = prompt
            if name in ('na', 'nb'):
                barrier.wait(timeout=5)
            return completion('结果-' + name)

        self.request.side_effect = reply
        progress = self.execute()
        self.assertEqual(progress['tokens'], 33)
        self.assertEqual(progress['events'][-1]['action'], 'finish')
        self.assertEqual(progress['nodes']['nJoin']['status'], 'done')
        self.assertNotIn('text', progress['nodes']['nJoin'])
        self.assertEqual(inputs['nout']['前置结果'], [{'任务': n, '结果': '结果-' + n} for n in ('na', 'nb')])
        self.assertEqual(inputs['nout']['附件'], [{'文件名': file['name'], '文字': file['text']}])
        reset = self.act('reset_node', node='na')
        self.assertEqual(set(reset['progress']['nodes']), {'nb'})

    def test_review_can_correct_output_before_resuming(self):
        self.create(task('na'), task('nb', 'na', review='auto'), mode='review')
        waiting = self.execute()
        self.assertEqual(waiting['nodes']['na']['status'], 'review')
        self.assertNotIn('nb', waiting['nodes'])
        self.act('start', 400, keys={'deepseek': KEY})
        self.act('approve', node='na', text='经人工更正')
        received = []

        def result(provider, key, payload):
            received.append(json.loads(payload['messages'][-1]['content']))
            return completion('结束')

        self.request.side_effect = result
        final = self.execute()
        self.assertEqual(received[0]['前置结果'], [{'任务': 'na', '结果': '经人工更正'}])
        self.assertEqual(final['nodes']['nb']['status'], 'done')
        self.assertEqual(final['tokens'], 22)

    def test_error_single_node_retry_and_resume(self):
        self.create(task('na'), task('nb', 'na'))
        self.request.side_effect = [agents.AgentError(agents.FAILURES[429]), completion('成功'), completion('最终')]
        failed = self.execute()
        self.assertEqual(failed['nodes']['na']['status'], 'error')
        self.assertEqual(failed['nodes']['na']['message'], agents.FAILURES[429])
        self.assertNotIn('nb', failed['nodes'])
        self.act('retry', 400, node='na', keys={})
        self.assertEqual(self.get()['progress'], failed)
        retried = self.execute('retry', node='na')
        self.assertEqual(retried['nodes']['na']['text'], '成功')
        self.assertNotIn('nb', retried['nodes'])
        self.assertEqual(self.execute()['nodes']['nb']['text'], '最终')

    def test_stop_rejects_late_result_even_when_restarted(self):
        second = self.create(task('n2'))
        self.create(task('n1'))
        self.act('start', keys={'deepseek': KEY})
        row = self.rows.get()
        jobs.cycle(row.pk, row.run, '', [], jobs.PARALLEL)
        self.assertEqual(self.get()['progress']['nodes']['n1']['status'], 'running')
        self.act('delete', 409)
        self.post(MAPS + second['id'] + '/', {'revision': second['revision'],
                  'action': 'start', 'keys': {'deepseek': KEY}}, 400)
        stopped = self.act('stop')
        self.assertFalse(stopped['running'])
        self.assertNotIn('n1', stopped['progress']['nodes'])
        restarted = self.act('start', keys={'deepseek': KEY})
        self.assertNotEqual(self.rows.get().run, row.run)
        late = [('n1', {'text': '迟到的结果', 'tokens': 7})]
        self.assertIsNone(jobs.cycle(row.pk, row.run, '', late, jobs.PARALLEL))
        self.assertEqual(self.get(), restarted)
        self.rows.update(updated=timezone.now() - jobs.STALE - timedelta(seconds=1))
        recovered = self.get()
        self.assertFalse(recovered['running'])
        self.assertEqual(recovered['progress']['events'][-1]['action'], 'interrupted')

    def test_worker_capacity_and_unexpected_failures_do_not_leak_credentials(self):
        self.create(task('n1'), task('n2', 'n1'))
        with patch.object(jobs.RUN_SLOTS, 'acquire', return_value=False):
            busy = self.execute()
        self.assertEqual(busy['events'][-1]['action'], 'busy')
        self.assertEqual(busy['nodes'], {})
        self.request.side_effect = RuntimeError('raw provider response ' + KEY)
        failed = self.execute()
        self.assertEqual(failed['nodes']['n1']['status'], 'error')
        self.assertNotIn('raw provider response', str(failed))
        self.assertNotIn('n2', failed['nodes'])

    def test_disabling_an_account_interrupts_work_before_new_dispatch(self):
        self.create(task('n1'), task('n2', 'n1'))
        self.act('start', keys={'deepseek': KEY})
        row = self.rows.get()
        jobs.cycle(row.pk, row.run, '', [], jobs.PARALLEL)
        User.objects.filter(pk=self.owner.pk).update(is_active=False)
        result = [('n1', {'text': '已停用', 'tokens': 1})]
        self.assertIsNone(jobs.cycle(row.pk, row.run, '', result, jobs.PARALLEL))
        row.refresh_from_db()
        self.assertIsNone(row.run)
        self.assertEqual(row.progress['nodes'], {})
        self.assertEqual(row.progress['events'][-1]['action'], 'interrupted')
        self.request.assert_not_called()

    def test_visibility_change_stops_further_paid_dispatch(self):
        self.create(task('n1'), task('n2', 'n1'))
        self.act('start', keys={'deepseek': KEY})
        row = self.rows.get()
        first = jobs.cycle(row.pk, row.run, '', [], jobs.PARALLEL)
        self.assertEqual([node['id'] for node, _ in first], ['n1'])
        Category.objects.filter(slug='tools').update(visible=False)
        self.assertIsNone(jobs.cycle(row.pk, row.run, '', [('n1', {'text': '旧结果'})], jobs.PARALLEL))
        row.refresh_from_db()
        self.assertIsNone(row.run)
        self.assertEqual(row.progress['nodes'], {})
        self.assertEqual(row.progress['events'][-1]['action'], 'interrupted')
        self.request.assert_not_called()

    def test_shortcut_settings_require_welcome_permission_and_persist(self):
        self.assertEqual(self.client.get(SHORTCUTS).status_code, 403)
        self.client.force_login(User.objects.create_user('otherstaff', is_staff=True, grants=['site']))
        self.post(SHORTCUTS, graph.DEFAULT_SHORTCUTS, 403)
        self.client.force_login(self.staff)
        self.assertEqual(self.client.get(SHORTCUTS).json()['shortcuts'], graph.DEFAULT_SHORTCUTS)
        custom = {'child': 'Insert', 'parallel': 'Alt+P', 'join': 'Ctrl+Shift+J'}
        self.post(SHORTCUTS, custom, 403)
        self.client.force_login(self.admin)
        self.assertEqual(self.post(SHORTCUTS, custom)['shortcuts'], graph.shortcuts(custom))
        for invalid in ({}, {**custom, 'child': 'Ctrl+W'}, {**custom, 'child': custom['parallel']}):
            self.post(SHORTCUTS, invalid, 400)
        self.client.force_login(self.owner)
        settings = self.client.get(MAPS).json()
        self.assertEqual(settings['shortcuts'], graph.shortcuts(custom))
        self.assertEqual(settings['defaults'], graph.DEFAULT_SHORTCUTS)

    def test_tabs_stable_order_and_conflicts(self):
        a = self.create(task('n1'))
        b = self.create(task('n2'))
        ids = [a['id'], b['id']]
        listed = lambda: [m['id'] for m in self.client.get(MAPS).json()['maps']]
        self.assertEqual(listed(), ids)
        self.post(MAPS + 'order/', {'before': ids, 'ids': ids[::-1]})
        self.act('rename', title='新标题')
        self.assertEqual(listed(), ids[::-1])
        self.post(MAPS + 'order/', {'before': ids, 'ids': ids[::-1]}, 409)
        self.post(MAPS + 'order/', {'before': ids[::-1], 'ids': ids[:1] * 2}, 400)
        self.client.force_login(self.other)
        self.post(MAPS + 'order/', {'before': [], 'ids': ids}, 409)
        self.assertEqual(listed(), [])

    def test_configurable_input_size_survives_lowering(self):
        from io import BytesIO
        from zipfile import ZipFile
        from .test_project_files import _document

        self.private_storage()
        self.create(task('na'))
        stream = BytesIO()
        with ZipFile(stream, 'w') as z:
            z.writestr('word/document.xml', _document('<w:p><w:r><w:t>保留正文</w:t></w:r></w:p>'))
            z.writestr('word/media/big.bin', bytes(6 * 1024**2))
        doc = stream.getvalue()
        self.assertEqual(self.client.get(MAPS).json()['attachment_mib'], 5)
        self.assertIn('5 MiB', str(self.attach('large.docx', doc, status=400)))
        self.client.force_login(self.staff)
        self.post(SHORTCUTS, {'attachment_mib': 8}, 403)
        self.client.force_login(self.admin)
        for invalid in (0, 21, '7', 2.5, None, True):
            self.post(SHORTCUTS, {'attachment_mib': invalid}, 400)
        self.assertEqual(self.post(SHORTCUTS, {'attachment_mib': 8})['attachment_mib'], 8)
        self.client.force_login(self.owner)
        self.assertEqual(self.client.get(MAPS).json()['attachment_mib'], 8)
        data = self.attach('large.docx', doc)
        original = data['graph']['nodes'][0]['files'][0]
        self.assertEqual(original['size'], len(doc))
        self.client.force_login(self.admin)
        self.post(SHORTCUTS, {'attachment_mib': 1})
        self.client.force_login(self.owner)
        self.assertIn('1 MiB', str(self.attach('large.docx', doc, status=400)))
        self.assertEqual(self.client.post(FILES, {'file': SimpleUploadedFile('old.docx', doc)}).status_code, 400)
        url = self.url+'files/'+original['id']+'/'
        self.assertEqual(b''.join(self.client.get(url).streaming_content), doc)
        self.assertIn('保留正文', self.client.get(url+'?preview=1').json()['text'])
        self.assertEqual(self.act('save', title='修改标题', graph=data['graph'])['title'], '修改标题')

    def test_sidebar_only_visible_roots_and_project_author(self):
        from .models import LearningItem, Resource
        self.admin.first_name = '向宇'
        self.admin.save(update_fields=['first_name'])
        for scope in ('learning', 'tools'):
            root = LearningItem.objects.create(library=scope, kind='folder', name='可见目录', name_key='可见目录')
            LearningItem.objects.create(library=scope, kind='folder', name='下级目录', name_key='下级目录', parent=root)
            LearningItem.objects.create(library=scope, kind='folder', name='私有目录', name_key='私有目录', audience='admin')
        category = Category.objects.get(slug='tools')
        Resource.objects.create(slug='inner', category=category, library_folder=root)
        Resource.objects.create(slug='outer', category=category)
        for url in ('/api/learning/', '/api/catalog/tools/'):
            reply = self.client.get(url+'?rail=1').json()
            self.assertEqual([i['name'] for i in reply['items']], ['可见目录'])
            self.assertEqual(set(reply['items'][0]), {'id', 'kind', 'name'})
        self.assertEqual(reply['resources'], ['outer'])
        Resource.objects.filter(slug__in=['inner', 'outer']).delete()
        profile = self.client.get('/api/catalog/tools/').json()['project_author']['person']
        self.assertEqual(profile['id'], self.admin.pk)
        self.assertEqual(profile['name'], '向宇')
        self.assertEqual(set(profile), {'id', 'name', 'avatar'})

    def test_model_filter_and_preset_authority(self):
        self.request.return_value = {'data': [{'id': k} for k in
            ('deepseek-flash', 'tts-1', 'embedding-v2', 'whisper-1', 'chat-v4', KEY, 'chat-v4', 'x<>')]}
        self.assertEqual(self.post(MAPS+'models/', {'provider': 'deepseek', 'key': KEY})['models'],
                         ['deepseek-flash', 'chat-v4'])
        self.request.assert_called_once_with('deepseek', KEY, None)
        self.client.force_login(self.staff)
        self.assertFalse(self.client.get(SHORTCUTS).json()['editable'])
        custom = {**agents.PRESETS, 'deepseek': ['new-id']}
        self.post(SHORTCUTS, {'presets': custom}, 403)
        self.client.force_login(self.admin)
        self.post(SHORTCUTS, {'presets': {**custom, 'deepseek': [KEY]}}, 400)
        self.post(SHORTCUTS, {'presets': custom})
        self.client.force_login(self.owner)
        self.assertEqual(self.client.get(MAPS).json()['providers']['deepseek']['model'], 'new-id')

    def test_shortcut_pairs_legacy_and_reserved(self):
        self.client.force_login(self.admin)
        defaults = graph.DEFAULT_SHORTCUTS
        self.assertEqual(len(defaults), 11)
        for invalid in (['F2', ''], ['Ctrl+K', ''], ['Tab', 'Tab'], ['Escape', ''], ['Shift+Tab', ''],
                        ['Space', ''], ['', 'Backspace'], ['Delete'], [None, '']):
            self.post(SHORTCUTS, {**defaults, 'delete': invalid}, 400)
        custom = {**defaults, 'delete': ['F8', 'Alt+Shift+X']}
        self.assertEqual(self.post(SHORTCUTS, custom)['shortcuts'], custom)

    def private_storage(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(self.settings(RUNTIME_ROOT=root))
        return root

    def attach(self, name, body, output=False, replace='', status=200):
        current = self.get()
        reply = self.client.post(FILES, {'project': current['id'], 'node': 'na', 'revision': current['revision'],
                                 'file': SimpleUploadedFile(name, body), 'output': int(output), 'replace': replace})
        self.assertEqual(reply.status_code, status, reply.content)
        return reply.json()

    def test_ai_generate_download_reedit_cleanup(self):
        from io import BytesIO
        from zipfile import ZipFile
        from openpyxl import load_workbook
        root = self.private_storage()
        self.create(task('na', prompt='请用三条简明要点回答，并输出给我一个xlsx文件'), task('nb', 'na', prompt='修改上游文件'))
        cases = [{'name': '计划.xlsx', 'sheets': [{'name': '任务', 'rows': [['目标'], ['预算']]},
                                               {'name': '明细', 'rows': [['2']]}]},
                 {'name': '改后.xlsx', 'source': 1, 'edits': [{'sheet': '任务', 'cell': 'A2', 'value': '范围'}]}]

        def generated(p, k, payload):
            task = json.loads(payload['messages'][-1]['content'])
            index = int(task['当前任务'] == 'nb')
            if index:
                self.assertIn('预算', task['前置结果'][0]['文件'][0]['文字'])
            return completion(json.dumps({'summary': '摘要', 'files': [cases[index]]}))

        self.request.side_effect = generated
        states = self.execute()['nodes']
        self.assertEqual(states['nb']['status'], 'done', states)
        urls = [self.url+'files/'+states[n]['files'][0]['id']+'/' for n in ('na', 'nb')]
        for path, value in zip(urls, ['预算', '范围']):
            pages = self.client.get(path+'?preview=1').json()['pages']
            self.assertEqual([p['name'] for p in pages], ['任务', '明细'])
            self.assertEqual(pages[0]['rows'][1], [value])
            self.assertEqual(load_workbook(BytesIO(b''.join(self.client.get(path).streaming_content))).active['A2'].value, value)
        with ZipFile(BytesIO(b''.join(self.client.get(self.url+'bundle/').streaming_content))) as archive:
            self.assertEqual(len(archive.namelist()), 2)
        self.client.force_login(self.admin)
        for suffix in ('files/'+states['na']['files'][0]['id']+'/', 'bundle/'):
            self.assertEqual(self.client.get(self.url+suffix).status_code, 404)
        self.client.force_login(self.owner)
        with self.captureOnCommitCallbacks(execute=True):
            self.act('reset_node', node='na')
        self.assertFalse(any(p.is_file() for p in root.rglob('*')))

    def test_original_copy_isolation_and_file_approval(self):
        self.private_storage()
        self.create(task('na', prompt='修改附件'), mode='review')
        first = self.attach('项目.txt', b'Original')
        ref = first['graph']['nodes'][0]['files'][0]
        self.request.return_value = completion(json.dumps({'summary': '完成', 'files': [
            {'source': 1, 'name': '修改.txt', 'edits': [{'old': 'Original', 'new': 'Updated'}]}]}))
        review = self.execute()['nodes']['na']
        self.assertEqual(review['status'], 'review')
        self.assertEqual(b''.join(self.client.get(self.url+'files/'+ref['id']+'/').streaming_content), b'Original')
        changed = self.attach('替换.md', b'# test', True, review['files'][0]['id'])
        file = changed['progress']['nodes']['na']['files'][0]
        saved = self.act('approve', node='na', text='最终')
        self.assertEqual(saved['progress']['nodes']['na']['files'], [file])
        self.attach('非法.txt', b'x', True, status=400)
        self.client.force_login(self.other)
        self.post(MAPS, {'title': '他人附件', 'graph': first['graph']}, 400)
        self.client.force_login(self.owner)
        copy = self.post(MAPS, {'title': '副本', 'graph': first['graph']}, 201)
        clone = copy['graph']['nodes'][0]['files'][0]
        self.assertNotEqual(clone['id'], ref['id'])
        with self.captureOnCommitCallbacks(execute=True):
            self.act('delete')
        self.assertEqual(b''.join(self.client.get(MAPS+copy['id']+'/files/'+clone['id']+'/').streaming_content), b'Original')

    def test_invalid_file_retry_once_and_text_only(self):
        self.create(task('na', delivery='xlsx'), task('nb', 'na'))
        self.request.side_effect = [completion('保留摘要'), completion('无效')]
        state = self.execute()['nodes']
        self.assertEqual(set(state), {'na'})
        self.assertEqual(state['na']['tokens'], 22)
        self.assertEqual(state['na']['text'], '保留摘要')
        self.assertIn('warning', state['na'])
        self.assertEqual(state['na']['status'], 'review')
        self.create(task('na', delivery='text', prompt='输出 xlsx 文件'))
        self.request.side_effect = [completion('文字')]
        self.assertEqual(self.execute()['nodes']['na']['text'], '文字')

    def test_manual_upload_and_quota(self):
        self.private_storage()
        self.create(task('na', provider='manual'))
        self.execute()
        for i in range(5):
            self.attach('同名.txt', b'a', True)
        self.attach('更多.txt', b'b', True, status=400)
        saved = self.act('approve', node='na', text='完成')
        self.assertEqual(len(saved['progress']['nodes']['na']['files']), 5)

    def test_provider_probe_exposes_only_usage_and_safe_errors(self):
        probe = {'key': KEY, 'model': 'demo', 'provider': 'deepseek'}
        self.request.return_value = completion('回显' + KEY)
        self.assertEqual(self.post(TEST, probe), {'ok': True, 'tokens': 11})
        self.request.side_effect = agents.AgentError(agents.FAILURES[401])
        self.assertEqual(self.post(TEST, probe, 400)['message'], agents.FAILURES[401])
        self.request.reset_mock()
        self.post(TEST, {**probe, 'provider': 'https://invalid.test'}, 400)
        self.post(TEST, {**probe, 'key': 'bad'}, 400)
        self.request.assert_not_called()

    def test_probe_throttle_is_per_account_and_limits_paid_calls(self):
        probe = {'key': KEY, 'model': 'demo', 'provider': 'deepseek'}
        for _ in range(8):
            self.post(TEST, probe)
        self.post(TEST, probe, 429)
        self.assertEqual(self.request.call_count, 8)
        self.client.force_login(self.other)
        self.post(TEST, probe)
        self.assertEqual(self.request.call_count, 9)


class ProviderTests(SimpleTestCase):
    def setUp(self):
        self.enterContext(patch('socket.create_connection', side_effect=AssertionError('禁止联网')))
        self.enterContext(patch.object(agents.ssl, 'create_default_context'))
        self.connect = self.enterContext(patch.object(agents.http.client, 'HTTPSConnection'))
        self.conn = self.connect.return_value
        self.response = self.conn.getresponse.return_value
        self.response.status = 200

    def reply(self, data):
        self.response.read1.side_effect = [json.dumps(data).encode(), b'']

    def test_supported_adapters_use_fixed_host_and_redact_keys(self):
        for provider, (_, url, model) in agents.PROVIDERS.items():
            with self.subTest(provider=provider):
                claude = provider == 'anthropic'
                result = {'content': [{'type': 'text', 'text': KEY}], 'stop_reason': 'end_turn',
                          'usage': {'input_tokens': 5, 'output_tokens': 6}} if claude else completion(KEY)
                self.reply(result)
                output = agents.complete(provider, model, KEY, '输入')
                self.assertEqual(output, {'text': '[密钥已隐藏]', 'tokens': 11})
                method, path, body, headers = self.conn.request.call_args.args
                self.assertEqual(method, 'POST')
                self.assertEqual('https://' + self.connect.call_args.args[0] + path,
                                 url + ('/messages' if claude else '/chat/completions'))
                self.assertIn(KEY, headers['x-api-key' if claude else 'Authorization'])
                self.assertNotIn(KEY.encode(), body)
                data = json.loads(body)
                self.assertEqual(data['messages'][-1], {'role': 'user', 'content': '输入'})
                self.assertEqual(data['model'], model)
                self.assertFalse(data['stream'])

    def test_timeout_before_http_can_reconnect_but_no_replay_after_request(self):
        self.reply(completion('ok'))
        self.conn.connect.side_effect = [TimeoutError(), None]
        self.assertEqual(agents.complete('deepseek', 'demo', KEY, '输入')['text'], 'ok')
        self.assertEqual(self.connect.call_count, 2)
        self.conn.request.assert_called_once()
        self.conn.connect.side_effect = None
        self.conn.request.side_effect = TimeoutError()
        with self.assertRaisesRegex(agents.AgentError, '可能已计费'):
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.assertEqual(self.conn.request.call_count, 2)
        self.conn.connect.side_effect = TimeoutError()
        with self.assertRaisesRegex(agents.AgentError, '未发送任务内容'):
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.assertEqual(self.conn.request.call_count, 2)

    def test_provider_rejects_incomplete_malformed_or_oversized_results(self):
        invalid = completion('未完成')
        invalid['choices'][0]['finish_reason'] = 'length'
        for response in (invalid, {}, completion(' '), completion('字' * (agents.MAX_RESULT + 1))):
            self.reply(response)
            with self.assertRaises(agents.AgentError):
                agents.complete('deepseek', 'demo', KEY, '输入')
        self.response.read1.side_effect = [b'x' * (agents.MAX_RESPONSE_BYTES + 1)]
        with self.assertRaises(agents.AgentError):
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.conn.request.side_effect = TimeoutError(KEY)
        with self.assertRaises(agents.AgentError) as caught:
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.assertNotIn(KEY, str(caught.exception))

    def test_thinking_adapters_and_limits(self):
        for vendor, model, level, expected in (
                ('deepseek', 'deepseek-flash', 'off', {'thinking': {'type': 'disabled'}}),
                ('deepseek', 'deepseek-v4-pro', 'low', {'thinking': {'type': 'enabled'}, 'reasoning_effort': 'low'}),
                ('glm', 'glm-5.4', 'max', {'thinking': {'type': 'enabled'}, 'reasoning_effort': 'max'}),
                ('glm', 'glm-5', 'high', {'thinking': {'type': 'enabled'}}),
                ('moonshot', 'kimi-k3.1-pro', 'low', {'reasoning_effort': 'low'}),
                ('gemini', 'gemini-4-neon', 'max', {'reasoning_effort': 'xhigh'}),
                ('gemini', 'gemini-2.5-flash', 'off', {'reasoning_effort': 'none'}),
                ('openai', 'gpt-6.3-astra', 'high', {'reasoning_effort': 'high'}),
                ('openai', 'gpt-6.3-astra', 'max', {'reasoning_effort': 'xhigh'}),
                ('qwen', 'qwen4-max', 'medium', {'enable_thinking': True, 'thinking_budget': 4096}),
                ('anthropic', 'claude-opus-5-6', 'high', {'thinking': {'type': 'adaptive'},
                                                          'output_config': {'effort': 'high'}})):
            with self.subTest(model=model):
                cap = 'max_completion_tokens' if vendor == 'openai' else 'max_tokens'
                self.assertEqual(agents.options(vendor, model, level, 16384), {cap: 16384, **expected})
                self.assertEqual(agents.options(vendor, model), {cap: 16384} if vendor == 'anthropic' else {})
        self.assertEqual(agents.options('glm', 'glm-5.4', test=True)['reasoning_effort'], 'low')
        self.assertGreater(jobs.STALE.total_seconds(), 2 * agents.REQUEST_TIMEOUT)
        self.reply(completion('文' * 60000))
        self.assertEqual(len(agents.complete('openai', 'gpt-6.2-sol', KEY, '输入', max_tokens=65536)['text']), 60000)

    def test_claude_visible_blocks_only(self):
        self.reply({'content': [{'type': 'thinking', 'thinking': KEY + '草案', 'signature': 'secret'},
                                {'type': 'redacted_thinking', 'data': 'opaque'},
                                {'type': 'text', 'text': '完成'}], 'stop_reason': 'end_turn'})
        self.assertEqual(agents.complete('anthropic', 'claude-haiku-5-5', KEY, '输入'),
                         {'text': '完成', 'reasoning': '[密钥已隐藏]草案', 'tokens': 0})

    def test_redirects_are_not_followed(self):
        self.response.status = 302
        with self.assertRaises(agents.AgentError):
            agents.complete('openai', 'demo', KEY, '输入')
        self.connect.assert_called_once()
        self.response.read1.assert_not_called()
        self.conn.close.assert_called_once()
