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
        cls.owner = User.objects.create_user('planner')
        cls.other = User.objects.create_user('reviewer')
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
        self.assertEqual(self.post(SHORTCUTS, custom)['shortcuts'], custom)
        for invalid in ({}, {**custom, 'child': 'Ctrl+W'}, {**custom, 'child': custom['parallel']}):
            self.post(SHORTCUTS, invalid, 400)
        self.client.force_login(self.owner)
        settings = self.client.get(MAPS).json()
        self.assertEqual(settings['shortcuts'], custom)
        self.assertEqual(settings['defaults'], graph.DEFAULT_SHORTCUTS)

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

    def test_provider_rejects_incomplete_malformed_or_oversized_results(self):
        invalid = completion('未完成')
        invalid['choices'][0]['finish_reason'] = 'length'
        for response in (invalid, {}, completion(' '), completion('字' * 30001)):
            self.reply(response)
            with self.assertRaises(agents.AgentError):
                agents.complete('deepseek', 'demo', KEY, '输入')
        self.response.read1.side_effect = [b'x' * (1024 * 1024 + 1)]
        with self.assertRaises(agents.AgentError):
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.conn.request.side_effect = TimeoutError(KEY)
        with self.assertRaises(agents.AgentError) as caught:
            agents.complete('deepseek', 'demo', KEY, '输入')
        self.assertNotIn(KEY, str(caught.exception))

    def test_redirects_are_not_followed(self):
        self.response.status = 302
        with self.assertRaises(agents.AgentError):
            agents.complete('openai', 'demo', KEY, '输入')
        self.connect.assert_called_once()
        self.response.read1.assert_not_called()
        self.conn.close.assert_called_once()
