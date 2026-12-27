"""Regression checks for process boundaries, private file delivery and revision state."""
import base64
import hashlib
import io
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

from django.http import FileResponse, Http404
from django.test import RequestFactory, SimpleTestCase, override_settings

from . import runtime_workers, invoice_jobs
from .file_offload import offload, PREFIX
from .site_delivery import read_site_delivery, installer_bytes, Payload, media_response


class RuntimeTests(SimpleTestCase):
    def test_worker_activation_and_limits(self):
        with patch.dict(os.environ, XYCABIN_WEB_THREADS='8', XYCABIN_JOB_MODE='process'):
            self.assertEqual(runtime_workers.web_threads(), 8)
            with patch.object(runtime_workers, '_start') as start, patch.object(invoice_jobs, '_worker', None):
                with runtime_workers.background():
                    invoice_jobs.wake()
                    self.assertIsNone(invoice_jobs._worker)
                    self.assertTrue(runtime_workers.managed())
                self.assertFalse(runtime_workers.managed())
                self.assertEqual([c.args[0] for c in start.call_args_list], ['invoice','cleanup'])
                self.assertEqual(start.return_value.stdin.close.call_count, 2)
            os.environ['XYCABIN_WEB_THREADS']='33'
            with self.assertRaises(ValueError):
                runtime_workers.web_threads()
            os.environ['XYCABIN_JOB_MODE']='invalid'
            with self.assertRaises(ValueError):
                runtime_workers.job_mode()

    def test_legacy_fallback(self):
        with patch.dict(os.environ, XYCABIN_JOB_MODE='thread'), patch('xyserver.recycle.start_cleanup') as legacy:
            with runtime_workers.background():
                self.assertFalse(runtime_workers.managed())
            legacy.return_value.set.assert_called_once()

    def test_installers_read_on_demand_without_revision_mix(self):
        with TemporaryDirectory() as tmp:
            page = Path(tmp) / 'page.html'
            raw = b'MZ' + os.urandom(9000)
            entry = {'base64': base64.b64encode(raw).decode(), 'sha256': hashlib.sha256(raw).hexdigest()}
            section = json.dumps({'packages': {'excel': entry}})
            page.write_bytes(('测试\r\n<script id="installer-assets" type="application/json">'+section+'</script>').encode())
            _, packages, _, _ = read_site_delivery(page, 1, page.stat().st_size)
            stored = packages['excel']
            self.assertIsInstance(stored['base64'], Payload)
            self.assertEqual(installer_bytes(stored), raw)
            page.write_bytes(b'changed')
            with self.assertRaises(Http404):
                installer_bytes(stored)
            self.assertEqual(installer_bytes({'base64':'TVo='}),b'MZ')


class OffloadTests(SimpleTestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.enterContext(override_settings(RUNTIME_ROOT=self.root))
        self.token = 'a'*64
        self.enterContext(patch.dict(os.environ, XYCABIN_ACCEL_TOKEN=self.token))
        self.request = RequestFactory().get('/test', HTTP_X_CABIN_PROXY=self.token)
        self.request.user = SimpleNamespace(is_authenticated=True)
        self.path = self.root/'learning'/('b'*32+'.blob')
        self.path.parent.mkdir()
        self.path.write_bytes(b'1234567890')

    def response(self, path=None):
        r = FileResponse((path or self.path).open('rb'), as_attachment=True, filename='资料.pdf')
        self.addCleanup(r.close)
        offload(self.request, r)
        return r

    def test_approved_whole_file(self):
        response = self.response()
        self.assertEqual(response['X-Accel-Redirect'], PREFIX+'learning/'+self.path.name)
        self.assertIn('attachment', response['Content-Disposition'])
        self.assertNotIn('Content-Length',response)
        self.assertIsNone(response.file_to_stream)
        self.assertEqual(b''.join(response.streaming_content),b'')

    def test_no_offload_for_other_paths_tokens_or_sessions(self):
        private = self.root/self.path.name
        private.write_bytes(b'keep')
        self.assertNotIn('X-Accel-Redirect',self.response(private))
        self.request.user.is_authenticated = False
        self.assertNotIn('X-Accel-Redirect',self.response())
        self.request.user.is_authenticated = True
        for value in ('','x'*64):
            os.environ['XYCABIN_ACCEL_TOKEN'] = value
            r=self.response()
            self.assertNotIn('X-Accel-Redirect',r)
            self.assertEqual(b''.join(r.streaming_content),b'1234567890')

    def test_in_memory_range_and_id3_streams(self):
        stream = FileResponse(io.BytesIO(b'zip'))
        self.addCleanup(stream.close)
        offload(self.request,stream)
        self.assertNotIn('X-Accel-Redirect',stream)
        for offset, header, expected in [(2,'',b'34567890'),(0,'bytes=1-3',b'234'),(2,'bytes=0-2',b'345')]:
            req = RequestFactory().get('/', HTTP_X_CABIN_PROXY=self.token, HTTP_RANGE=header)
            req.user=self.request.user
            r=media_response(req,self.path,'audio/mpeg',offset)
            offload(req,r)
            self.assertNotIn('X-Accel-Redirect',r)
            self.assertEqual(b''.join(r.streaming_content),expected)
            r.close()
