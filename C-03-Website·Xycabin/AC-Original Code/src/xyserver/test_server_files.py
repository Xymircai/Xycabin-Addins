"""Isolated broker contract and real Django access checks, never touching host files."""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from tools.deploy.server_files_service import Desk, MIB
from .models import User, AuditEvent, SiteSettings
from . import server_files


class DeskTest(TestCase):
    def setUp(self):
        self.owner=User.objects.create_user('owner',is_staff=True,is_superuser=True)
        self.staff=User.objects.create_user('staff',is_staff=True,grants=['site','cleanup','operations'])
        self.client.force_login(self.owner)
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root=Path(tmp.name)
        self.base='/data/auditcabin-files'
        self.area=root/self.base[1:]
        self.area.mkdir(parents=True)
        self.state=root/'var/lib/auditcabin-desk'
        self.state.mkdir(parents=True)
        self.desk=Desk(root,self.state)
        def exchange(stack,req,upload):
            try:
                data,stream=self.desk.dispatch(req,upload)
                if stream:
                    stack.callback(stream.close)
                return data,stream
            except (ValueError,OSError):
                return dict(error='refused'),None
        mock=patch.object(server_files,'exchange',exchange)
        mock.start()
        self.addCleanup(mock.stop)

    def call(self,op,status=200,**kwargs):
        response=self.client.post('/api/admin/server-files/',dict(op=op,**kwargs),content_type='application/json')
        self.assertEqual(response.status_code,status)
        return response

    def upload(self,path,body,conflict='skip'):
        return self.client.post('/api/admin/server-files/',dict(file=SimpleUploadedFile('file.txt',body),
            path=path, conflict=conflict, confirm='覆盖并隔离'))

    def test_staff_cannot_call_any_file_action(self):
        self.client.force_login(self.staff)
        for op in server_files.OPS:
            self.call(op,403)
        self.client.logout()
        self.call('summary',401)

    def test_boundaries(self):
        for path in ['/etc/ssh','/sys','/dev','/proc','/run','/etc/shadow','/etc/letsencrypt',
                     '/etc/ssl/private','/var/lib/cloud','/var/lib/auditcabin-desk','/var/lib/private']:
            self.call('list',400,path=path)
        for suffix in ('/.ssh','/.env','/secret.key','/app.pem','/../file','//x','/a\\b','/.env.prod'):
            self.call('mkdir',400,path=self.base+suffix)
        self.call('mkdir',400,path='/bad')
        self.call('unlock',400,confirm='解锁高危区写入',code='fake')
        (self.state/'challenge').write_text('sandbox')
        token=self.call('unlock',confirm='解锁高危区写入',code='sandbox').json()['token']
        self.call('mkdir',path='/protected',token=token)
        self.call('mkdir',400,path='/protected/.ssh',token=token)
        self.call('lock')
        self.call('mkdir',400,path='/protected/next',token=token)

    def test_files(self):
        path=self.base+'/nested/test.txt'
        self.assertEqual(self.upload(path,b'original').status_code,200)
        self.assertTrue(self.upload(path,b'ignored').json()['skipped'])
        self.assertTrue(self.upload(path,b'copy','rename').json()['path'].endswith('(1).txt'))
        held=self.upload(path,b'new','replace').json()['held']
        self.call('restore',400,path=path,id=held)
        items=self.call('list',path=self.base+'/nested').json()['items']
        ref=dict(path=path,version=next(x['version'] for x in items if x['path']==path))
        self.assertEqual(self.call('preview',**ref).content,b'new')
        self.assertEqual(b''.join(self.call('download',**ref).streaming_content),b'new')
        archive=self.call('zip',items=[ref])
        self.assertIn('FinAxis.zip',archive['Content-Disposition'])
        with ZipFile(BytesIO(b''.join(archive.streaming_content))) as z:
            self.assertEqual(z.read(path[1:]),b'new')
        SiteSettings.objects.create(key='demo',data={'path':path})
        self.assertEqual(self.call('digest',**ref).json()['references']['SiteSettings'],1)
        self.call('move',400,dest='/forbidden',**ref)
        self.call('move',dest=self.base+'/new.txt',**ref)
        self.call('restore',id=held,path=path)
        self.assertEqual((self.area/'nested/test.txt').read_bytes(),b'original')
        directory=next(x for x in self.call('list',path=self.base).json()['items'] if x['kind']=='dir')
        params=dict(path=directory['path'],version=directory['version'],confirm='移入隔离区')
        (self.area/'nested/.env').touch()
        self.call('trash',400,**params)
        (self.area/'nested/.env').unlink()
        params['version']=next(x['version'] for x in self.call('list',path=self.base).json()['items'] if x['kind']=='dir')
        ident=self.call('trash',**params).json()['id']
        self.call('purge',400,path=params['path'],id=ident)
        self.call('purge',path=params['path'],id=ident,confirm='永久清除 '+ident[-6:])
        self.assertEqual(self.call('held').json()['count'],0)
        self.assertTrue(AuditEvent.objects.filter(action='server.files.restore').exists())

    def test_scan_and_limits(self):
        for name in ('a','b'):
            (self.area/name).mkdir()
            (self.area/name/'x.exe').write_bytes(b'a'*MIB)
        self.desk.scan_lock.acquire()
        self.desk.scan()
        self.assertEqual(self.call('large',kind='copies').json()['count'],2)
        self.assertTrue(self.call('summary').json()['files']>=2)
        with self.assertRaises(ValueError):
            self.desk.upload(dict(path=self.base+'/large',size=201*MIB,conflict='skip'),BytesIO())
        with self.assertRaises(ValueError):
            self.desk.upload(dict(path=self.base+'/cut',size=100,conflict='skip'),BytesIO(b'cut'))
        self.assertFalse((self.area/'cut').exists())
