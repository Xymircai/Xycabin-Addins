"""Superuser-only bridge to an independently installed, local Unix socket."""
from contextlib import ExitStack
import hashlib
import io
import json
import socket

from django.core.exceptions import PermissionDenied, ValidationError
from django.http import JsonResponse, HttpResponse, StreamingHttpResponse
from django.utils.http import content_disposition_header
from PIL import Image

from . import resource_index
from .models import Resource, SiteSettings
from .services import BRAND_NAME, read_json
from .views import audit, endpoint

ADDRESS = '/run/auditcabin-desk/files.sock'
MIB = 1024**2
OPS = resource_index.OPS | {'list', 'summary', 'large', 'held', 'skipped', 'unlock', 'lock', 'upload', 'mkdir',
       'move', 'trash', 'restore', 'purge', 'preview', 'download', 'zip', 'digest'}


def exchange(stack, data, upload):
    if not hasattr(socket,'AF_UNIX'):
        raise FileNotFoundError
    channel = stack.enter_context(socket.socket(socket.AF_UNIX, socket.SOCK_STREAM))
    channel.settimeout(120)
    channel.connect(ADDRESS)
    header = json.dumps(data, separators=(',', ':')).encode() + b'\n'
    if len(header) > 256*1024:
        raise ValidationError('请缩小本次选择范围')
    channel.sendall(header)
    if upload:
        try:
            for chunk in upload.chunks():
                channel.sendall(chunk)
        except BrokenPipeError:
            pass  # Read the explicit refusal if the broker already responded.
    reader = stack.enter_context(channel.makefile('rb'))
    line = reader.readline(4*MIB)
    if not line.endswith(b'\n'):
        raise OSError('Incomplete response')
    return json.loads(line), reader


def references(path, digest):
    # Counts are conservative hints. Neither paths nor hashes prove the absence
    # of external references (mirrors, manifests, cached or historic releases).
    result = {}
    for model in (Resource, SiteSettings):
        rows = model.objects.values_list('data', flat=True).iterator(chunk_size=100)
        hits = 0
        for data in rows:
            value = json.dumps(data, ensure_ascii=False)
            if digest in value or path in value or path.removeprefix('/var/lib/auditcabin/') in value:
                hits += 1
        result[model.__name__] = hits
    return result


def preview(content):
    try:
        with Image.open(io.BytesIO(content), formats=('PNG','JPEG','WEBP','GIF')) as image:
            if image.width * image.height > 16000000:
                raise ValidationError('图片分辨率过大，请下载查看')
            image.thumbnail((1600,1600))
            out = io.BytesIO()
            image.convert('RGBA').save(out, format='PNG')
            return HttpResponse(out.getvalue(),content_type='image/png')
    except (OSError, Image.DecompressionBombError, ValueError):
        pass
    if len(content) <= MIB and b'\0' not in content:
        try:
            return HttpResponse(content.decode('utf-8-sig'),content_type='text/plain; charset=utf-8')
        except UnicodeDecodeError:
            pass
    raise ValidationError('仅支持 1 MiB 内 UTF-8 文本及 8 MiB 内的常用图片')


class Download:
    def __init__(self, stack, reader, size):
        self.stack, self.reader, self.size = stack, reader, size

    def __iter__(self):
        try:
            while self.size:
                chunk = self.reader.read(min(256*1024,self.size))
                if not chunk:
                    raise OSError('文件传输中断')
                self.size -= len(chunk)
                yield chunk
        finally:
            self.close()

    def close(self):
        self.stack.close()


@endpoint(['POST'], administrator=True)
def desk(request):
    if not request.user.is_superuser or not request.user.is_active:
        raise PermissionDenied
    upload = None
    if request.content_type == 'multipart/form-data':
        upload = request.FILES.get('file')
        if upload is None or upload.size > 200*MIB:
            raise ValidationError('每次一个文件，最大 200 MiB')
        data = dict(request.POST.items(), op='upload', size=upload.size)
    else:
        data = read_json(request)
        if data.get('op')=='upload':
            raise ValidationError('请选择文件')
    op = data.get('op')
    if not isinstance(op, str) or op not in OPS or not isinstance(data.get('path',''), str):
        raise ValidationError('文件操作无效')
    session = request.session.session_key
    if not session:
        raise PermissionDenied
    data['actor'] = str(request.user.pk)+':'+hashlib.sha256(session.encode()).hexdigest()
    if op in resource_index.OPS:
        try:
            response = resource_index.respond(data, preview, user=request.user)
            if op == 'index_delete':
                deleted = json.loads(response.content)
                target = (f"{deleted['slug']}/{deleted['name']}" if deleted.get('deleted_count', 1) == 1
                          else f"{deleted['deleted_count']} 个未上架旧包（释放 {deleted['freed_bytes']} 字节）")
                audit(request, 'server.files.index_delete', target[:100])
            elif op == 'index_delete_release':
                deleted = json.loads(response.content)
                audit(request, 'server.files.index_delete_release', f"{deleted['slug']}/{deleted['version']}"[:100])
            elif op != 'index':
                audit(request, 'server.files.' + op, str(len(data['ids'])) + ' / ' + data['ids'][0])
            response['Cache-Control'] = 'private, no-store'
            response['X-Content-Type-Options'] = 'nosniff'
            response['Content-Security-Policy'] = "default-src 'none'; sandbox"
            return response
        except OSError:
            raise ValidationError('资源已变更或暂时无法访问，请刷新索引。')
    try:
        with ExitStack() as stack:
            reply, body = exchange(stack, data, upload)
            if reply.get('error'):
                raise ValidationError(reply['error'])
            if op not in ('list','summary','large','held','skipped'):
                audit(request,'server.files.'+op,(data.get('path') or op)[:100])
            if op=='digest':
                reply['references']=references(data['path'],reply['sha256'])
            if op=='preview':
                size=reply['size']
                if not 0 <= size <= 8*MIB:
                    raise ValidationError('预览过大')
                raw=body.read(size)
                if len(raw)!=size:
                    raise OSError('Incomplete response')
                response=preview(raw)
            elif op in ('download','zip'):
                stream=Download(stack.pop_all(),body,reply['size'])
                response=StreamingHttpResponse(stream, content_type='application/octet-stream')
                response['Content-Length']=str(reply['size'])
                name = f'{BRAND_NAME}.zip' if op == 'zip' else reply['name']
                response['Content-Disposition']=content_disposition_header(True,name)
            else:
                response=JsonResponse(reply)
            response['Cache-Control']='private, no-store'
            response['X-Content-Type-Options']='nosniff'
            response['Content-Security-Policy']="default-src 'none'; sandbox"
            return response
    except (FileNotFoundError, ConnectionRefusedError):
        return JsonResponse(dict(message='文件服务未连接，请在上海实例完成一次性初始化。',disconnected=True),status=503)
    except (OSError, ValueError):
        return JsonResponse(dict(message='文件服务连接中断，请刷新目录核对操作结果。'),status=502)
