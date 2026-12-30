"""Bounded XLSX import with per-field opt-in and signed, short-lived previews."""
from io import BytesIO
from zipfile import ZipFile
from collections import Counter

from django.core.exceptions import ValidationError
from django.core.validators import validate_email
from django.db import transaction
from django.http import HttpResponse, JsonResponse
from pathlib import Path
import sys

# Online deltas ship pure Python wheels beside this module for offline servers.
# Source installations use requirements-server.txt instead.
for _wheel in ('openpyxl-3.1.5-py2.py3-none-any.whl', 'et_xmlfile-2.0.0-py3-none-any.whl',
               'defusedxml-0.7.1-py2.py3-none-any.whl'):
    _path = Path(__file__).with_name(_wheel)
    if _path.is_file() and str(_path) not in sys.path:
        sys.path.insert(0, str(_path))

from . import console as c
from .models import User
from .services import BRAND_NAME, read_json

HEAD = ['账号编号', '用户名', '邮箱']


def workbook(rows):
    from openpyxl import Workbook
    book = Workbook()
    sheet = book.active
    sheet.title = '用户'
    sheet.freeze_panes = 'A2'
    for col, width in zip('ABC', [16, 28, 42]):
        sheet.column_dimensions[col].width = width
    sheet.append(HEAD)
    for row in rows:
        sheet.append([str(row.pk), row.username, row.email])
        for cell in sheet[sheet.max_row]:
            cell.data_type = 's'
    out = BytesIO()
    book.save(out)
    response = HttpResponse(out.getvalue(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="{BRAND_NAME}-users.xlsx"'
    return response


def read_rows(upload):
    from openpyxl import load_workbook
    if not upload or not upload.name.lower().endswith('.xlsx') or upload.size > 3*1024*1024:
        raise ValidationError('请选择不超过 3 MB 的 .xlsx 文件')
    try:
        with ZipFile(upload) as z:
            if len(z.infolist()) > 200 or sum(i.file_size for i in z.infolist()) > 16*1024*1024:
                raise ValidationError('工作簿解压后过大，请拆分')
        upload.seek(0)
        book = load_workbook(upload, read_only=True, keep_links=False, data_only=False)
        try:
            sheet = book.worksheets[0]
            sheet.reset_dimensions()
            rows = sheet.iter_rows(max_col=4)
            if [v.value for v in next(rows)][:3] != HEAD:
                raise ValidationError('请使用下载的三列模板')
            values = []
            for idx, row in enumerate(rows, 2):
                if idx > 1001:
                    raise ValidationError('请按每批 1000 行以内拆分')
                if any(v.data_type == 'f' for v in row) or row[3].value is not None:
                    raise ValidationError('请移除公式及多余列再导入')
                fields = [str(v.value).strip() if v.value is not None else '' for v in row[:3]]
                if any(fields):
                    if any(len(v)>254 for v in fields):
                        raise ValidationError(f'第 {idx} 行字段过长')
                    values.append((idx, *fields))
            if not values:
                raise ValidationError('工作簿没有数据')
            return values
        finally:
            book.close()
    except ValidationError:
        raise
    except Exception as exc:
        raise ValidationError('工作簿损坏或格式无效，请下载模板后重试') from exc


def preview(actor, rows):
    from .views import clean_username
    names = Counter(v.casefold() for _, _, v, _ in rows)
    emails = Counter(v.lower() for _, _, _, v in rows if v)
    ids = Counter(i for _, i, _, _ in rows if i)
    records = []
    for index, key, username, email in rows:
        email = email.lower()
        name = username.casefold()
        item = {'line':index, 'name':username, 'email':email, 'fields':[], 'reason':''}
        records.append(item)
        try:
            if names[name] > 1 or ids[key] > 1 or emails[email] > 1:
                raise ValidationError('工作表内有重复编号、用户名或邮箱')
            if key and (not key.isascii() or not key.isdigit() or len(key) > 18 or str(int(key)) != key):
                raise ValidationError('编号无效')
            if email:
                validate_email(email)
            row = User.objects.filter(**({'pk':int(key)} if key else {'username_key':name})).first()
            if key and not row:
                raise ValidationError('编号不存在')
            if row and (row.is_superuser or row.pk == actor.pk or (row.is_staff and not actor.is_superuser)):
                raise ValidationError('受保护账号')
            if row and row.removed_at:
                raise ValidationError('账号在回收站中')
            if row and (row.registration_status != 'approved' or row.activation_due):
                raise ValidationError('待审核或未激活')
            if not row or username != row.username:
                clean_username(username)
            others = User.objects.exclude(pk=row.pk if row else None)
            if others.filter(username_key=name).exists() or (email and others.filter(email_key=email).exists()):
                raise ValidationError('用户名或邮箱与其他账号冲突')
            if not row:
                c.require(actor, 'create')
                item.update(fields=['new'], original={})
            else:
                changed = []
                if username != row.username:
                    c.require(actor, 'rename')
                    changed.append('username')
                if email and email != row.email:
                    c.require(actor, 'email')
                    changed.append('email')
                item.update(id=row.pk, version=c.fingerprint(row), original={'username':row.username,'email':row.email},
                            fields=changed, reason='' if changed else '无变化')
        except c.PermissionDenied:
            item['reason'] = '缺少新增或字段编辑权限'
        except ValidationError as exc:
            item['reason'] = '，'.join(exc.messages)
    return JsonResponse({'rows':records, 'token':c.preview_token(actor, {'action':'import','rows':records})})


def commit(request, data):
    actor = request.user
    key, plan = c.unpack(actor, data.get('token'))
    picked = data.get('picked')
    if plan['action'] != 'import' or not isinstance(picked, dict) or not picked:
        raise ValidationError('请选择要导入的数据')
    selected = []
    for item in plan['rows']:
        fields = picked.get(str(item['line']))
        if not fields:
            continue
        if not isinstance(fields, list) or any(k not in item['fields'] for k in fields):
            raise ValidationError('勾选内容与预览不符')
        selected.append((item, fields))
    if len(selected) != len(picked):
        raise ValidationError('选中的行与预览不符')
    # Do expensive password hashing outside the database write lock.
    fresh = {}
    for item, fields in selected:
        if 'new' in fields:
            user = User(username=item['name'], email=item['email'])
            c.temporary(user, data.get('password'), actor=actor)
            fresh[item['line']] = user
    with transaction.atomic():
        actor = c.lock_actor(request)
        c.require(actor, 'import')
        c.require(actor, 'bulk')
        c.unpack(actor, data['token'])
        if fresh:
            # The operator's role may have changed while we hashed the batch.
            c.validate_account_password(actor, data.get('password'))
        for item, fields in selected:
            if 'new' in fields:
                c.require(actor, 'create')
                row = fresh[item['line']]
            else:
                row = c.visible(actor).select_for_update().filter(pk=item['id']).first()
                if not row or c.fingerprint(row) != item['version'] or (row.is_staff and not actor.is_superuser):
                    raise ValidationError(f"第 {item['line']} 行账号已变更，请重新预览")
                if 'username' in fields:
                    c.require(actor, 'rename')
                    row.username = item['name']
                if 'email' in fields:
                    c.require(actor, 'email')
                    row.email, row.email_verified = item['email'], False
            row.save()
            c.event(actor, 'import', row.pk)
        c.event(actor, 'committed', key)
    return JsonResponse({'created':len(fresh), 'updated':len(selected)-len(fresh),
                         'skipped':len(plan['rows'])-len(selected)})


def handle(request):
    actor = request.user
    if request.method == 'GET':
        if 'template' in request.GET:
            c.require(actor, 'import')
            return workbook([])
        c.require(actor, 'export')
        rows = c.filtered(actor, request.GET)
        if 'ids' in request.GET:
            raw = request.GET.get('ids').split(',')
            if any(not i.isascii() or not i.isdigit() or len(i)>18 for i in raw):
                raise ValidationError('账号编号无效')
            rows = rows.filter(pk__in=raw)
        return workbook(rows)
    c.require(actor, 'import')
    c.require(actor, 'bulk')
    if request.content_type == 'multipart/form-data':
        return preview(actor, read_rows(request.FILES.get('file')))
    return commit(request, read_json(request))
