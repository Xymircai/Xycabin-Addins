"""Account lists, capability templates and two-stage changes."""
from datetime import timedelta
from uuid import uuid4

from django.contrib.auth.password_validation import validate_password
from django.core import signing
from django.core.exceptions import PermissionDenied, ValidationError
from django.core.paginator import Paginator
from django.db import transaction, connection
from django.db.models import Case, IntegerField, Q, Value, When
from django.db.models.functions import Lower
from django.http import JsonResponse
from django.utils import timezone
from django.utils.crypto import salted_hmac

from .authority import CAPS, can, checked, rights
from .models import AuditEvent, SiteSettings, User
from .project_jobs import interrupt_owner
from .services import read_json, text, user_data


def require(actor, key):
    if not can(actor, key):
        raise PermissionDenied


def event(actor, action, target):
    AuditEvent.objects.create(actor=actor, action='console.' + action, target=str(target)[:100])


def lock_actor(request):
    # All account mutations acquire the same lock order, even across admin sessions.
    if connection.vendor == 'sqlite':
        User.objects.filter(pk=-1).update(session_epoch=0)
    staff = list(User.objects.select_for_update().filter(is_staff=True, is_active=True).order_by('pk'))
    actor = next((u for u in staff if u.pk == request.user.pk), None)
    if not actor or actor.get_session_auth_hash() != request.user.get_session_auth_hash():
        raise PermissionDenied
    require(actor, 'users')
    return actor


def retention():
    row = SiteSettings.objects.filter(key='account_retention').first()
    return row.data['days'] if row else 30


def cutoff():
    return timezone.now() - timedelta(days=retention())


@transaction.atomic
def expire_accounts():
    rows = User.objects.select_for_update().filter(removed_at__lte=cutoff(), is_superuser=False)
    expired = list(rows.values_list('pk', flat=True))
    if expired:
        User.objects.filter(pk__in=expired, removed_at__lte=cutoff()).delete()
        event(None, 'expired', len(expired))
    return len(expired)


def visible(actor, trash=False):
    managed = Q(is_superuser=False)
    if actor.is_superuser:
        managed |= Q(is_superuser=True, pk=actor.pk)
    rows = User.objects.filter(managed, removed_at__isnull=not trash)
    if trash:
        require(actor, 'restore')
        rows = rows.filter(removed_at__gt=cutoff())
    return rows


def filtered(actor, query):
    trash = query.get('trash') == '1'
    rows = visible(actor, trash)
    status = query.get('registration')
    if status:
        if status not in User.RegistrationStatus.values:
            raise ValidationError('请选择有效的审核状态')
        rows = rows.filter(registration_status=status)
    if query.get('notification') == 'unsent':
        rows = rows.filter(registration_status='approved', registration_reviewed_at__isnull=False,
                           is_active=True, approval_email_sent_at__isnull=True)
    if query.get('role') in ('admin', 'user'):
        rows = rows.filter(is_staff=query['role'] == 'admin')
    if query.get('active') in ('1', '0'):
        rows = rows.filter(is_active=query['active'] == '1')
    if query.get('active') == 'pending':
        rows = rows.filter(activation_due__isnull=False)
    q = query.get('q', '').strip()[:150]
    if q:
        rows = rows.filter(Q(username__icontains=q) | Q(email__icontains=q))
    sort = query.get('sort', '').strip()
    direction = query.get('direction', 'asc').strip()
    if direction not in ('asc', 'desc'):
        raise ValidationError('请选择有效的排序方式')
    if not sort:
        if trash:
            return rows.order_by('-removed_at', '-pk')
        sort, direction = 'role', 'desc'
    prefix = '-' if direction == 'desc' else ''
    if sort == 'account':
        return rows.annotate(account_sort=Lower('username'), email_sort=Lower('email')).order_by(
            prefix + 'account_sort', prefix + 'email_sort', 'pk')
    if sort == 'role':
        return rows.annotate(role_rank=Case(
            When(is_superuser=True, then=Value(3)),
            When(is_staff=True, then=Value(2)),
            default=Value(1),
            output_field=IntegerField(),
        )).order_by(prefix + 'role_rank', 'pk')
    if sort == 'state':
        return rows.annotate(state_rank=Case(
            When(registration_status=User.RegistrationStatus.REJECTED, then=Value(1)),
            When(registration_status=User.RegistrationStatus.PENDING, then=Value(2)),
            When(is_active=False, then=Value(3)),
            When(activation_due__isnull=False, then=Value(4)),
            default=Value(5),
            output_field=IntegerField(),
        )).order_by(prefix + 'state_rank', 'pk')
    if sort == 'date':
        field = 'removed_at' if trash else 'date_joined'
        return rows.order_by(prefix + field, prefix + 'pk')
    raise ValidationError('请选择有效的排序方式')


def listed(request):
    actor, query = request.user, request.GET
    rows = filtered(actor, query)
    if query.get('ids') == '1':
        return JsonResponse({'ids': list(rows.values_list('pk', flat=True))})
    days = retention()
    page = Paginator(rows, 25).get_page(query.get('page', 1))
    items = []
    for row in page:
        detail = user_data(row)
        if not actor.is_superuser:
            detail.pop('permissions', None)
        else:
            detail['project_access'] = row.project_access
            if row.is_staff and not row.is_superuser:
                detail['permissions'] = sorted(rights_for_history(row))
            detail.update(source=row.grant_source, previous=row.previous_grant)
        if row.removed_at:
            detail.update(removed_by=row.removed_by, expires=(row.removed_at+timedelta(days=days)).isoformat(),
                          removed=row.removed_at.isoformat())
        items.append(detail)
    return JsonResponse({'items': items, 'total': page.paginator.count, 'page': page.number,
                         'days': days, 'page_count': page.paginator.num_pages})


def templates():
    row = SiteSettings.objects.filter(key='grant_templates').first()
    return row.data if row else {}


def assign(user, data):
    keys = checked(data.get('permissions', []))
    name = data.get('template', '')
    if not isinstance(name, str):
        raise ValidationError('模板名称无效')
    if name:
        base = templates().get(name)
        if base is None or base != data.get('base'):
            raise ValidationError('模板已变更，请重新选择')
        user.grant_source = {'name': name, 'base': base,
                             'add': sorted(set(keys)-set(base)), 'remove': sorted(set(base)-set(keys))}
    else:
        user.grant_source = {}
    user.grants = keys
    user.project_access = False


def archive(user):
    user.project_access = False
    if user.is_staff:
        interrupt_owner(user)
        user.previous_grant = {'permissions': sorted(rights_for_history(user)), 'source': user.grant_source,
                               'at': timezone.now().isoformat()}
        user.grant_source, user.grants = {}, []


def rights_for_history(user):
    return set(user.grants or []) & CAPS.keys()


def disable(user):
    interrupt_owner(user)
    user.is_active = False
    user.session_epoch += 1


def remove(user, actor):
    archive(user)
    user.removed_at, user.removed_by = timezone.now(), actor.username
    disable(user)


def preview_token(actor, payload):
    return signing.dumps([actor.pk, uuid4().hex, payload], salt='console-preview', compress=True)


def unpack(actor, token):
    try:
        owner, key, payload = signing.loads(token, salt='console-preview', max_age=600)
    except (signing.BadSignature, TypeError, ValueError, AttributeError):
        raise ValidationError('预览无效或已过期，请重新预览')
    if owner != actor.pk:
        raise PermissionDenied
    if AuditEvent.objects.filter(action='console.committed', target=key).exists():
        raise ValidationError('该预览已执行，请刷新列表')
    return key, payload


def fingerprint(row):
    values = (row.pk, row.username, row.email, row.is_staff, row.is_superuser, row.is_active,
              row.registration_status, row.removed_at, row.session_epoch, row.password,
              row.grants, row.grant_source, row.activation_due, row.project_access)
    return salted_hmac('account-version', repr(values), algorithm='sha256').hexdigest()[:32]


def ids_of(data):
    ids = data.get('ids')
    if not isinstance(ids, list) or not 1 <= len(ids) <= 10000 or any(
            type(i) is not int or not 0 < i < 2**63 for i in ids):
        raise ValidationError('请选择 1–10000 个账号')
    return sorted(set(ids))


def exclusion(actor, user, action, name):
    if not user:
        return '不在可管理范围'
    if user.pk == actor.pk or user.is_superuser:
        return '受保护账号'
    if user.is_staff and not actor.is_superuser:
        return '不能管理同级管理员'
    if action in ('restore', 'purge', 'delete'):
        return ''
    if user.registration_status != 'approved':
        return '尚未通过注册审核'
    if action in ('enable', 'disable') and user.is_active == (action == 'enable'):
        return '状态相同'
    if action in ('promote', 'demote') and user.is_staff == (action == 'promote'):
        return '角色相同'
    if action == 'sync' and (not user.is_staff or user.grant_source.get('name') != name):
        return '未应用所选模板'
    if action in ('promote', 'sync') and user.activation_due:
        return '尚未激活'
    if action == 'temporary' and not user.activation_due:
        return '仅限待激活用户'
    return ''


def validate_account_password(actor, password):
    """Only an acting superuser in account management can skip the new password policy."""
    if not isinstance(password, str) or not password:
        raise ValidationError({'password': '请填写密码'})
    if not actor.is_superuser:
        try:
            validate_password(password)
        except ValidationError as error:
            raise ValidationError({'password': error.messages}) from error


def temporary(user, password, *, actor):
    validate_account_password(actor, password)
    user.set_password(password)
    user.activation_due = timezone.now() + timedelta(days=7)
    user.email_verified = False


def check_action(actor, action, count):
    if count > 1:
        require(actor, 'bulk')
    if action in ('promote', 'demote', 'sync'):
        if not actor.is_superuser:
            raise PermissionDenied
    else:
        require(actor, {'enable': 'state', 'disable': 'state', 'temporary': 'password'}.get(action, action))
        if action == 'purge':
            require(actor, 'restore')


@transaction.atomic
def change(request):
    actor, data = lock_actor(request), read_json(request)
    action = text(data, 'action', 30)
    if action == 'retention':
        require(actor, 'retention')
        days = data.get('days')
        if type(days) is not int or not 1 <= days <= 3650:
            raise ValidationError('保留期限应为 1–3650 天')
        SiteSettings.objects.update_or_create(key='account_retention', defaults={'data': {'days': days}})
        event(actor, 'retention', days)
        return JsonResponse({'days': days})
    if action == 'template':
        if not actor.is_superuser:
            raise PermissionDenied
        name, saved = text(data, 'name', 40), templates()
        if saved.get(name) != data.get('base'):
            raise ValidationError('模板已更新或重名，请刷新')
        saved[name] = checked(data.get('permissions'))
        SiteSettings.objects.update_or_create(key='grant_templates', defaults={'data': saved})
        event(actor, 'template', name)
        return JsonResponse({'templates': saved})
    if action not in ('enable','disable','delete','restore','purge','promote','demote','sync','temporary'):
        raise ValidationError('未知批量操作')
    trash = action in ('restore','purge')
    commit = 'token' in data
    if commit:
        key, plan = unpack(actor, data['token'])
        if plan['action'] != action:
            raise ValidationError('操作与预览不一致')
        ids = [r['id'] for r in plan['rows']]
        name = plan['template']
    else:
        ids, name = ids_of(data), text(data, 'template', 40, False)
    check_action(actor, action, len(ids))
    users = visible(actor, trash).select_for_update().in_bulk(ids)
    base = templates().get(name) if name else None
    if action == 'sync' and base is None:
        raise ValidationError('请选择自定义模板')
    if not commit:
        rows = []
        for identity in ids:
            user = users.get(identity)
            reason = exclusion(actor, user, action, name)
            row = {'id': identity, 'name': user.username if user else '不可见', 'reason': reason}
            if not reason:
                row['version'] = fingerprint(user)
                if action in ('promote', 'sync'):
                    source = user.grant_source if action == 'sync' else {}
                    target = (set(base or []) | set(source.get('add', []))) - set(source.get('remove', []))
                    row.update(permissions=checked(list(target)), added=sorted(target-rights_for_history(user)),
                               removed=sorted(rights_for_history(user)-target))
            rows.append(row)
        plan = {'action': action, 'rows': rows, 'template': name, 'base': base}
        return JsonResponse({'rows': rows, 'token': preview_token(actor, plan)})
    if base != plan['base']:
        raise ValidationError('模板已变更，请重新预览')
    ready, skipped, changes = [], [], []
    for row in plan['rows']:
        user = users.get(row['id'])
        if row['reason']:
            skipped.append(row)
        elif exclusion(actor, user, action, name) or fingerprint(user) != row['version']:
            changes.append({'id': row['id'], 'name': row['name'], 'reason': '状态或权限已变更'})
        else:
            ready.append((user, row))
    if changes and action not in ('enable','disable'):
        return JsonResponse({'message': '名单已变更，未执行。请重新预览 ' + '、'.join(r['name'] for r in changes),
                             'changed': changes}, status=409)
    for user, row in ready:
        if action == 'purge':
            user.delete()
        else:
            if action == 'delete':
                remove(user, actor)
            elif action == 'restore':
                user.removed_by, user.removed_at, user.is_staff, user.is_active = '', None, False, False
            elif action == 'demote':
                archive(user)
                user.is_staff = False
            elif action in ('promote', 'sync'):
                user.is_staff = True
                if action == 'sync':
                    user.grants = row['permissions']
                    user.grant_source['base'] = base
                else:
                    assign(user, {**row, 'template': name, 'base': base})
            elif action == 'temporary':
                temporary(user, data.get('password'), actor=actor)
            elif action == 'disable':
                disable(user)
            else:
                user.is_active = True
            user.save()
        event(actor, action, row['id'])
    event(actor, 'committed', key)
    return JsonResponse({'done': len(ready), 'skipped': skipped + changes, 'failed': 0})


def matrix(request):
    if not request.user.is_superuser:
        raise PermissionDenied
    # Other owners stay out of the editable account directory and bulk actions.
    peers = User.objects.filter(is_superuser=True, removed_at=None).exclude(pk=request.user.pk)
    return JsonResponse({'labels': CAPS, 'templates': templates(),
                         'device_owners': list(peers.order_by('username_key').values('id', 'username')),
                         'presets': {'账号协管': ['users','email','state','approve','bulk'],
                                     '内容编辑': ['resources','navigation','rules','review'],
                                     '音乐编辑': ['music'], '访问分析': ['visits']}})
