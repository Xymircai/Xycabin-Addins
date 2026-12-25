from .authority import can
"""Visibility and password inheritance for website downloads."""

from collections import defaultdict, deque
from time import time

from django.contrib.auth.hashers import check_password, make_password
from django.core.exceptions import ValidationError
from django.db import transaction
from django.db.models import Q
from django.http import JsonResponse
from django.utils.crypto import salted_hmac

from .models import DownloadPolicy, LearningItem, Resource, User, WelcomeDownload

AUDIENCES = DownloadPolicy.Audience
POLICY_MODELS = {'learning': LearningItem, 'resource': Resource, 'welcome': WelcomeDownload}
UNLOCK_TIMEOUT = 15 * 60
SESSION_KEY = 'cabin_download_unlocks'


def authenticated(user):
    return user is not None and user.is_authenticated


def visible_rows(rows, user):
    if authenticated(user) and can(user, 'access'):
        return rows
    allowed = Q(audience=AUDIENCES.ALL)
    if authenticated(user):
        allowed |= Q(audience=AUDIENCES.SELECTED, pk__in=rows.model.objects.filter(
            permitted_users=user).values('pk'))
    return rows.filter(allowed)


def hidden_folders(user, library=None):
    if authenticated(user) and can(user, 'access'):
        return set()
    folders = LearningItem.active().filter(kind=LearningItem.Kind.FOLDER)
    if library:
        folders = folders.filter(library=library)
    denied = set(folders.exclude(pk__in=visible_rows(folders, user).values('pk')).values_list('pk', flat=True))
    if not denied:
        return denied
    children = defaultdict(list)
    for identity, parent in folders.values_list('pk', 'parent_id'):
        children[parent].append(identity)
    queue = deque(denied)
    while queue:
        for child in children[queue.popleft()]:
            if child not in denied:
                denied.add(child)
                queue.append(child)
    return denied


def permitted_learning(rows, user, denied=None):
    if denied is None:
        denied = hidden_folders(user)
    return visible_rows(rows, user).exclude(Q(pk__in=denied) | Q(parent_id__in=denied))


def permitted_resources(rows, user):
    return visible_rows(rows, user).exclude(library_folder_id__in=hidden_folders(user))


def policy_chain(item):
    while item is not None:
        yield item
        if isinstance(item, Resource):
            item = item.library_folder
        elif isinstance(item, LearningItem):
            item = item.parent
        else:
            break


def effective_password(item):
    return next((policy for policy in policy_chain(item) if policy.download_password), None)


def policy_indicators(item, *, parent_indicators=None):
    """Describe configured restrictions without exposing passwords or authorized users."""
    password = bool(item and item.download_password)
    visibility = bool(item and item.audience != AUDIENCES.ALL)
    if parent_indicators is None:
        chain = policy_chain(item)
        next(chain, None)
        inherited_password = inherited_visibility = False
        for parent in chain:
            inherited_password = inherited_password or bool(parent.download_password)
            inherited_visibility = inherited_visibility or parent.audience != AUDIENCES.ALL
    else:
        inherited_password = bool(parent_indicators['download_status'])
        inherited_visibility = bool(parent_indicators['visibility_status'])
    return {
        'download_status': 'direct' if password else 'inherited' if inherited_password else '',
        'visibility_status': 'direct' if visibility else 'inherited' if inherited_visibility else '',
    }


def unlock_key(policy):
    return salted_hmac('auditcabin-download-policy',
                       f'{policy._meta.label_lower}:{policy.pk}:{policy.download_password}').hexdigest()


def locked(request, policy):
    return policy is not None and request.session.get(SESSION_KEY, {}).get(unlock_key(policy), 0) <= int(time())


def require_password(request, item, *, linked=None):
    policy = effective_password(linked) if linked is not None else None
    policy = policy or effective_password(item)
    if locked(request, policy):
        return JsonResponse({'message': '此资源需要下载密码'}, status=423)
    return None


def unlock(request, policy, password):
    if not isinstance(password, str) or not 0 < len(password) <= 128:
        raise ValidationError('请输入下载密码')
    if not check_password(password, policy.download_password):
        return False
    now = int(time())
    existing = {key: expires for key, expires in request.session.get(SESSION_KEY, {}).items() if expires > now}
    request.session[SESSION_KEY] = {**dict(list(existing.items())[-31:]), unlock_key(policy): now + UNLOCK_TIMEOUT}
    return True


def policy_data(item):
    return {'audience': item.audience, 'password_set': bool(item.download_password),
            'users': list(item.permitted_users.order_by('username').values_list('username', flat=True))}


@transaction.atomic
def change_policy(item, fields):
    updates = []
    if 'audience' in fields:
        audience = fields['audience']
        if audience not in AUDIENCES.values:
            raise ValidationError('请选择有效的可见范围')
        names = fields.get('users', [])
        if not isinstance(names, list) or len(names) > 100 or any(
                not isinstance(name, str) or not 0 < len(name.strip()) <= 64 for name in names):
            raise ValidationError('请填写有效的授权账号，最多 100 个')
        names = {name.strip().casefold() for name in names} if audience == AUDIENCES.SELECTED else set()
        selected = list(User.objects.filter(username_key__in=names, is_active=True))
        if len(selected) != len(names) or (audience == AUDIENCES.SELECTED and not selected):
            raise ValidationError('请填写已存在的有效账号')
        item.audience = audience
        item.permitted_users.set(selected)
        updates.append('audience')
    if 'password' in fields:
        password = fields['password']
        if not isinstance(password, str) or len(password) > 128 or any(ord(char) < 32 for char in password):
            raise ValidationError('下载密码须为 1 至 128 个字符，留空可清除密码')
        item.download_password = make_password(password) if password else ''
        updates.append('download_password')
    if not updates:
        raise ValidationError('请选择要更新的设置')
    item.save(update_fields=updates)
