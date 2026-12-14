import base64
import io
import re
from functools import lru_cache, wraps
from pathlib import Path
from uuid import UUID

from django.conf import settings
from django.contrib.auth import authenticate, login, logout, update_session_auth_hash
from django.contrib.auth.password_validation import validate_password
from django.core.exceptions import PermissionDenied, ValidationError
from django.core.paginator import Paginator
from django.core.validators import validate_email
from django.db import IntegrityError, transaction
from django.db.models import Q
from django.http import FileResponse, Http404, HttpResponse, HttpResponseRedirect, JsonResponse, StreamingHttpResponse
from django.middleware.csrf import get_token
from django.utils import timezone
from django.utils.html import json_script
from django.utils.http import content_disposition_header
from django.utils.http import parse_etags
from django.views.decorators.csrf import ensure_csrf_cookie
from django.views.decorators.cache import never_cache

from site_core import TUTORIAL_TYPES, embedded_snapshot, installer_assets, tutorial_files

from .file_manifest import version_manifest
from .learning import (can_manage, insert_item, item_data, item_index, item_name, learning_path,
                       move_item, nested_group_counts, organize_items, parent_folder, preview_type, trail)
from .learning_names import learning_name_sort_key
from .models import AuditEvent, Category, LearningItem, Resource, ResourceGroup, SiteSettings, SiteVisit, SubmissionTutorial, UploadSubmission, User, WelcomeDownload
from .mail_settings import public_profile, save_profile
from .mail_verification import EmailCodeFailure, checked_email, consume_code, send_code, send_reset_code
from .registration_review import send_approval_notice
from . import recycle, visits
from .site_gate import login_page
from .site_startup import online_snapshot, signed_in_shell
from .release_assets import RELEASE_ASSETS, REPOSITORY, mirror_source, registry, release_file, replace_release, sync_release
from .services import (GROUPABLE_CATEGORIES, NAVIGATION_KEY, attachment_url, category_data, consume_captcha, defaults, download_targets,
                       flag, hidden_navigation, installer_channels, managed_resources,
                       issue_captcha, navigation_key, navigation_selection, position, public_site, published_resources, read_json, resource_data, resource_group_data, safe_baidu,
                       safe_download, system_settings, text, throttle, update_resource_downloads, user_data, valid_slug, validate_guides,
                       validate_resource, welcome_download_data, welcome_targets)
from .submissions import (POLICY_KEY, publish_submission, save_submission, store_upload, submission_attachment,
                          submission_data, submission_formats, upload_attachment, upload_categories, upload_filename,
                          validate_submission_formats)
from .tutorial_uploads import delete_tutorials, tutorial_upload_path, validate_tutorial_file


def download_sign_in(request):
    if request.method == 'GET' and request.headers.get('Sec-Fetch-Mode') == 'navigate':
        return HttpResponseRedirect('/?login=download')
    return JsonResponse({'message': '请先登录'}, status=401)


def endpoint(methods, administrator=False, authenticated=False):
    def decorate(fn):
        @wraps(fn)
        def wrapped(request, *args, **kwargs):
            if request.method not in methods:
                return JsonResponse({'message': '不支持此操作'}, status=405)
            if authenticated and not request.user.is_authenticated:
                if request.path.startswith('/downloads/'):
                    return download_sign_in(request)
                return JsonResponse({'message': '请先登录'}, status=401)
            if administrator and (not request.user.is_authenticated or not request.user.is_staff):
                return JsonResponse({'message': '此操作仅限管理员'}, status=403 if request.user.is_authenticated else 401)
            try:
                return fn(request, *args, **kwargs)
            except ValidationError as error:
                errors = {k: '；'.join(v) for k, v in error.message_dict.items()} if hasattr(error, 'message_dict') else {}
                return JsonResponse({'message': '；'.join(error.messages), 'errors': errors}, status=400)
            except IntegrityError:
                return JsonResponse({'message': '账号、邮箱或标识已经存在'}, status=409)
        return wrapped
    return decorate


def csrf_failure(request, reason=''):
    return JsonResponse({'message': '会话校验失败，请刷新页面后重试'}, status=403)


def auth_response(request, status=200):
    return JsonResponse({'user': user_data(request.user) if request.user.is_authenticated else None,
                         'csrf_token': get_token(request)}, status=status)


def bootstrap_data(request, packages):
    if request.user.is_authenticated:
        data = public_site(packages)
    else:
        config = system_settings()
        data = {key: config[key] for key in ('registration_enabled', 'email_verification_enabled')}
    return {'public': data, 'user': user_data(request.user) if request.user.is_authenticated else None,
            'csrf_token': get_token(request)}


@never_cache
@ensure_csrf_cookie
@endpoint(['GET'])
def bootstrap(request):
    _, packages = site_delivery() if request.user.is_authenticated else (None, {})
    return JsonResponse(bootstrap_data(request, packages))


@ensure_csrf_cookie
@endpoint(['GET'])
def session(request):
    return auth_response(request)


@endpoint(['GET'])
def captcha(request):
    purpose = request.GET.get('purpose', '')
    if purpose not in ('register', 'login', 'reset'):
        raise ValidationError('验证码用途无效')
    if not throttle(request, 'captcha', 90, 60):
        return JsonResponse({'message': '换图过于频繁，请稍后重试'}, status=429)
    return JsonResponse(issue_captcha(request, purpose))


@endpoint(['POST'])
def register(request):
    if not system_settings()['registration_enabled']:
        return JsonResponse({'message': '注册暂未开放'}, status=403)
    if not throttle(request, 'register', 12, 3600):
        return JsonResponse({'message': '注册尝试过于频繁，请稍后重试'}, status=429)
    data = read_json(request)
    consume_captcha(request, 'register', data)
    username = text(data, 'username', 20)
    if not re.fullmatch(r'[A-Za-z0-9_\u3400-\u9fff]{3,20}', username):
        raise ValidationError({'username': '用户名须为 3–20 位中文、字母、数字或下划线'})
    password = data.get('password', '')
    if not isinstance(password, str) or len(password) > 64 or not password.strip():
        raise ValidationError({'password': '密码格式无效'})
    if data.get('confirm') != password:
        raise ValidationError({'confirm': '两次输入的密码不一致'})
    email = text(data, 'email', 254).lower()
    try:
        validate_email(email)
    except ValidationError as error:
        raise ValidationError({'email': error.messages})
    try:
        validate_password(password)
    except ValidationError as error:
        raise ValidationError({'password': error.messages})
    with transaction.atomic():
        verification = system_settings()['email_verification_enabled']
        email_error = consume_code(request, email, data.get('email_code')) if verification else None
        if email_error is None:
            user = User.objects.create_user(username=username, email=email, password=password,
                                            is_active=False, email_verified=verification,
                                            registration_status=User.RegistrationStatus.PENDING)
            AuditEvent.objects.create(actor=user, action='register', target=str(user.pk))
    if email_error:
        raise ValidationError({'email_code': email_error})
    return JsonResponse({'user': None, 'status': User.RegistrationStatus.PENDING,
                         'message': '注册申请已提交，审核通过后即可登录。请留意邮箱。',
                         'csrf_token': get_token(request)}, status=201)


@endpoint(['POST'])
def registration_email_code(request):
    return email_code_response(request, send_code)


@endpoint(['POST'])
def password_reset_email_code(request):
    return email_code_response(request, send_reset_code)


def email_code_response(request, sender):
    try:
        return JsonResponse(sender(request, read_json(request)))
    except EmailCodeFailure as error:
        response = JsonResponse({'message': str(error), 'retry_after': error.retry_after}, status=error.status)
        if error.retry_after:
            response['Retry-After'] = str(error.retry_after)
        return response


@endpoint(['POST'])
def password_reset(request):
    if not throttle(request, 'password-reset-submit', 25, 600):
        return JsonResponse({'message': '重试次数过多，请稍后再试'}, status=429)
    data = read_json(request)
    email = checked_email(data)
    password = data.get('password', '')
    if not isinstance(password, str) or len(password) > 64 or not password.strip():
        raise ValidationError({'password': '密码格式无效'})
    if data.get('confirm') != password:
        raise ValidationError({'confirm': '两次输入的密码不一致'})
    try:
        validate_password(password)
    except ValidationError as error:
        raise ValidationError({'password': error.messages}) from None

    current_user_id = request.user.pk
    with transaction.atomic():
        account = User.objects.select_for_update().filter(email_key=email, email_verified=True, is_active=True).first()
        invalid = account is None or consume_code(request, email, data.get('email_code'), account)
        if not invalid:
            account.set_password(password)
            account.save(update_fields=['password'])
            AuditEvent.objects.create(actor=account, action='password.reset', target=str(account.pk))
    if invalid:
        raise ValidationError({'email_code': '验证码不正确、已过期或已使用，请核对后重试；必要时重新获取'})
    if current_user_id == account.pk:
        logout(request)
    return JsonResponse({'message': '密码已重置，请用新密码登录。', 'csrf_token': get_token(request)})


@endpoint(['POST'])
def sign_in(request):
    if not throttle(request, 'login', 15, 600):
        return JsonResponse({'message': '登录尝试过于频繁，请十分钟后重试'}, status=429)
    data = read_json(request)
    consume_captcha(request, 'login', data)
    username = text(data, 'username', 64)
    password = data.get('password', '')
    if not isinstance(password, str) or not 1 <= len(password) <= 128:
        raise ValidationError({'password': '请输入密码'})
    user = authenticate(request, username=username, password=password)
    if user is None:
        status = getattr(request, 'registration_status', None)
        if status == User.RegistrationStatus.PENDING:
            return JsonResponse({'message': '注册申请正在审核，审核通过后即可登录。'}, status=403)
        if status == User.RegistrationStatus.REJECTED:
            return JsonResponse({'message': '注册申请未通过，请联系管理员。'}, status=403)
        return JsonResponse({'message': '用户名或密码不正确，或账号已停用', 'errors': {'password': '用户名或密码不正确，或账号已停用'}}, status=401)
    login(request, user)
    request.session.set_expiry(system_settings()['session_hours'] * 3600)
    return auth_response(request)


@endpoint(['POST'])
def sign_out(request):
    logout(request)
    return auth_response(request)


@endpoint(['GET'], administrator=True)
def overview(request):
    visible_users = User.objects.filter(is_superuser=False)
    return JsonResponse({'users': visible_users.count(), 'administrators': visible_users.filter(is_staff=True, is_active=True).count(),
                         'resources': Resource.active().count(), 'categories': Category.objects.count()})


def audit(request, action, target):
    AuditEvent.objects.create(actor=request.user, action=action, target=str(target))


def submission_page(request, rows, review=False):
    page = Paginator(rows.select_related('resource__category'), 12).get_page(request.GET.get('page', 1))
    return {'items': [submission_data(item, review=review) for item in page],
            'page': page.number, 'pages': page.paginator.num_pages}


@endpoint(['GET', 'POST'], authenticated=True)
def uploads(request):
    if request.method == 'GET':
        data = submission_page(request, UploadSubmission.objects.filter(uploader=request.user))
        return JsonResponse({**data, 'categories': upload_categories(), 'max_file_size': settings.SUBMISSION_MAX_BYTES})
    files = request.FILES.getlist('file')
    if len(files) != 1:
        raise ValidationError({'file': '每次请选择一个文件'})
    item = save_submission(request.user, request.POST, files[0])
    return JsonResponse({'item': submission_data(item)}, status=201)


def submission_guide_resource(user, identity, *, lock=False):
    submission = UploadSubmission.objects.filter(pk=identity, uploader=user,
                                                status=UploadSubmission.Status.APPROVED).first()
    if submission is None or not submission.resource_id:
        raise Http404()
    query = Resource.active().select_for_update() if lock else Resource.active()
    resource = query.select_related('category').filter(pk=submission.resource_id).first()
    if resource is None:
        raise Http404()
    return resource


def author_guide_data(resource):
    guides = resource_data(resource, public=True)['guides']
    by_id = {guide['id']: guide for guide in guides}
    for asset in resource.submission_tutorials.all():
        if asset.guide_id in by_id:
            by_id[asset.guide_id].setdefault('uploads', []).append(
                {'id': str(asset.pk), 'filename': asset.filename, 'review_label': asset.get_review_status_display()})
    return {'title': resource.data['name'], 'guides': guides, 'revision': resource.updated_at.isoformat()}


@endpoint(['GET', 'PATCH'], authenticated=True)
def submission_guide(request, identity):
    if request.method == 'GET':
        resource = submission_guide_resource(request.user, identity)
        return JsonResponse(author_guide_data(resource))
    fields = read_json(request)
    with transaction.atomic():
        resource = submission_guide_resource(request.user, identity, lock=True)
        if fields.get('revision') != resource.updated_at.isoformat():
            return JsonResponse({'message': '指南已有更新，请关闭后重新打开编辑'}, status=409)
        guides = validate_guides(fields.get('guides'), resource_data(resource, public=True)['guides'])
        resource.data['guides'] = guides
        resource.save(update_fields=['data', 'updated_at'])
        delete_tutorials(resource.submission_tutorials.exclude(guide_id__in=[guide['id'] for guide in guides]))
        audit(request, 'submission.guide.update', resource.slug)
    return JsonResponse(author_guide_data(resource))


@endpoint(['POST'], authenticated=True)
def submission_guide_upload(request, identity, guide_id):
    resource = submission_guide_resource(request.user, identity)
    if not any(guide['id'] == guide_id for guide in resource_data(resource, public=True)['guides']):
        raise Http404()
    files = request.FILES.getlist('file')
    if len(files) != 1:
        raise ValidationError({'file': '每次请选择一个演示文件'})
    upload = files[0]
    filename = upload_filename(upload)
    validate_tutorial_file(upload, filename)
    asset = SubmissionTutorial(resource=resource, guide_id=guide_id, filename=filename)
    if not request.user.is_staff:
        asset.review_status = UploadSubmission.Status.PENDING

    def save():
        with transaction.atomic():
            current = submission_guide_resource(request.user, identity, lock=True)
            if current.pk != resource.pk or not any(
                guide['id'] == guide_id for guide in resource_data(current, public=True)['guides']
            ):
                raise Http404()
            asset.save(force_insert=True)
            audit(request, 'submission.tutorial.create', asset.pk)

    store_upload(tutorial_upload_path(asset.pk), upload, save)
    return JsonResponse({'id': str(asset.pk), 'filename': asset.filename,
                         'review_label': asset.get_review_status_display()}, status=201)


@endpoint(['DELETE'], authenticated=True)
def submission_guide_delete(request, identity, guide_id, asset_id):
    with transaction.atomic():
        resource = submission_guide_resource(request.user, identity, lock=True)
        rows = resource.submission_tutorials.filter(guide_id=guide_id, pk=asset_id)
        if not rows.exists():
            raise Http404()
        delete_tutorials(rows)
        audit(request, 'submission.tutorial.delete', asset_id)
    return JsonResponse({'ok': True})


@endpoint(['GET', 'POST'], authenticated=True)
def learning_items(request):
    try:
        if request.method == 'GET':
            folder = parent_folder(request.GET.get('parent'))
            query = request.GET.get('q', '').strip()[:160].casefold()
            rows = LearningItem.active().filter(parent=folder).select_related('owner')
            rows = visible_learning_files(rows, request.user)
            if query:
                rows = rows.filter(name_key__contains=query)
            rows, groups, columns = organize_items(rows, request.GET)
            page = Paginator(rows, 30).get_page(request.GET.get('page', 1))
            items = [dict(item_data(item, request.user), group_path=[getattr(item, column) for column in columns])
                     for item in page]
            counts = nested_group_counts(rows, [item['group_path'] for item in items], columns)
            return JsonResponse({'items': items, 'groups': groups, 'group_counts': counts,
                                 'trail': trail(folder), 'page': page.number, 'pages': page.paginator.num_pages})
        if request.content_type == 'multipart/form-data':
            folder = parent_folder(request.POST.get('parent'))
            files = request.FILES.getlist('file')
            if len(files) != 1:
                raise ValidationError({'file': '每次请求须包含一个文件'})
            upload = files[0]
            item = insert_item(request.user, folder, item_name(upload.name), upload,
                               index_number=item_index(request.POST.get('index_number', '')))
        else:
            fields = read_json(request)
            folder = parent_folder(fields.get('parent'))
            item = insert_item(request.user, folder, item_name(fields.get('name')),
                               index_number=item_index(fields.get('index_number', '')))
    except Http404:
        return JsonResponse({'message': '文件夹不存在，可能已被删除'}, status=404)
    except IntegrityError:
        return JsonResponse({'message': '此文件夹已有同名项目，或所在文件夹已被删除'}, status=409)
    return JsonResponse({'item': item_data(item, request.user)}, status=201)


@endpoint(['PATCH', 'DELETE'], authenticated=True)
def learning_item(request, identity):
    if request.method == 'DELETE':
        error = trash_learning_record(request, identity)
        if error:
            status, message = error
            return JsonResponse({'message': message}, status=status)
        return JsonResponse({'ok': True})
    item = LearningItem.active().filter(pk=identity).first()
    if item is None:
        return JsonResponse({'message': '此项目已不存在'}, status=404)
    if not can_manage(request.user, item):
        return JsonResponse({'message': '仅所有者或管理员可管理此项目'}, status=403)
    fields = read_json(request)
    changes = {}
    if 'name' in fields:
        name = item_name(fields['name'])
        if item.kind == LearningItem.Kind.FILE and Path(name).suffix.lower() != Path(item.name).suffix.lower():
            raise ValidationError({'name': '重命名时请保留文件扩展名'})
        changes.update(name=name, name_key=name.casefold(), name_sort_key=learning_name_sort_key(name))
    if 'index_number' in fields:
        changes['index_number'] = item_index(fields['index_number'])
    if not changes:
        raise ValidationError('请输入名称或索引号')
    changes['updated_at'] = timezone.now()
    try:
        with transaction.atomic():
            changed = LearningItem.active().filter(pk=identity).update(**changes)
    except IntegrityError:
        return JsonResponse({'message': '此文件夹已有同名项目'}, status=409)
    if not changed:
        return JsonResponse({'message': '此项目已不存在'}, status=404)
    for field, value in changes.items():
        setattr(item, field, value)
    return JsonResponse({'item': item_data(item, request.user)})


@endpoint(['POST'], authenticated=True)
@transaction.atomic
def move_learning_item(request, identity):
    fields = read_json(request)
    if 'parent' not in fields:
        raise ValidationError('请选择移动目标')
    try:
        item = move_item(request.user, identity, fields['parent'])
    except PermissionDenied:
        return JsonResponse({'message': '仅所有者或管理员可移动此项目'}, status=403)
    except Http404:
        return JsonResponse({'message': '项目或目标文件夹不存在'}, status=404)
    except IntegrityError:
        return JsonResponse({'message': '目标文件夹已有同名项目'}, status=409)
    audit(request, 'learning.move', item.pk)
    return JsonResponse({'item': item_data(item, request.user)})


@transaction.atomic
def trash_learning_record(request, identity):
    item = LearningItem.active().select_for_update().filter(pk=identity).first()
    if item is None:
        return 404, '此项目已不存在'
    if not can_manage(request.user, item):
        return 403, '仅所有者或管理员可管理此项目'
    if LearningItem.active().filter(parent=item).exists():
        return 409, '请先将文件夹中的项目移入回收站'
    recycle.trash(item, request.user)
    audit(request, 'learning.trash', item.pk)
    return None


def batch_input(request):
    items = read_json(request).get('items')
    if not isinstance(items, list) or not 1 <= len(items) <= 30:
        raise ValidationError('请选择 1 至 30 个项目')
    return items


def batch_uuid(value):
    try:
        return UUID(value if isinstance(value, str) else '')
    except ValueError:
        raise ValidationError('项目标识无效') from None


@endpoint(['POST'], authenticated=True)
def trash_learning_batch(request):
    ids = dict.fromkeys(batch_uuid(value) for value in batch_input(request))
    results = []
    for identity in ids:
        error = trash_learning_record(request, identity)
        results.append({'id': str(identity), 'ok': error is None, 'message': error[1] if error else ''})
    return JsonResponse({'items': results})


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def learning_download(request, identity):
    item = visible_learning_files(LearningItem.active().filter(kind=LearningItem.Kind.FILE), request.user).filter(pk=identity).first()
    if item is None:
        raise Http404()
    response = media_response(request, learning_path(item), 'application/octet-stream')
    response['Content-Disposition'] = content_disposition_header(True, item.name)
    return response


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def learning_preview(request, identity):
    item = visible_learning_files(LearningItem.active().filter(kind=LearningItem.Kind.FILE), request.user).filter(pk=identity).first()
    mime = preview_type(item) if item else None
    if not mime:
        raise Http404()
    return media_response(request, learning_path(item), mime)


def visible_learning_files(rows, user):
    if user.is_staff:
        return rows
    return rows.filter(Q(review_status=UploadSubmission.Status.APPROVED) | Q(owner=user))


@endpoint(['GET'], administrator=True)
def shared_upload_queue(request):
    status = request.GET.get('status', UploadSubmission.Status.PENDING)
    if status not in UploadSubmission.Status.values:
        raise ValidationError('请选择有效的审核状态')
    learning = shared_upload_records('learning').filter(review_status=status).select_related('owner')
    tutorials = shared_upload_records('tutorial').filter(review_status=status).select_related('resource')
    items = [{'id': str(item.pk), 'kind': 'learning', 'name': item.name, 'location': '启学指南',
              'created_at': item.created_at.isoformat()} for item in learning.order_by('-created_at')[:100]]
    items += [{'id': str(item.pk), 'kind': 'tutorial', 'name': item.filename,
               'location': item.resource.data.get('name', item.resource.slug),
               'created_at': item.created_at.isoformat()} for item in tutorials.order_by('-created_at')[:100]]
    items.sort(key=lambda item: item['created_at'], reverse=True)
    return JsonResponse({'items': items})


@endpoint(['PATCH'], administrator=True)
def review_shared_upload(request, kind, identity):
    rows = shared_upload_records(kind)
    status = read_json(request).get('status')
    if status not in (UploadSubmission.Status.APPROVED, UploadSubmission.Status.REJECTED):
        raise ValidationError('请选择通过或拒绝')
    with transaction.atomic():
        if not rows.filter(pk=identity, review_status=UploadSubmission.Status.PENDING).update(review_status=status):
            return JsonResponse({'message': '文件已处理或已删除，请刷新列表'}, status=409)
        audit(request, f'upload.{kind}.{status}', identity)
    return JsonResponse({'message': '文件审核已保存'})


def shared_upload_records(kind):
    if kind == 'learning':
        return LearningItem.active().filter(kind=LearningItem.Kind.FILE)
    if kind == 'tutorial':
        return SubmissionTutorial.objects.filter(resource__trashed_at__isnull=True)
    raise Http404()


@never_cache
@endpoint(['GET', 'HEAD'], administrator=True)
def download_shared_review_file(request, kind, identity):
    item = shared_upload_records(kind).filter(pk=identity).first()
    if not item:
        raise Http404()
    if kind == 'learning':
        return upload_attachment(learning_path(item), item.name)
    return upload_attachment(tutorial_upload_path(item.pk), item.filename)


@endpoint(['GET'], administrator=True)
def review_queue(request):
    status = request.GET.get('status', UploadSubmission.Status.PENDING)
    if status not in UploadSubmission.Status.values:
        raise ValidationError('请选择有效的审核状态')
    rows = UploadSubmission.objects.filter(status=status)
    return JsonResponse(submission_page(request, rows, review=True))


@endpoint(['PATCH'], administrator=True)
def review_upload(request, identity):
    item = UploadSubmission.objects.filter(pk=identity).first()
    if item is None:
        raise Http404()
    data = read_json(request)
    status = text(data, 'status', 12)
    if status not in (UploadSubmission.Status.APPROVED, UploadSubmission.Status.REJECTED):
        raise ValidationError({'status': '请选择通过或拒绝'})
    note = text(data, 'review_note', 400, required=status == UploadSubmission.Status.REJECTED)
    with transaction.atomic():
        changed = UploadSubmission.objects.filter(pk=item.pk, status=UploadSubmission.Status.PENDING).update(
            status=status, review_note=note, reviewed_by=request.user, reviewed_at=timezone.now())
        if not changed:
            return JsonResponse({'message': '这份投稿已审核，请刷新列表。'}, status=409)
        if status == UploadSubmission.Status.APPROVED:
            category = Category.objects.filter(pk=item.category_id, visible=True).first()
            if category is None:
                raise ValidationError('投稿分类已隐藏或删除，请恢复分类后再发布')
            item.resource = publish_submission(item, category)
            item.save(update_fields=['resource'])
        audit(request, 'upload.approve' if status == UploadSubmission.Status.APPROVED else 'upload.reject', item.pk)
    item.refresh_from_db()
    return JsonResponse({'item': submission_data(item, review=True)})


@never_cache
@endpoint(['GET', 'HEAD'], administrator=True)
def download_review_file(request, identity):
    item = UploadSubmission.objects.filter(pk=identity).first()
    if item is None:
        raise Http404()
    return submission_attachment(item)


@endpoint(['GET', 'POST'], administrator=True)
def users(request):
    if request.method == 'GET':
        records = User.objects.filter(is_superuser=False).order_by('id')
        status = request.GET.get('registration', '')
        if status:
            if status not in User.RegistrationStatus.values:
                raise ValidationError('请选择有效的审核状态')
            records = records.filter(registration_status=status)
        if request.GET.get('notification') == 'unsent':
            records = records.filter(registration_status=User.RegistrationStatus.APPROVED,
                                     registration_reviewed_at__isnull=False, is_active=True,
                                     approval_email_sent_at__isnull=True)
        query = request.GET.get('q', '')[:100]
        if query:
            records = records.filter(Q(username__icontains=query) | Q(email__icontains=query))
        return JsonResponse({'items': [user_data(u) for u in records[:200]], 'total': records.count()})
    return save_user(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def user_detail(request, identity):
    return save_user(request, identity)


@endpoint(['POST'], administrator=True)
def review_registration(request, identity):
    action = read_json(request).get('action')
    status = User.RegistrationStatus
    accounts = User.objects.filter(pk=identity, is_superuser=False)
    if not accounts.exists():
        raise Http404()
    if action in ('approve', 'reject'):
        approved = action == 'approve'
        with transaction.atomic():
            changed = accounts.filter(registration_status=status.PENDING, is_staff=False).update(
                registration_status=status.APPROVED if approved else status.REJECTED,
                registration_reviewed_at=timezone.now(), is_active=approved)
            if not changed:
                return JsonResponse({'message': '该申请已处理，请刷新列表'}, status=409)
            audit(request, 'user.register.' + action, identity)
        if not approved:
            return JsonResponse({'message': '注册申请已拒绝'})
    elif action == 'retry-email':
        if not accounts.filter(registration_status=status.APPROVED,
                               registration_reviewed_at__isnull=False, is_active=True).exists():
            raise ValidationError('仅审核通过且启用的账号可发送通知')
    else:
        raise ValidationError('请选择有效的审核操作')
    sent = send_approval_notice(identity, request.build_absolute_uri('/'))
    return JsonResponse({'email_sent': sent, 'message': '审核已通过，已发送通知邮件' if sent
                         else '审核已通过，通知邮件未发送，可在用户管理中重发'})


@transaction.atomic
def save_user(request, identity=None):
    admins = list(User.objects.select_for_update().filter(is_staff=True, is_active=True).order_by('id'))
    user = User.objects.select_for_update().filter(pk=identity, is_superuser=False).first() if identity else User()
    if user is None:
        raise Http404()
    if request.method == 'DELETE':
        if user.pk == request.user.pk:
            raise ValidationError('不能删除当前登录账号')
        if user.is_staff and user.is_active and len(admins) <= 1:
            raise ValidationError('须保留至少一个有效管理员')
        audit(request, 'user.delete', user.pk)
        user.delete()
        return JsonResponse({'message': '账号已删除'})
    data = read_json(request)
    username = text(data, 'username', 64)
    if not re.fullmatch(r'[A-Za-z0-9_\u3400-\u9fff]{3,64}', username):
        raise ValidationError({'username': '用户名格式无效'})
    email = text(data, 'email', 254, False).lower()
    if email:
        try:
            validate_email(email)
        except ValidationError:
            raise ValidationError({'email': '邮箱格式无效'})
    if user.registration_status != User.RegistrationStatus.APPROVED:
        raise ValidationError('请先处理此账号的注册申请')
    current_role = 'admin' if user.is_staff else 'user'
    role = data.get('role', current_role)
    if role not in ('admin', 'user'):
        raise ValidationError({'role': '请选择普通用户或管理员'})
    if role != current_role and not request.user.is_superuser:
        return JsonResponse({'message': '只有超级管理员可以设置用户角色'}, status=403)
    active = flag(data, 'active')
    if identity and user.pk == request.user.pk and (role != 'admin' or not active):
        raise ValidationError('不能停用当前账号或移除自己的管理员权限')
    if identity and user.is_staff and user.is_active and (role != 'admin' or not active) and len(admins) <= 1:
        raise ValidationError('须保留至少一个有效管理员')
    password = data.get('password', '')
    if not isinstance(password, str) or len(password) > 64:
        raise ValidationError({'password': '密码格式无效'})
    if not identity and not password:
        raise ValidationError({'password': '新增账号需要设置密码'})
    if password:
        try:
            validate_password(password)
        except ValidationError as error:
            raise ValidationError({'password': error.messages})
        user.set_password(password)
    user.username, user.email, user.is_staff, user.is_active = username, email, role == 'admin', active
    if user.email_key != (email or None):
        user.email_verified = False
    user.save()
    audit(request, 'user.update' if identity else 'user.create', user.pk)
    if password and user.pk == request.user.pk:
        update_session_auth_hash(request, user)
    return JsonResponse({'item': user_data(user)}, status=200 if identity else 201)


@endpoint(['GET', 'POST'], administrator=True)
def categories(request):
    if request.method == 'GET':
        return JsonResponse({'items': [category_data(c) for c in Category.objects.prefetch_related('resource_groups')]})
    return save_category(request)


@endpoint(['GET', 'PATCH'], administrator=True)
def navigation_pane(request):
    if request.method == 'GET':
        return JsonResponse({'hidden': hidden_navigation()})
    data = {'hidden': navigation_selection(read_json(request).get('hidden'))}
    with transaction.atomic():
        SiteSettings.objects.update_or_create(key=NAVIGATION_KEY, defaults={'data': data})
        audit(request, 'settings.update', NAVIGATION_KEY)
    return JsonResponse(data)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def category_detail(request, slug):
    return save_category(request, slug)


@endpoint(['POST'], administrator=True)
def category_groups(request, slug):
    return save_resource_group(request, slug)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def category_group_detail(request, slug, identity):
    return save_resource_group(request, slug, identity)


@transaction.atomic
def save_resource_group(request, slug, identity=None):
    category = Category.objects.select_for_update().filter(slug=slug).first()
    if category is None or slug not in GROUPABLE_CATEGORIES:
        raise Http404()
    groups = category.resource_groups.all()
    group = ResourceGroup(category=category) if identity is None else groups.filter(pk=identity).first()
    if group is None:
        raise Http404()
    if request.method == 'DELETE':
        group.delete()
        audit(request, 'resource_group.delete', f'{slug}/{identity}')
        return JsonResponse({'message': '分组已删除，原有资源已归入未分组'})
    fields = read_json(request)
    group.name, group.position = text(fields, 'name', 60), position(fields)
    if groups.exclude(pk=identity).filter(name__iexact=group.name).exists():
        raise ValidationError({'name': '此分类已有同名分组'})
    group.save()
    audit(request, 'resource_group.create' if identity is None else 'resource_group.update', f'{slug}/{group.pk}')
    return JsonResponse({'item': resource_group_data(group)}, status=201 if identity is None else 200)


@transaction.atomic
def save_category(request, slug=None):
    item = Category.objects.filter(slug=slug).first() if slug else Category()
    if item is None:
        raise Http404()
    if request.method == 'DELETE':
        if item.resources.filter(trashed_at__isnull=True).exists():
            raise ValidationError('此分类仍有资源，请先将资源移走或移入回收站')
        if item.resources.exists():
            raise ValidationError('此分类仍有关联的回收站资源，请先恢复并移动资源，或等待清理到期资源')
        audit(request, 'category.delete', slug)
        item.delete()
        saved = SiteSettings.objects.select_for_update().filter(key=NAVIGATION_KEY).first()
        key = navigation_key(slug)
        if saved and key in saved.data.get('hidden', []):
            saved.data['hidden'].remove(key)
            saved.save(update_fields=['data'])
        return JsonResponse({'message': '分类已删除'})
    data = read_json(request)
    item.slug = slug or valid_slug(text(data, 'id', 48))
    item.name, item.caption = text(data, 'name', 60), text(data, 'caption', 160, False)
    item.icon = text(data, 'icon', 24)
    if item.icon not in defaults()['icons']:
        raise ValidationError({'icon': '请选择现有图标'})
    item.position, item.visible = position(data), flag(data, 'visible')
    if item.protected and not item.visible:
        raise ValidationError('内置加载项分类须保留公开')
    item.save()
    audit(request, 'category.update' if slug else 'category.create', item.slug)
    return JsonResponse({'item': category_data(item)}, status=200 if slug else 201)


@endpoint(['GET', 'POST'], administrator=True)
def resources(request):
    if request.method == 'GET':
        return JsonResponse({'items': [resource_data(r) for r in managed_resources()]})
    return save_resource(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def resource_detail(request, slug):
    return save_resource(request, slug)


@endpoint(['PATCH'], administrator=True)
@transaction.atomic
def resource_group_assignment(request, slug):
    item = Resource.active().select_for_update().filter(slug=slug).first()
    if item is None or item.category.slug not in GROUPABLE_CATEGORIES:
        raise Http404()
    fields = read_json(request)
    identity = fields.get('group')
    if ('group' not in fields or identity is not None and
            (type(identity) is not int or not item.category.resource_groups.filter(pk=identity).exists())):
        raise ValidationError({'group': '请选择该分类中的分组'})
    item.group_id = identity
    item.save(update_fields=['group'])
    audit(request, 'resource.group.update', slug)
    return JsonResponse({'item': resource_data(item)})


@endpoint(['PATCH'], administrator=True)
@transaction.atomic
def resource_download_settings(request, slug):
    item = Resource.active().select_for_update().filter(slug=slug).first()
    if not item:
        raise Http404()
    fields = read_json(request)
    update_resource_downloads(item.data, fields, uploaded=bool(getattr(item, 'submission', None)), builtin=item.builtin)
    if not item.builtin and 'version' in fields:
        item.data['version'] = text(fields, 'version', 40, required=False)
    item.save(update_fields=['data'])
    audit(request, 'resource.download.update', slug)
    return JsonResponse({'item': resource_data(item)})


@transaction.atomic
def save_resource(request, slug=None):
    item = Resource.active().select_for_update().filter(slug=slug).first() if slug else None
    if slug and item is None:
        raise Http404()
    if request.method == 'DELETE':
        recycle.trash(item, request.user)
        audit(request, 'resource.trash', slug)
        return JsonResponse({'message': '资源已移入回收站', 'item': recycle.item_data(item)})
    fields = read_json(request)
    identity, category, data, visible, order = validate_resource(fields, item)
    if item is None:
        item = Resource(slug=identity)
    elif item.category_id != category.pk:
        item.group = None
    item.category, item.data, item.visible, item.position = category, data, visible, order
    item.save()
    if slug and getattr(item, 'submission', None):
        delete_tutorials(item.submission_tutorials.exclude(guide_id__in=[guide['id'] for guide in data['guides']]))
    action = 'resource.create'
    if slug:
        action = 'resource.update' if {'filename', 'download_url', 'direct_download_url', 'baidu_download_url'} & fields.keys() else 'resource.content.update'
    audit(request, action, item.slug)
    return JsonResponse({'item': resource_data(item)}, status=200 if slug else 201)


@endpoint(['GET', 'POST'], administrator=True)
def welcome_downloads(request):
    if request.method == 'GET':
        return JsonResponse({'items': [welcome_download_data(row) for row in WelcomeDownload.objects.all()]})
    return save_welcome_download(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def welcome_download_detail(request, identity):
    return save_welcome_download(request, identity)


@transaction.atomic
def save_welcome_download(request, identity=None):
    row = WelcomeDownload.objects.select_for_update().filter(pk=identity).first() if identity else WelcomeDownload()
    if row is None:
        raise Http404()
    if request.method == 'DELETE':
        audit(request, 'welcome_download.delete', str(row.pk))
        row.delete()
        return JsonResponse({'message': '首页下载项已删除'})

    data = read_json(request)
    source = text(data, 'resource_slug', 64, False)
    if source and not Resource.active().filter(slug=source).exists():
        raise ValidationError({'resource_slug': '请选择已有资源'})
    category = text(data, 'category', 16)
    if category not in dict(WelcomeDownload.GROUPS):
        raise ValidationError({'category': '请选择下载分类'})
    row.resource_slug, row.category = source, category
    row.name = text(data, 'name', 100, required=not source)
    row.summary = text(data, 'summary', 400, required=not source)
    row.download_url = safe_download(text(data, 'download_url', 2000, False))
    if 'baidu_download_url' in data:
        row.baidu_download_url = safe_baidu(text(data, 'baidu_download_url', 2000, False))
    row.position, row.visible = position(data), flag(data, 'visible')
    row.save()
    audit(request, 'welcome_download.update' if identity else 'welcome_download.create', str(row.pk))
    return JsonResponse({'item': welcome_download_data(row)}, status=200 if identity else 201)


@endpoint(['GET'], administrator=True)
def release_downloads(request):
    synced = registry()
    items = [{'id': row.slug, 'name': row.data['name'], 'filename': RELEASE_ASSETS[row.slug],
              'current': synced.get(row.slug)}
             for row in Resource.active().filter(slug__in=RELEASE_ASSETS, submission__isnull=True).order_by('position')]
    try:
        source = mirror_source()[0]
    except ValidationError:
        source = 'unavailable'
    return JsonResponse({'repository': REPOSITORY, 'source': source, 'items': items})


@endpoint(['POST'], administrator=True)
def update_release_download(request, slug):
    if request.content_type == 'multipart/form-data':
        from .services import installer_version

        files = request.FILES.getlist('file')
        if len(files) != 1:
            raise ValidationError('请选择一个本地附件。')
        version = text(request.POST, 'version', 40)
        if slug in ('word', 'excel'):
            version = installer_version(version)
            if not version:
                raise ValidationError('请填写四段安装包版本号，例如 0.9.9.9。')
        elif not re.fullmatch(r'v?[0-9][0-9a-zA-Z._+\-]*', version):
            raise ValidationError('请输入有效的文件版本，例如 1.2.0。')
        return JsonResponse({'item': replace_release(slug, files[0], version, request.user)})
    return JsonResponse({'item': sync_release(slug, request.user)})


@endpoint(['GET'], authenticated=True)
def visit_summary(request):
    return JsonResponse(visits.summary(request.GET))


@endpoint(['GET'], administrator=True)
def visit_details(request):
    rows = SiteVisit.objects.order_by('-entered_at', '-id')
    account = request.GET.get('account', '').strip()
    if len(account) > 150:
        raise ValidationError('账号搜索最多支持 150 个字符')
    if account:
        rows = rows.filter(username__icontains=account)
    if 'period' in request.GET:
        start, end = visits.date_bounds(request.GET)
        rows = rows.filter(day__range=(start, end))
    page = Paginator(rows, 30).get_page(request.GET.get('page', 1))
    return JsonResponse({'items': [visits.entry_data(row) for row in page],
                         'total': page.paginator.count, 'page': page.number,
                         'page_count': page.paginator.num_pages})


@endpoint(['GET', 'PATCH'], administrator=True)
def resource_recycle(request):
    if request.method == 'PATCH':
        days = read_json(request).get('days')
        if type(days) is not int or not 1 <= days <= 365:
            raise ValidationError('保留天数须为 1 至 365 的整数')
        with transaction.atomic():
            SiteSettings.objects.update_or_create(key=recycle.POLICY_KEY, defaults={'data': {'days': days}})
            audit(request, 'settings.update', recycle.POLICY_KEY)
        return JsonResponse({'days': days})
    page = Paginator(recycle.listed_items(), 30).get_page(request.GET.get('page', 1))
    return JsonResponse({'items': [recycle.list_entry(row) for row in page], 'days': recycle.retention_days(),
                         'total': page.paginator.count, 'page': page.number, 'page_count': page.paginator.num_pages})


@endpoint(['POST'], administrator=True)
def restore_resource(request, slug):
    restore_resource_record(request, slug)
    return JsonResponse({'message': '资源已恢复'})


@transaction.atomic
def restore_resource_record(request, slug):
    item = Resource.objects.select_for_update().filter(slug=slug, trashed_at__isnull=False).first()
    if item is None:
        raise Http404()
    recycle.restore(item)
    audit(request, 'resource.restore', slug)


@endpoint(['POST'], administrator=True)
def restore_learning_item(request, identity):
    restore_learning_record(request, identity)
    return JsonResponse({'message': '启学指南项目已恢复'})


@transaction.atomic
def restore_learning_record(request, identity):
    item = LearningItem.objects.select_for_update().filter(pk=identity, trashed_at__isnull=False).first()
    if item is None:
        raise Http404()
    if item.parent_id and not LearningItem.active().select_for_update().filter(pk=item.parent_id).first():
        raise ValidationError('请先恢复原文件夹，再恢复此项目')
    if LearningItem.active().filter(parent_id=item.parent_id, name_key=item.name_key).exists():
        raise ValidationError('原位置已有同名项目，请先重命名或移除同名项目')
    recycle.restore(item)
    audit(request, 'learning.restore', item.pk)


@endpoint(['POST'], administrator=True)
def restore_recycle_batch(request):
    submitted = []
    for item in batch_input(request):
        if (not isinstance(item, dict) or item.get('type') not in ('resource', 'file', 'folder')
                or not isinstance(item.get('id'), str)):
            raise ValidationError('请选择回收站中的资源或启学指南项目')
        kind = item['type']
        identity = valid_slug(item['id']) if kind == 'resource' else batch_uuid(item['id'])
        submitted.append(('resource' if kind == 'resource' else 'learning', identity))
    items = list(dict.fromkeys(submitted))
    parents = dict(LearningItem.objects.filter(pk__in=[identity for kind, identity in items if kind == 'learning'])
                   .values_list('pk', 'parent_id'))

    def depth(entry):
        identity = entry[1]
        seen = set()
        while identity in parents and identity not in seen:
            seen.add(identity)
            identity = parents[identity]
        return len(seen)

    results = []
    for kind, identity in sorted(items, key=depth):
        restore = restore_resource_record if kind == 'resource' else restore_learning_record
        error = ''
        try:
            restore(request, identity)
        except Http404:
            error = '项目已恢复或清理'
        except ValidationError as exc:
            error = '，'.join(exc.messages)
        except IntegrityError:
            error = '原位置出现同名项目'
        results.append({'id': str(identity), 'type': kind, 'ok': not error, 'message': error})
    return JsonResponse({'items': results})


@endpoint(['GET', 'PATCH'], administrator=True)
def configuration(request):
    if request.method == 'GET':
        return JsonResponse({'item': system_settings(), 'database': 'PostgreSQL' if 'postgresql' in settings.DATABASES['default']['ENGINE'] else 'SQLite', 'email_verification_enabled': system_settings()['email_verification_enabled']})
    data = read_json(request)
    hours = data.get('session_hours')
    if type(hours) is not int or not 1 <= hours <= 720:
        raise ValidationError({'session_hours': '登录有效期须为 1–720 小时'})
    value = {'site_title': text(data, 'site_title', 60), 'site_intro': text(data, 'site_intro', 1000),
             'registration_enabled': flag(data, 'registration_enabled'), 'session_hours': hours,
             'email_verification_enabled': flag(data, 'email_verification_enabled', system_settings()['email_verification_enabled'])}
    base = defaults()['site']
    overrides = {**value}
    for key in ('title', 'intro'):
        if overrides['site_' + key] == base[key]:
            overrides.pop('site_' + key)
    with transaction.atomic():
        SiteSettings.objects.update_or_create(key='main', defaults={'data': overrides})
        audit(request, 'settings.update', 'main')
    return JsonResponse({'item': value})


@endpoint(['GET', 'PATCH'], administrator=True)
def mail_configuration(request):
    if request.method == 'GET':
        return JsonResponse({'item': public_profile(), 'email_verification_enabled': system_settings()['email_verification_enabled']})
    return JsonResponse({'item': save_profile(read_json(request), request.user), 'email_verification_enabled': system_settings()['email_verification_enabled']})


@endpoint(['GET', 'PATCH'], administrator=True)
def submission_format_settings(request):
    if request.method == 'GET':
        return JsonResponse({'item': submission_formats()})
    value = validate_submission_formats(read_json(request))
    with transaction.atomic():
        SiteSettings.objects.update_or_create(key=POLICY_KEY, defaults={'data': value})
        audit(request, 'settings.update', POLICY_KEY)
    return JsonResponse({'item': value})


@lru_cache(maxsize=1)
def read_site_delivery(path, modified_at, size):
    text = path.read_text(encoding='utf-8')
    return embedded_snapshot(text), installer_assets(text)['packages']


def site_delivery():
    path = settings.SITE_ROOT / 'AA-Program/XyCabin.html'
    try:
        entry = path.stat()
        return read_site_delivery(path, entry.st_mtime_ns, entry.st_size)
    except FileNotFoundError:
        return '', {}

@never_cache
@endpoint(['GET', 'HEAD'])
def update_manifest(request):
    page, packages = site_delivery()
    return JsonResponse(version_manifest(packages, request.user, page=page))


@never_cache
@endpoint(['GET', 'HEAD'])
def addin_update(request, product):
    page, packages = site_delivery()
    item = version_manifest(packages, request.user, page=page)['products'].get(product)
    if item is None:
        return JsonResponse({'message': '该插件尚未发布可下载的版本'}, status=404)
    return JsonResponse({'product': product, 'version': item['version'],
                         'downloadPage': item['download_page'], 'notes': item['notes']})


@never_cache
def index(request):
    page, packages = site_delivery()
    if not page:
        return HttpResponse('请先执行 src/run_server.py setup 生成网页', status=503)
    bootstrap = bootstrap_data(request, packages)
    if request.user.is_authenticated:
        page, _, labels = online_snapshot(page)
        page = signed_in_shell(page, bootstrap, labels)
        data_id = 'site-data'
    else:
        page = login_page(page)
        data_id = 'gate-data'
    marker = f'<script id="{data_id}" type="application/json">'
    initial_data = json_script(bootstrap, 'site-bootstrap')
    response = HttpResponse(page.replace(marker, initial_data + marker, 1), content_type='text/html; charset=utf-8')
    response['X-Frame-Options'] = 'SAMEORIGIN'
    response['Content-Security-Policy'] = "frame-ancestors 'self'"
    if request.GET.get('preview') != 'sidebar':
        visits.record_entry(request, response)
    return response


@lru_cache(maxsize=1)
def configured_videos(path, modified_at):
    from site_core import load, page_media
    return page_media(vars(load(path)), settings.SITE_ROOT)[1]


@endpoint(['GET', 'HEAD'], authenticated=True)
def site_asset(request, identity):
    page, _ = site_delivery()
    if not page or not re.fullmatch(r'[a-f0-9]{64}', identity):
        raise Http404()
    _, media, _ = online_snapshot(page)
    item = media.get(identity)
    if not item:
        raise Http404()
    etag = f'"{identity}"'
    headers = {'ETag': etag, 'Cache-Control': 'private, no-cache'}
    if etag in parse_etags(request.headers.get('If-None-Match', '')):
        return HttpResponse(status=304, headers=headers)
    content, content_type = item
    return HttpResponse(content, content_type=content_type, headers=headers)


@endpoint(['GET', 'HEAD'], authenticated=True)
def site_video(request, identity):
    config = settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py'
    item = configured_videos(config, config.stat().st_mtime_ns).get(identity)
    if not item:
        raise Http404()
    return media_response(request, *item)


@endpoint(['GET', 'HEAD'], authenticated=True)
def tutorial_media(request, slug, guide_id, filename):
    row = published_resources().filter(slug=slug).first()
    if row is None:
        raise Http404()
    resource = resource_data(row, public=True)
    if not any(guide['id'] == guide_id for guide in resource['guides']):
        raise Http404()
    item = next((path for path in tutorial_files(settings.SITE_ROOT, resource, guide_id)
                 if path.name == filename), None)
    if item is None:
        raise Http404()
    return media_response(request, item, TUTORIAL_TYPES[item.suffix.lower()])


@endpoint(['GET', 'HEAD'], authenticated=True)
def uploaded_tutorial_media(request, identity):
    asset = SubmissionTutorial.objects.select_related('resource__category', 'resource__submission').filter(
        pk=identity, resource__visible=True, resource__category__visible=True, resource__trashed_at__isnull=True,
        resource__submission__status=UploadSubmission.Status.APPROVED, review_status=UploadSubmission.Status.APPROVED,
    ).first()
    if asset is None or not any(
        guide['id'] == asset.guide_id for guide in resource_data(asset.resource, public=True)['guides']
    ):
        raise Http404()
    return media_response(request, tutorial_upload_path(asset.pk), TUTORIAL_TYPES[Path(asset.filename).suffix.lower()])


def media_response(request, path, content_type):
    try:
        size = path.stat().st_size
    except FileNotFoundError:
        raise Http404() from None
    interval = re.fullmatch(r'bytes=(\d{0,20})-(\d{0,20})', request.headers.get('Range', ''))
    if interval and any(interval.groups()):
        first, last = interval.groups()
        if first:
            start, end = int(first), min(int(last), size - 1) if last else size - 1
        else:
            start, end = max(0, size - int(last)), size - 1
        if start > end:
            return HttpResponse(status=416, headers={'Content-Range': f'bytes */{size}', 'Accept-Ranges': 'bytes'})

        def read_interval():
            remaining = end - start + 1
            with path.open('rb') as stream:
                stream.seek(start)
                while remaining:
                    chunk = stream.read(min(65536, remaining))
                    if not chunk:
                        break
                    remaining -= len(chunk)
                    yield chunk

        response = StreamingHttpResponse(
            read_interval(), status=206, content_type=content_type,
            headers={'Content-Range': f'bytes {start}-{end}/{size}', 'Content-Length': str(end - start + 1)},
        )
    else:
        response = FileResponse(path.open('rb'), content_type=content_type)
    response['Accept-Ranges'] = 'bytes'
    response['Cache-Control'] = 'private, no-store'
    return response


def local_attachment(filename):
    folder = (settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads').resolve()
    path = (folder / filename).resolve()
    if not path.is_relative_to(folder) or not path.is_file():
        raise Http404()
    return FileResponse(path.open('rb'), as_attachment=True, filename=filename, content_type='application/octet-stream')


@never_cache
@endpoint(['GET', 'HEAD'])
def download(request, filename):
    if not attachment_url(filename):
        raise Http404()
    if not request.user.is_authenticated:
        return download_sign_in(request)
    rows = published_resources().filter(data__filename=filename, submission__isnull=True)
    releases = registry()
    for row in rows:
        synced = releases.get(row.slug)
        if synced and download_targets(resource_data(row, public=True), synced)[0] == 'release':
            return resource_download_response(row, 'default')
    if not rows.exclude(data__download_url=None).exists():
        raise Http404()
    return local_attachment(filename)


def external_download(value):
    if not value:
        raise Http404()
    return HttpResponseRedirect(safe_download(value))


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_resource(request, slug, channel='default'):
    row = published_resources().filter(slug=slug).first()
    if row is None or channel not in ('default', 'baidu'):
        raise Http404()
    return resource_download_response(row, channel)


def resource_download_response(row, channel):
    data = resource_data(row, public=True)
    if channel == 'baidu':
        return external_download(download_targets(data)[1])
    slug = row.slug
    synced = registry().get(slug)
    _, packages = site_delivery() if row.builtin else ('', {})
    target, _ = download_targets(data, synced, slug in packages)
    if target == 'release':
        path = release_file(slug, synced)
        return FileResponse(path.open('rb'), as_attachment=True, filename=synced['filename'],
                            content_type='application/octet-stream')
    if target == 'embedded':
        package = packages[slug]
        return FileResponse(io.BytesIO(base64.b64decode(package['base64'], validate=True)),
                            as_attachment=True, filename=package['filename'], content_type='application/octet-stream')
    upload = getattr(row, 'submission', None)
    if upload and target == f'/downloads/resources/{slug}':
        if upload.status != UploadSubmission.Status.APPROVED:
            raise Http404()
        return submission_attachment(upload)
    filename = data.get('filename', '')
    if target and target == attachment_url(filename):
        return local_attachment(filename)
    return external_download(target)


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_welcome(request, identity, channel='default'):
    row = WelcomeDownload.objects.filter(pk=identity, visible=True).first()
    if channel not in ('default', 'baidu') or row is None or (row.resource_slug and not published_resources().filter(slug=row.resource_slug).exists()):
        raise Http404()
    direct, baidu = welcome_targets(row)
    return external_download(direct if channel == 'default' else baidu)


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_addin(request, slug, channel):
    row = published_resources().filter(slug=slug, builtin=True).first()
    if row is None or channel not in ('default', 'baidu', 'quark'):
        raise Http404()
    if channel == 'quark':
        return external_download(installer_channels(resource_data(row, public=True), slug).get(channel))
    return resource_download_response(row, channel)
