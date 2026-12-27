"""Invoice options, folder-scoped grants and existing-library safeguards."""
import hashlib
import json
from pathlib import Path

from django.conf import settings
from django.core.exceptions import PermissionDenied, ValidationError
from django.http import Http404
from .authority import can, INVOICE_CAPS
from .download_policy import permitted_learning
from .models import (FolderInvoicePolicy, InvoiceDocument, LearningItem, SiteSettings,
                     Resource, UploadFieldSnapshot, User)
from .folder_rules import effective_folder_rule

UPLOAD_DEFAULTS = dict(invoice_method='ocr', attachment_method='ocr', attachment_fields=['amount'],
                       attachment_keywords='', attachment_tag='')
DEFAULT = dict(**UPLOAD_DEFAULTS, ocr=False, cloud=False, verify=False, mode='smart', material='only',
               manual=True, scope='site', duplicate='review', interval=0,
               retention=30, template='{公共字段}_{张数}张_{合计}元', mapping={},
               daily=0, budget=0, void='hold', partial='hold')
OPTIONS = {'invoice_ocr': ('ocr','cloud','material','template','mapping',*UPLOAD_DEFAULTS),
           'invoice_verify': ('verify','mode','manual','scope','duplicate','interval','retention','void','partial'),
           'invoice_cost': ('daily','budget')}
CHOICES = dict(invoice_method=['ocr','manual'], attachment_method=['ocr','manual'], mode=['smart','strict','loose'], material=['only','mixed','any'],
               duplicate=['block','link','review'], scope=['site','folder'],
               void=['hold','reject'], partial=['hold','reject'])
LABELS = dict(number='发票号码', date='开票日期', total='价税合计', buyer='购买方名称',
              buyer_tax='购买方税号', seller='销售方名称', seller_tax='销售方税号',
              net='不含税金额', tax='税额', code='发票代码', check='校验码后六位', type='票种')
ALIASES = {**{v:k for k,v in LABELS.items()}, '金额':'total','价税合计金额':'total',
           '发票金额':'total','发票日期':'date','发票号':'number','销售方':'seller',
           '购买方':'buyer','购方税号':'buyer_tax','销方税号':'seller_tax'}
STATES = dict(draft='待确认', pending='待核验', retry='待重试', review='待复核', duplicate='重复待复核',
              approval='待投稿审核', accepted='已入库', linked='关联留档', rejected='已拒绝',
              void='作废或红冲', partial='部分红冲', mismatch='信息不一致', missing='查无此票',
              archived='异常留档', blocked='重复拦截')
RELEASED = ('accepted','linked')


def require(condition, message):
    if not condition:
        raise ValidationError(message)


def stamp(data):
    return hashlib.sha256(json.dumps(data, sort_keys=True, default=str).encode()).hexdigest()


def private(name):
    path = settings.RUNTIME_ROOT/'invoice-private'
    path.mkdir(mode=0o700, exist_ok=True)
    return path/name


def original(doc):
    return private(doc.pk.hex + Path(doc.original).suffix.lower())


def folder_for(user, pk):
    row = permitted_learning(LearningItem.active().filter(kind='folder'), user).filter(pk=pk).first()
    if not row:
        raise Http404
    return row


def chain(folder):
    while folder:
        yield folder
        folder = folder.parent


def option(folder):
    for row in chain(folder):
        policy = getattr(row,'invoice_config',None)
        if policy and policy.options:
            merged = {**DEFAULT, **policy.options}
            if merged.get('scope') not in ('site', 'folder'):
                merged['scope'] = 'folder'
            merged.pop('related', None)
            return merged
    return DEFAULT.copy()


def allowed(user, folder, cap):
    if not can(user, cap):
        return False
    # Callers resolve visible folders before checking capabilities. Only
    # folder_export keeps the separate, inherited per-directory grants.
    if user.is_superuser or cap.startswith('invoice_'):
        return True
    for row in chain(folder):
        policy = getattr(row,'invoice_config',None)
        own = policy.grants.get(str(user.pk),{}) if policy else {}
        if cap in own:
            return own[cap] is True
    return False


def tree(user):
    items = {x.pk:x for x in permitted_learning(
        LearningItem.active().filter(kind='folder').select_related('invoice_config','folder_rule'), user)}
    for row in items.values():
        if row.parent_id:
            row._state.fields_cache['parent'] = items.get(row.parent_id)
    return items


def auto_mapping(rule):
    if not rule:
        return {}
    return {f['key']: ALIASES.get(f['label'], 'common') for f in rule.fields}


def mapping(rule, opts):
    if not rule:
        return {}
    return {f['key']:opts['mapping'].get(f['key'], ALIASES.get(f['label'],'common')) for f in rule.fields}


def public(folder):
    opts = option(folder)
    if not (opts['ocr'] or opts['verify']):
        return None
    rule = effective_folder_rule(folder)['rule']
    if not rule:
        return None
    return dict(**{k:opts[k] for k in UPLOAD_DEFAULTS}, verify=opts['verify'], cloud=opts['cloud'], material=opts['material'],
                mapping=mapping(rule,opts), labels=LABELS, template=opts['template'], has_rule=True)


def update_config(user, folder, data):
    row,_ = FolderInvoicePolicy.objects.select_for_update().get_or_create(folder=folder)
    if 'grants' in data:
        if not user.is_superuser:
            raise PermissionDenied
        grants = data['grants']
        require(isinstance(grants,dict),'授权格式无效')
        staff = {str(k) for k in User.objects.filter(is_staff=True).values_list('pk',flat=True)}
        for uid, flags in grants.items():
            require(uid in staff and isinstance(flags,dict) and
                    all(k in INVOICE_CAPS and type(v) is bool for k,v in flags.items()),'请检查授权范围')
        row.grants = {**grants,'publication':row.grants.get('publication','inherit')}
    if 'publication' in data:
        if not can(user,'rules') or not can(user,'review'):
            raise PermissionDenied
        require(data['publication'] in ('inherit','direct','manual'),'发布规则无效')
        row.grants['publication']=data['publication']
    if 'options' in data:
        changes = data['options']
        require(isinstance(changes,dict),'配置格式无效')
        opts = option(folder)
        for k,v in changes.items():
            if k == 'related':
                continue
            if not any(k in keys and allowed(user,folder,cap) for cap,keys in OPTIONS.items()):
                raise PermissionDenied
            require(type(v) is type(DEFAULT[k]), '配置类型错误')
            if k in CHOICES:
                require(v in CHOICES[k], '选项无效')
            if type(v) is int:
                require(0 <= v <= (3650 if k in ('interval','retention') else 10000000),'请输入有效上限')
            if k=='retention':
                require(v>=1,'保留期至少一天')
            if k=='attachment_fields':
                from .invoice_ocr import ATTACHMENT_FIELDS
                require(1 <= len(v) <= 6 and all(isinstance(i,str) and i in ATTACHMENT_FIELDS for i in v)
                        and len(v)==len(set(v)), '请选择有效的 OCR 匹配字段')
            if k=='attachment_tag':
                from .folder_rules import clean_attachment_tag
                raw = v.strip()
                v = clean_attachment_tag(raw, effective_folder_rule(folder)['rule'])
                require(not raw or (v and raw.lstrip('—-_－·• ') == v), '后缀请填写不超过 20 字的合法标签')
            if k=='attachment_keywords':
                import re
                words = [s.strip() for s in re.split(r'[,，、;；]',v) if s.strip()]
                require(len(words)<=8 and all(len(s)<=30 for s in words), '最多 8 个关键词，每个不超过 30 字')
                v = ', '.join(words)
            if k=='mapping':
                require(all(i in [*LABELS,'common','page'] for i in v.values()),'字段映射无效')
            if k=='template':
                require(0<len(v.strip())<=140 and not any(c in v for c in r'\/:*?"<>|'),'模板含非法字符')
            opts[k] = v
        if opts.get('ocr') or opts.get('verify'):
            require(effective_folder_rule(folder)['rule'] is not None,
                    '请先在「资源与管理 → 规则文件夹」中为该目录关联规则文件夹，再启用发票规则')
        if row.options or opts != option(folder):
            row.options = opts
    if data.get('inherit'):
        if not (can(user,'invoice_ocr') or can(user,'invoice_verify')):
            raise PermissionDenied
        row.options = {}
    row.save()


def key(item):
    return 'res:'+item.slug if isinstance(item,Resource) else 'file:'+str(item.pk)


def capture(item, rule, values, filename, sub=False):
    if not rule:
        return
    if isinstance(values,list):
        values = dict(zip((f['key'] for f in rule.fields),values))
    if values:
        UploadFieldSnapshot.objects.update_or_create(identity=('sub:'+str(item.pk) if sub else key(item)),
            defaults=dict(filename=filename[:180], schema=rule.fields, values=values))


def guard_upload(folder):
    """Manual invoice and attachment uploads are allowed in invoice folders via the unified upload dialog."""
    return None


def guard_move(item, target):
    if isinstance(item,LearningItem) and item.kind=='folder':
        ids = {item.pk}
        while True:
            sub = set(LearningItem.active().filter(parent_id__in=ids,kind='folder').values_list('pk',flat=True))-ids
            if not sub:
                break
            ids |= sub
        require(not option(target)['verify'] and not option(item)['verify'] and
                not InvoiceDocument.objects.filter(folder_id__in=ids).exists() and
                not any(c.options or set(c.grants)-{'publication'}
                        for c in FolderInvoicePolicy.objects.filter(folder_id__in=ids)),
                '含发票或独立授权的目录须先复核授权及原件，不能直接移动')
    else:
        guard_upload(target)
        require(not InvoiceDocument.objects.filter(published=key(item)).exists(),
                '已关联发票的文件不能脱离核验目录移动')


def guard_file(item):
    if InvoiceDocument.objects.filter(published=key(item)).exclude(stage='released').exists():
        raise PermissionDenied('原件暂不可下载')


def publication(folder):
    for x in chain(folder):
        policy=getattr(x,'invoice_config',None)
        if policy and policy.grants.get('publication') in ('direct','manual'):
            return policy.grants['publication']
    return 'manual'


def direct(user,folder):
    return bool(user and user.is_active and (user.is_staff or publication(folder)=='direct'))


def publish_if_direct(user,item,folder):
    from django.db import transaction
    from django.utils import timezone
    from .models import UploadSubmission,AuditEvent
    from .submissions import publish_submission
    if not direct(user,folder):
        return
    with transaction.atomic():
        item.status=UploadSubmission.Status.APPROVED
        item.reviewed_at=timezone.now()
        item.review_note='管理员直接发布' if user.is_staff else '文件夹免审核发布'
        item.resource=publish_submission(item,item.category,folder=folder)
        item.save(update_fields=['resource','status','reviewed_at','review_note'])
        UploadFieldSnapshot.objects.filter(identity='sub:'+str(item.pk)).update(identity=key(item.resource))
        AuditEvent.objects.create(actor=user,action='upload.direct',target=str(item.pk))
