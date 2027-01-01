"""Durable jobs. Network and OCR work never run inside a request transaction."""
from datetime import datetime,timedelta
from decimal import Decimal
import hashlib
import logging
import re
import threading
import time
from pathlib import Path
from django.core.exceptions import ValidationError
from django.core.files import File
from django.db import transaction,close_old_connections,OperationalError
from django.utils import timezone
from . import invoice_ocr as ocr
from .invoice_policy import (RELEASED,LABELS,require,option,original,key,private,folder_for,
                             mapping,effective_folder_rule,stamp)
from .models import (InvoiceDocument,InvoiceRecord,InvoiceTask,InvoiceEvent,LearningItem,
                     Resource,SiteSettings,UploadFieldSnapshot,UploadSubmission,Category,User)
from .folder_rules import (allocate_unique_rule_filename, compose_filename, is_single_required_rule,
                           next_timestamp_collision_name, validate_field_value)
from .learning import insert_item
from .submissions import store_upload,publish_submission,storage_path

log=logging.getLogger(__name__)
DELAYS=(60,300,1800)


def enqueue(user,kind,payload,token=None):
    return InvoiceTask.objects.create(owner=user,kind=kind,payload=payload,key=token,due=timezone.now())


def record(r,state,note,actor=None,**details):
    r.state=state
    r.reason=note[:190]
    if state not in RELEASED:
        r.effective=None
    r.save()
    InvoiceEvent.objects.create(record=r,state=state,actor=actor,note=note[:245],details=details)


def eligible(r,opts,reason,actor=None,**details):
    from .invoice_policy import direct, publication
    owner=r.document.owner
    reassigned=bool((r.document.options or {}).get('owner_reassigned'))
    direct_ok=direct(owner,r.document.folder) or (
        reassigned and owner is not None and owner.removed_at is None
        and owner.registration_status==User.RegistrationStatus.APPROVED
        and (owner.is_staff or publication(r.document.folder)=='direct')
    )
    if opts['manual'] and not direct_ok and r.booked is None and r.state!='approval':
        record(r,'approval',reason+'，待投稿审核',actor,**details)
        return
    if r.duplicate_id:
        if r.duplicate.state!='accepted' or any(
                r.fields.get(k)!=r.duplicate.fields.get(k) for k in ('number','code','total','date','buyer_tax','seller_tax')):
            record(r,'duplicate','原票状态或要素发生变化，待复核',actor,**details)
        else:
            record(r,'linked',reason+'，关联留档，不重复计入',actor,**details)
        return
    if r.booked is None:
        r.booked=r.amount
    r.effective=r.amount
    if opts['verify'] and opts['interval'] and r.kind=='invoice':
        r.due=timezone.now()+timedelta(days=opts['interval'])
    record(r,'accepted',reason,actor,**details)


def rule_token(rule):
    return stamp([rule.pk,rule.fields,rule.separator,rule.allowed_extensions]) if rule else ''


def _folder_used_name_keys(folder,*,exclude_doc_id=None):
    if folder.library=='learning':
        used=set(LearningItem.active().filter(parent=folder).values_list('name_key',flat=True))
    else:
        used={str(r.data.get('filename') or r.data.get('name') or '').casefold()
              for r in Resource.active().filter(library_folder=folder)}
    docs=InvoiceDocument.objects.filter(folder=folder,stage__in=('pending','partial','released'))
    if exclude_doc_id is not None:
        docs=docs.exclude(pk=exclude_doc_id)
    for fname in docs.values_list('filename',flat=True):
        if fname:
            used.add(fname.casefold())
    return used


def update_doc(d,*,actor=None):
    states=set(d.pages.values_list('state',flat=True))
    done=states and states.issubset(RELEASED)
    d.stage='released' if done else 'partial' if states.intersection(RELEASED) else 'pending'
    d.save(update_fields=['stage'])
    if done and not d.published:
        opts=option(d.folder)
        rule=effective_folder_rule(d.folder)['rule']
        require(rule_token(rule)==d.options.get('rule') and
                all(opts[k]==d.options[k] for k in ('verify','manual','material','mode')),
                '目标规则已变化，需复核后重新提交')
        reassigned=bool((d.options or {}).get('owner_reassigned'))
        if reassigned:
            require(d.owner and d.owner.removed_at is None and d.owner.registration_status==User.RegistrationStatus.APPROVED,
                    '上传账号不可用或已被删除')
            if actor is not None:
                folder_for(actor,d.folder_id)
            else:
                require(LearningItem.active().filter(pk=d.folder_id,kind='folder').exists(),'目标文件夹已不存在')
        else:
            require(d.owner and d.owner.is_active,'上传账号已停用')
            folder_for(d.owner,d.folder_id)
        require(hashlib.sha256(original(d).read_bytes()).hexdigest()==d.digest,'原件校验失败')
        name=d.filename
        suffix=Path(name).suffix
        with File(original(d).open('rb'),name=name) as upload:
            if d.folder.library=='learning':
                if LearningItem.active().filter(parent=d.folder,name_key=name.casefold()).exists():
                    if rule:
                        used=set(LearningItem.active().filter(parent=d.folder).values_list('name_key',flat=True))
                        name=next_timestamp_collision_name(rule,name,used)
                    else:
                        name=name[:-len(suffix)][:140]+'_'+d.pk.hex[:8]+suffix
                item=insert_item(d.owner,d.folder,name,upload)
                item.review_status='approved'
                item.save(update_fields=['review_status'])
            else:
                category=Category.objects.get(slug=d.folder.library,visible=True)
                sub=UploadSubmission(category=category,category_name=category.name,uploader=d.owner,
                    uploader_name=d.owner.username,target_folder=d.folder_id,title=name[:100],
                    status='approved',size=upload.size,filename=name,reviewed_at=timezone.now())
                store_upload(storage_path(sub),upload,sub.save)
                item=publish_submission(sub,category,folder=d.folder)
                sub.resource=item
                sub.save(update_fields=['resource'])
            d.published=key(item)
            d.filename=name
            d.save(update_fields=['published','filename'])


def duplicate(r,opts):
    qs=InvoiceRecord.objects.filter(identity=r.identity,document__stage__in=['pending','partial','released']).exclude(
        pk=r.pk).exclude(state__in=['rejected','blocked','linked','duplicate','draft'])
    if opts['scope']!='site':
        qs=qs.filter(document__folder_id=r.document.folder_id)
    return qs.order_by('pk').first()


def cancel_doc_tasks(doc):
    page_ids=list(doc.pages.values_list('pk',flat=True))
    targets={str(doc.pk),*page_ids,*(str(i) for i in page_ids)}
    ids=[t.pk for t in InvoiceTask.objects.filter(status__in=('waiting','running'),kind__in=('scan','verify'))
         if isinstance(t.payload,dict) and t.payload.get('id') in targets]
    if ids:
        InvoiceTask.objects.filter(pk__in=ids).update(status='cancelled',key=None,updated=timezone.now())


@transaction.atomic
def trash_published(item,actor=None):
    ident=key(item)
    docs=list(InvoiceDocument.objects.select_for_update().filter(published=ident).exclude(stage='trashed'))
    for d in docs:
        cancel_doc_tasks(d)
        d.stage='trashed'
        d.save(update_fields=['stage'])
    return len(docs)


@transaction.atomic
def restore_published(item,actor=None):
    ident=key(item)
    docs=list(InvoiceDocument.objects.select_for_update().filter(published=ident,stage='trashed'))
    for d in docs:
        opts=option(d.folder)
        rows=list(d.pages.select_for_update().order_by('page'))
        for r in rows:
            if r.kind=='invoice' and r.state=='accepted' and r.identity:
                other=duplicate(r,opts)
                if other:
                    r.duplicate=other
                    record(r,'duplicate','从回收站恢复时检测到已存在同号有效发票，待复核',actor)
        states={r.state for r in rows}
        d.stage='released' if (states and states.issubset(RELEASED)) else ('partial' if states.intersection(RELEASED) else 'pending')
        d.save(update_fields=['stage'])
    return len(docs)


@transaction.atomic
def purge_published(item):
    ident=key(item)
    docs=list(InvoiceDocument.objects.select_for_update().filter(published=ident))
    for d in docs:
        cancel_doc_tasks(d)
        original(d).unlink(missing_ok=True)
        d.delete()
    UploadFieldSnapshot.objects.filter(identity=ident).delete()
    return len(docs)


def linked_attachment_records(record_pks, folder_id=None):
    targets = {f'rec:{pk}' for pk in (record_pks or ()) if pk is not None}
    if not targets:
        return []
    qs = InvoiceRecord.objects.select_related('document').filter(
        kind='attachment', document__stage__in=('released', 'partial', 'pending')
    )
    if folder_id is not None:
        qs = qs.filter(document__folder_id=folder_id)
    return [r for r in qs.order_by('pk') if isinstance(r.fields, dict) and r.fields.get('matched_invoice_id') in targets]


@transaction.atomic
def delete_document(user,record_pk,*,cascade_attachments=True):
    from . import recycle
    row=InvoiceRecord.objects.select_related('document__folder').filter(pk=record_pk).first()
    if not row:
        return None
    doc=InvoiceDocument.objects.select_for_update().get(pk=row.document_id)
    require(doc.stage in ('released','partial','pending'),'当前状态不支持删除')
    inv_pks=list(doc.pages.filter(kind='invoice').values_list('pk',flat=True)) if cascade_attachments else []
    folder_id=doc.folder_id
    cancel_doc_tasks(doc)
    pages=doc.pages.count()
    name=doc.filename or doc.original
    doc_id=str(doc.pk)
    outcome=None
    if doc.published:
        prefix,ident=doc.published.split(':',1)
        if prefix=='file':
            target=LearningItem.objects.select_for_update().filter(pk=ident).first()
            if target:
                if target.trashed_at is None:
                    recycle.trash(target,user)
                doc.stage='trashed'
                doc.save(update_fields=['stage'])
                outcome=dict(mode='trashed',pages=pages,name=name,doc_id=doc_id,
                             target_kind='learning',target_id=str(target.pk))
        elif prefix=='res':
            target=Resource.objects.select_for_update().filter(slug=ident).first()
            if target:
                if target.trashed_at is None:
                    recycle.trash(target,user)
                doc.stage='trashed'
                doc.save(update_fields=['stage'])
                outcome=dict(mode='trashed',pages=pages,name=name,doc_id=doc_id,
                             target_kind='resource',target_id=target.slug)
    if outcome is None:
        original(doc).unlink(missing_ok=True)
        if doc.published:
            UploadFieldSnapshot.objects.filter(identity=doc.published).delete()
        doc.delete()
        outcome=dict(mode='deleted',pages=pages,name=name,doc_id=doc_id,target_kind='',target_id='')
    removed_atts=[]
    if cascade_attachments and inv_pks:
        seen_att_docs={doc.pk}
        for att in linked_attachment_records(inv_pks,folder_id=folder_id):
            if att.document_id in seen_att_docs:
                continue
            seen_att_docs.add(att.document_id)
            att_info=delete_document(user,att.pk,cascade_attachments=False)
            if att_info:
                removed_atts.append(att_info)
    outcome['attachments_removed']=len(removed_atts)
    outcome['removed_attachments']=removed_atts
    return outcome


def clean_invoice(data):
    require(isinstance(data,dict),'缺少票面信息')
    f={k:ocr.normalize(data.get(k,''))[:160] for k in LABELS}
    require(f['type'] in ocr.TYPES,'请选择支持的票种')
    digital=f['type'].startswith('elec_invoice_')
    require(re.fullmatch(r'[0-9]{20}' if digital else r'[0-9]{8}',f['number']),'请核对发票号码')
    if not digital:
        require(re.fullmatch(r'[0-9]{10,12}',f['code']),'请核对发票代码')
        if f['type']!='special':
            require(re.fullmatch(r'[0-9]{6}',f['check']),'请填写六位校验码')
        else:
            require(f['net'],'请填写不含税金额')
    f['date']=re.sub(r'[-./年月日]','',f['date'])
    try:
        datetime.strptime(f['date'],'%Y%m%d')
        require(len(f['date'])==8,'请核对日期')
    except ValueError:
        raise ValidationError('开票日期格式应为 YYYYMMDD')
    for k in ('total','tax','net'):
        v=f[k].replace(',','').replace('¥','')
        if v or k=='total':
            require(re.fullmatch(r'-?[0-9]{1,15}(?:\.[0-9]{1,2})?',v),'请核对'+LABELS[k])
            f[k]=format(Decimal(v),'.2f')
    if f['tax'] and f['net']:
        require(Decimal(f['total'])==Decimal(f['tax'])+Decimal(f['net']),'价税合计与税额、未税金额不一致')
    return f


def decide_duplicate(r,opts):
    other=duplicate(r,opts)
    if not other:
        return False
    r.duplicate=other
    status={'block':'blocked','link':'linked','review':'duplicate'}[opts['duplicate']]
    if status=='linked' and (other.state!='accepted' or any(
            r.fields.get(k)!=other.fields.get(k) for k in ('number','code','total','date','buyer_tax','seller_tax'))):
        status='duplicate'
    if status=='linked':
        # Keep the reference through OCR, verification and any required approval.
        return False
    record(r,status,{'duplicate':'疑似重复，待复核','linked':'关联留档，不重复计入','blocked':'重复提交，已拦截'}[status])
    return True


@transaction.atomic
def submit(user,pk,pages):
    # Serialize duplicate claims across different uploads before reserving page identities.
    mutex,_=SiteSettings.objects.get_or_create(key='invoice_claims')
    SiteSettings.objects.filter(pk=mutex.pk).update(data={})
    d=InvoiceDocument.objects.select_for_update().get(pk=pk,owner=user)
    if d.stage in ('partial','pending','released'):
        return d
    folder=folder_for(user,d.folder_id)
    rule=effective_folder_rule(folder)['rule']
    opts=option(folder)
    require(d.stage=='draft' and d.options==dict(opts,rule=rule_token(rule)),'规则或任务已变化，请刷新后重试')
    rows=list(d.pages.order_by('page'))
    require(isinstance(pages,list) and len(pages)==len(rows)>0,'请确认全部页面')
    maps=mapping(rule,opts)
    d.stage='pending'
    d.save(update_fields=['stage'])
    total=Decimal(0)
    names=[]
    common={}
    used_keys=_folder_used_name_keys(folder,exclude_doc_id=d.pk) if rule else set()
    for r,form in zip(rows,pages):
        require(isinstance(form,dict) and isinstance(form.get('values'),dict),'页面字段无效')
        kind=form.get('kind')
        require(kind in ('invoice','attachment') and r.initial['kind']!='split','同页多票请先拆分，其他页面需选择类型')
        r.kind=kind
        if kind=='attachment':
            require(opts['material']!='only','仅允许发票')
            r.name=f'附件_{r.page}'
            if r.initial['kind']!='attachment':
                record(r,'review','分类有疑点，需复核原件',user)
            else:
                eligible(r,opts,'关联附件',user)
            continue
        r.fields=clean_invoice(form['data'])
        r.identity=r.fields['code']+'/'+r.fields['number'] if len(r.fields['number'])==8 else r.fields['number']
        r.amount=Decimal(r.fields['total'])
        total+=r.amount
        if rule:
            for field in rule.fields:
                k=field['key']
                val=r.fields.get(maps[k],form['values'].get(k,''))
                r.values[k]=validate_field_value(field,val,rule.separator)
                if maps[k]=='common':
                    common.setdefault(field['label'],set()).add(r.values[k])
            r.name=allocate_unique_rule_filename(rule,d.original,r.values,used_keys)
            used_keys.add(r.name.casefold())
        else:
            r.name=d.original[:160]
        names.append(r.name)
        if decide_duplicate(r,opts):
            continue
        if opts['verify']:
            record(r,'pending','已提交验真',user,submitted=r.fields)
            enqueue(user,'verify',{'id':r.pk},f'verify-{r.pk}')
        else:
            eligible(r,opts,'仅识别，未验真',user,submitted=r.fields)
    require(names or opts['material']=='any','至少需要一张发票')
    d.filename=names[0] if len(rows)==1 and names else d.original[:160]
    if len(rows)>1 and names:
        vals={k:next(iter(v)) if len(v)==1 else '多项' for k,v in common.items()}
        vals.update({'公共字段':'_'.join(v for v in vals.values() if v) or '发票','张数':str(len(names)),'合计':f'{total:.2f}'})
        stem=re.sub(r'\{([^{}]+)\}',lambda m:vals.get(m[1],''),opts['template']).strip(' _.')
        require(stem and len(stem)<=150,'请检查汇总命名模板或精简公共字段')
        d.filename=stem+Path(d.original).suffix.lower()
    d.save(update_fields=['filename'])
    update_doc(d)
    return d


def confirm_original(r):
    if r.initial['kind']!='invoice':
        return False
    mismatch=[k for k,v in r.fields.items() if (v or r.initial['data'].get(k)) and
              ocr.normalize(r.initial['data'].get(k,''))!=v]
    if mismatch:
        found=ocr.scan(r.document,r.page)
        if any(ocr.normalize(found['data'].get(k,''))!=r.fields[k] for k in mismatch):
            return False
    return bool(r.fields.get('buyer') and r.fields.get('seller'))


def execute_verify(record_pk,*,manual=False,actor=None,retries_left=0,skip_original_check=False):
    r=InvoiceRecord.objects.select_related('document__folder').get(pk=record_pk)
    if r.document.stage not in ('pending','partial','released'):
        return r
    prior=r.state
    allowed_states=(('pending','retry','accepted','review','approval','missing','mismatch','partial','archived')
                    if manual else ('pending','retry','accepted'))
    if prior not in allowed_states:
        if manual:
            require(False,'当前状态不支持验真')
        return r
    if r.kind!='invoice':
        if manual:
            require(False,'仅发票记录可发起验真')
        return r
    opts=option(r.document.folder)
    if not manual:
        require(opts['verify'],'文件夹已关闭核验，需人工复核')
    admin_corrected=manual and (skip_original_check or r.events.filter(details__action='correct').exists())
    matches=True if admin_corrected else confirm_original(r)
    if not manual and opts['mode']=='strict' and not matches:
        with transaction.atomic():
            row=InvoiceRecord.objects.select_for_update().get(pk=r.pk)
            if row.state==prior:
                record(row,'review','票面与提交信息不一致，需复核原件后再验真',actor)
                update_doc(row.document,actor=actor)
        return InvoiceRecord.objects.get(pk=r.pk)
    try:
        result,detail=ocr.verify(r.document.folder,r.fields)
    except ocr.Unavailable as exc:
        with transaction.atomic():
            row=InvoiceRecord.objects.select_for_update().get(pk=r.pk)
            if row.state!=prior:
                return row
            if prior=='accepted':
                if manual:
                    row.reason=('验真失败：'+str(exc))[:190]
                    row.save(update_fields=['reason'])
                else:
                    row.due=timezone.now()+timedelta(days=1)
                    row.save(update_fields=['due'])
                InvoiceEvent.objects.create(record=row,state='retry',actor=actor,
                    note=('手动验真失败 · ' if manual else '历史复验待重试 · ')+str(exc))
            elif not manual:
                record(row,'retry' if retries_left>0 else 'review',str(exc),actor)
            else:
                row.reason=('验真失败：'+str(exc))[:190]
                row.save(update_fields=['reason'])
                InvoiceEvent.objects.create(record=row,state='retry',actor=actor,note='手动验真失败 · '+str(exc))
        raise
    with transaction.atomic():
        doc=InvoiceDocument.objects.select_for_update().get(pk=r.document_id)
        r=InvoiceRecord.objects.select_for_update().get(pk=r.pk)
        if r.state!=prior or doc.stage not in ('pending','partial','released'):
            return r
        r.checked=timezone.now()
        r.due=None
        details=dict(provider=detail,original_matches=matches,previous=str(r.effective))
        strict_unmatched=(not matches) and (not manual or (opts['verify'] and opts['mode']=='strict'))
        if result=='ok' and not strict_unmatched:
            if prior=='accepted':
                if r.booked is None:
                    r.booked=r.amount
                r.effective=r.amount
                if opts['verify'] and opts['interval']:
                    r.due=timezone.now()+timedelta(days=opts['interval'])
                record(r,'accepted','核验通过',actor,**details)
            else:
                eligible(r,opts,'核验通过',actor,**details)
        else:
            status='review' if result=='ok' else result
            note={'review':'需复核原件或票据状态','void':'已作废或全额红冲','partial':'部分红冲，需核实金额',
                  'missing':'查无此票，待核实','mismatch':'信息不一致'}[status]
            if detail.get('message') and detail['message'] not in note:
                note=(note+' · '+detail['message'])[:190]
            if status in ('void','partial') and opts[status]=='reject':
                status='rejected'
            elif opts['mode']=='loose' and status in ('mismatch','missing'):
                status='archived'
            record(r,status,note,actor,**details)
        update_doc(doc,actor=actor)
        return r


def verify_task(task):
    manual=bool(task.payload.get('manual'))
    execute_verify(task.payload['id'],manual=manual,actor=task.owner if manual else None,
                   retries_left=max(0,len(DELAYS)-task.tries))


def verify_now(user,record_pk,*,skip_original_check=False):
    return execute_verify(record_pk,manual=True,actor=user,retries_left=0,skip_original_check=skip_original_check)


def queue_verify(user,record_pk):
    key_name=f'manual-{record_pk}'
    existing=InvoiceTask.objects.filter(key=key_name,status__in=('waiting','running')).first()
    if existing:
        return existing
    return enqueue(user,'verify',{'id':record_pk,'manual':True},key_name)


@transaction.atomic
def review(user,pk,action,note,offset=''):
    doc=InvoiceDocument.objects.select_for_update().get(pages__pk=pk)
    r=InvoiceRecord.objects.select_for_update().get(pk=pk)
    opts=option(doc.folder)
    if action!='retry':
        require(len(note.strip())>=2 and len(note)<=190,'请填写复核依据或处理说明')
    else:
        note=(note or '').strip()[:190] or '手动发起百度发票验真'
    require(r.state not in ('draft','pending','blocked','void','rejected'),'当前状态不支持该操作')
    old=r.state
    if action=='reject':
        record(r,'rejected',note,user,previous=old)
    elif action=='link':
        require(r.state=='duplicate' and r.duplicate and r.duplicate.state=='accepted','仅能关联有效的历史发票')
        record(r,'linked','复核关联 · '+note,user)
    elif action=='retry':
        require(r.kind=='invoice','仅发票记录可发起验真')
        require(r.state!='duplicate','请先处理重复记录')
        if old!='accepted':
            record(r,'pending',note,user)
        queue_verify(user,r.pk)
    elif action=='pass':
        require(old in ('partial','review','approval','missing','archived','retry'),'此异常不能直接放行')
        if opts['mode']=='strict' and opts['verify'] and old in ('review','missing','archived','retry'):
            require(len(note.strip())>=6,'严格模式请记录人工查验依据（至少六字）')
        if old=='partial':
            require(re.fullmatch(r'\d{1,15}(\.\d{1,2})?',offset) and Decimal(0)<Decimal(offset)<r.amount,'请填写实际冲红金额')
            if r.booked is None:
                r.booked=r.amount
            r.effective=r.amount-Decimal(offset)
            r.due=None
            record(r,'accepted',note,user,offset=offset,previous=old)
        else:
            eligible(r,opts,note,user,previous=old)
    else:
        raise ValidationError('操作无效')
    update_doc(doc,actor=user)


def process(task):
    if task.kind=='export':
        from .folder_export import generate
        path=private(task.pk.hex+'.xlsx')
        generate(task.owner,task.payload,path,task)
    elif task.kind=='scan':
        d=InvoiceDocument.objects.get(pk=task.payload['id'])
        n=ocr.page_count(original(d))
        for i in range(1,n+1):
            if not InvoiceTask.objects.filter(pk=task.pk,status='running').exists():
                return
            fields=ocr.scan(d,i)
            InvoiceRecord.objects.update_or_create(document=d,page=i,defaults={'initial':fields})
            InvoiceTask.objects.filter(pk=task.pk).update(progress=int(i*95/n),updated=timezone.now())
        InvoiceDocument.objects.filter(pk=d.pk,stage='reading').update(stage='draft')
    else:
        verify_task(task)


def run_one():
    now=timezone.now()
    job=InvoiceTask.objects.filter(status='waiting',due__lte=now).order_by('due').first()
    if not job:
        return False
    job.tries+=1
    if not InvoiceTask.objects.filter(pk=job.pk,status='waiting').update(status='running',tries=job.tries,updated=now):
        return True
    values={'status':'done','progress':100,'key':None}
    try:
        process(job)
    except Exception as exc:
        msg='；'.join(exc.messages) if isinstance(exc,ValidationError) else str(exc) if isinstance(exc,ocr.Unavailable) else '处理失败，请检查服务日志或重试'
        if isinstance(exc,(ocr.Unavailable,OperationalError)) and job.tries<=len(DELAYS):
            values={'status':'waiting','message':msg,'due':timezone.now()+timedelta(seconds=DELAYS[job.tries-1])}
        else:
            if not isinstance(exc,(ocr.Unavailable,ValidationError)):
                log.error('invoice job %s failed: %s',job.pk,type(exc).__name__)
            values={'status':'failed','message':msg[:240],'key':None}
            if job.kind=='verify':
                InvoiceRecord.objects.filter(pk=job.payload['id'],state__in=['pending','retry']).update(state='review',reason=msg[:180])
            if job.kind=='scan':
                InvoiceDocument.objects.filter(pk=job.payload['id'],stage='reading').update(stage='failed',message=msg[:240])
    InvoiceTask.objects.filter(pk=job.pk,status='running').update(**values,updated=timezone.now())
    return True


def maintenance():
    now=timezone.now()
    InvoiceTask.objects.filter(status='running',updated__lt=now-timedelta(minutes=20)).update(status='waiting',due=now)
    for r in InvoiceRecord.objects.filter(state='accepted',kind='invoice',document__owner__isnull=False,
            document__stage__in=['pending','partial','released'],
            document__options__verify=True).select_related('document__folder','document__owner').iterator():
        opts=option(r.document.folder)
        if not opts['verify'] or not opts['interval'] or not r.checked:
            continue
        due=max(r.due or r.checked,r.checked+timedelta(days=opts['interval']))
        if due<=now and not InvoiceTask.objects.filter(payload__id=r.pk,kind='verify',status__in=['waiting','running']).exists():
            InvoiceTask.objects.get_or_create(key='periodic-'+str(r.pk),defaults=dict(
                owner=r.document.owner,kind='verify',payload={'id':r.pk},due=now+timedelta(seconds=30)))
    for job in InvoiceTask.objects.exclude(status__in=['running','waiting']).filter(updated__lt=now-timedelta(days=1)):
        if job.kind=='export':
            private(job.pk.hex+'.xlsx').unlink(missing_ok=True)
        job.delete()
    for d in InvoiceDocument.objects.filter(stage__in=['failed','draft','cancelled'],created__lt=now-timedelta(days=1)):
        if d.created < now-timedelta(days=d.options['retention']):
            original(d).unlink(missing_ok=True)
            d.delete()


_lock=threading.Lock()
_worker=None


def work_loop(stop):
    next_maintenance=0
    while not stop.is_set():
        try:
            close_old_connections()
            if time.monotonic()>=next_maintenance:
                maintenance()
                next_maintenance=time.monotonic()+300
            if not run_one():
                stop.wait(2)
        except Exception as exc:
            log.error('invoice worker: %s',type(exc).__name__)
            stop.wait(10)
        finally:
            close_old_connections()


def wake():
    global _worker
    from .runtime_workers import managed
    if managed():
        return
    with _lock:
        if not _worker or not _worker.is_alive():
            _worker=threading.Thread(target=work_loop,args=(threading.Event(),),daemon=True,name='invoice-worker')
            _worker.start()
