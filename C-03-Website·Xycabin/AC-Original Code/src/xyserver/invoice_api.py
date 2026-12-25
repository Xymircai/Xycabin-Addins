"""Session-authenticated invoice and folder export endpoints."""
from datetime import timedelta
from decimal import Decimal
import hashlib
import os
from pathlib import Path
import shutil
import tempfile
from django.db import transaction
from django.db.models import Count,Q,Sum
from django.http import JsonResponse,FileResponse,HttpResponse,Http404
from django.core.exceptions import PermissionDenied,ValidationError
from django.core.paginator import Paginator
from django.utils import timezone
from . import invoice_policy as p, invoice_jobs as jobs, invoice_ocr as ocr, folder_export
from .authority import INVOICE_CAPS, can
from .models import User,InvoiceTask,InvoiceRecord,InvoiceDocument,SiteSettings,FolderInvoicePolicy
from .learning import trail,organize_items
from .services import read_json
from .submissions import upload_filename,store_upload
from .folder_rules import check_allowed_extension,effective_folder_rule
from .views import endpoint,audit,catalog_category
from .download_policy import require_password

require=p.require


def check(ok):
    if not ok:
        raise PermissionDenied


def result(**data):
    return JsonResponse(data)


def num(value,low=1,high=100000000):
    require(str(value).isdigit() and low<=int(value)<=high,'请输入有效数字')
    return int(value)


def getdoc(user,pk):
    d=InvoiceDocument.objects.filter(pk=pk,owner=user).first()
    if not d:
        raise Http404
    p.folder_for(user,d.folder_id)
    return d


def report(user,data):
    folders=p.tree(user)
    ids=[k for k,f in folders.items() if any(p.allowed(user,f,i) for i in ('invoice_review','invoice_stats','invoice_original'))]
    mine=data.get('mine') is True
    qs=InvoiceRecord.objects.exclude(document__stage__in=['reading','draft','cancelled','failed','trashed'])
    if mine:
        qs=qs.filter(document__owner=user,document__folder_id__in=folders)
    else:
        check(bool(ids) or user.is_superuser)
        qs=qs.filter(document__folder_id__in=ids)
    if data.get('folder'):
        qs=qs.filter(document__folder_id=data['folder'])
    if data.get('q'):
        q=str(data['q']).strip()[:100]
        flt=Q(document__owner__username__icontains=q)|Q(document__filename__icontains=q)|Q(document__folder__name__icontains=q)
        for field in ('number','code','buyer','seller','buyer_tax','seller_tax'):
            flt|=Q(**{'fields__'+field+'__icontains':q})
        qs=qs.filter(flt)
    for k,field in [('from','fields__date__gte'),('to','fields__date__lte'),('uploadFrom','document__created__date__gte'),
                    ('uploadTo','document__created__date__lte'),('min','amount__gte'),('max','amount__lte')]:
        if data.get(k):
            v=data[k]
            if k in ('from','to'):
                v=v.replace('-','')
            if k in ('min','max'):
                v=folder_export.amounts(v)
                require(v is not None,'金额范围错误')
            qs=qs.filter(**{field:v})
    tab_counts=qs.aggregate(
        issues=Count('pk',filter=~Q(state__in=['accepted','linked','pending'])),
        approval=Count('pk',filter=Q(state='approval')),
        abnormal=Count('pk',filter=Q(state__in=['review','void','partial','mismatch','missing','archived','rejected'])),
        duplicate=Count('pk',filter=Q(state__in=['duplicate','blocked'])),
        retry=Count('pk',filter=Q(state='retry')),
        history=Count('pk',filter=Q(checked__isnull=False)),
        unverified=Count('pk',filter=Q(kind='invoice',state='accepted',checked__isnull=True)),
    )
    status=data.get('state')
    if status=='issues':
        qs=qs.exclude(state__in=['accepted','linked','pending'])
    elif status=='abnormal':
        qs=qs.filter(state__in=['review','void','partial','mismatch','missing','archived','rejected'])
    elif status=='duplicate_all':
        qs=qs.filter(state__in=['duplicate','blocked'])
    elif status=='history':
        qs=qs.filter(checked__isnull=False)
    elif status=='unverified':
        qs=qs.filter(kind='invoice',state='accepted',checked__isnull=True)
    elif status:
        qs=qs.filter(state=status)
    stats=qs.aggregate(total=Count('pk'),amount=Sum('effective'),ok=Count('pk',filter=Q(state='accepted')),
        waiting=Count('pk',filter=Q(state__in=['review','approval','retry','missing','pending'])),
        duplicate=Count('pk',filter=Q(state__in=['duplicate','linked','blocked'])),
        abnormal=Count('pk',filter=Q(state__in=['void','partial','mismatch'])))
    page=Paginator(qs.select_related('document__owner').order_by('-document__created','page'),
                   num(data.get('limit',30),1,200)).get_page(data.get('page',1))
    doc_ids=[r.document_id for r in page]
    page_counts=dict(InvoiceRecord.objects.filter(document_id__in=doc_ids).values('document_id').annotate(n=Count('pk')).values_list('document_id','n')) if doc_ids else {}
    entries=[]
    for r in page:
        d=r.document
        f=folders[d.folder_id]
        can_review=p.allowed(user,f,'invoice_review')
        entries.append(dict(id=r.pk,doc=d.pk,name=d.filename,page=r.page,pages=page_counts.get(d.pk,1),
            published=bool(d.published),kind=r.kind,owner=d.owner.username if d.owner else '',
            folder=f.name,state=r.state,reason=r.reason,fields=r.fields,amount=r.amount,effective=r.effective,
            booked=r.booked,checked=r.checked,created=d.created,due=r.due,stage=d.stage,
            original=p.allowed(user,f,'invoice_original'),detail=p.allowed(user,f,'invoice_stats') or can_review,
            review=can_review and (r.state!='approval' or can(user,'review')),
            can_delete=can_review,
            can_verify=can_review and r.kind=='invoice' and r.state not in ('draft','pending','blocked','rejected','void','duplicate','linked')))
    return result(items=entries,page=page.number,pages=page.paginator.num_pages,stats=stats,
                  tab_counts=tab_counts,states=p.STATES,labels=p.LABELS)


def usage(user,data):
    folder=p.folder_for(user,data['folder']) if data.get('folder') else None
    check(p.allowed(user,folder,'invoice_cost') if folder else user.is_superuser)
    if data.get('limits') is not None:
        check(user.is_superuser and not folder)
        limits=data['limits']
        vals={k:num(limits.get(k),0) for k in ('daily','budget')}
        for k in ('ocrPrice','verifyPrice'):
            amount=folder_export.amounts(limits.get(k))
            require(amount is not None and 0<=amount<=10000,'单价无效')
            vals[k]=str(amount.quantize(Decimal('.0001')))
        SiteSettings.objects.update_or_create(key='invoice_budget',defaults={'data':vals})
    limits=p.option(folder) if folder else (SiteSettings.objects.filter(key='invoice_budget').values_list('data',flat=True).first() or {})
    used=ocr.total_usage(folder)
    ratio=max(used['today']*100/limits['daily'] if limits.get('daily') else 0,
              float(used['estimate'])*100/limits['budget'] if limits.get('budget') else 0)
    baidu=ocr.public_baidu_config()
    unverified=0
    if not folder:
        unverified=InvoiceRecord.objects.filter(
            kind='invoice',state='accepted',checked__isnull=True,
            document__stage__in=['pending','partial','released']).count()
    return result(used=used,limits={k:limits.get(k,0) for k in ('daily','budget','ocrPrice','verifyPrice')},
        alert=max([k for k in (0,70,90,100) if ratio>=k]),
        tools={k:bool(shutil.which(k)) for k in ('pdftoppm','pdfinfo','pdftotext','tesseract')},
        configured=baidu['configured'],baidu=baidu,unverified_count=unverified)


@endpoint(['POST'],authenticated=True)
def api(request,op):
    user=request.user
    data=request.POST if op=='scan' else read_json(request)
    if op=='folders':
        check(user.is_staff)
        rows=p.tree(user)
        fs=[dict(id=f.pk,path=f.library+' / '+' / '.join(t['name'] for t in trail(f)),
                 caps=[k for k in INVOICE_CAPS if p.allowed(user,f,k)]) for f in rows.values()]
        return result(folders=[f for f in fs if f['caps'] or can(user,'rules') and can(user,'review')],caps=INVOICE_CAPS,can_publish=can(user,'rules') and can(user,'review'),
            staff=list(User.objects.filter(is_staff=True,is_superuser=False).values('id','username')) if user.is_superuser else [])
    if op=='policy':
        folder=p.folder_for(user,data.get('folder'))
        check(any(p.allowed(user,folder,k) for k in p.OPTIONS) or user.is_superuser or can(user,'rules') and can(user,'review'))
        if 'publication' in data or 'grants' in data or 'options' in data or data.get('inherit'):
            with transaction.atomic():
                p.update_config(user,folder,data)
                audit(request,'invoice.policy',folder.pk)
            folder=p.folder_for(user,folder.pk)
        rule=effective_folder_rule(folder)['rule']
        own=getattr(folder,'invoice_config',None)
        return result(options=p.option(folder),labels=p.LABELS,fields=rule.fields if rule else [],
                      grants={k:v for k,v in own.grants.items() if k!='publication'} if own and user.is_superuser else {},
                      publication=own.grants.get('publication','inherit') if own else 'inherit',
                      effective=p.publication(folder),inherited_publication=p.publication(folder.parent),can_publish=can(user,'rules') and can(user,'review'),
                      inherited=not bool(own and own.options))
    if op=='usage':
        return usage(user,data)
    if op=='baidu':
        check(user.is_superuser)
        baidu=ocr.save_baidu_config(data)
        audit(request,'invoice.baidu','main')
        return result(ok=True,baidu=baidu)
    if op=='baidu_test':
        check(user.is_superuser)
        service=data.get('service','ocr')
        require(service in ('ocr','verify'),'测试服务类型无效')
        try:
            reply=ocr.test_credentials(service=service,ak=data.get('ak',''),sk=data.get('sk',''))
        except ocr.Unavailable as exc:
            raise ValidationError(str(exc)) from None
        return result(**reply)
    if op=='verify':
        if data.get('list_unverified'):
            check(user.is_superuser)
            rows=list(InvoiceRecord.objects.select_related('document__folder').filter(
                kind='invoice',state='accepted',checked__isnull=True,
                document__stage__in=['pending','partial','released']).order_by('pk')[:500])
            items=[dict(id=r.pk,name=r.document.filename or r.document.original,page=r.page,
                        number=r.fields.get('number',''),folder=r.document.folder.name) for r in rows]
            return result(ok=True,items=items,total=len(items))
        if data.get('all_unverified'):
            check(user.is_superuser)
            rows=list(InvoiceRecord.objects.select_related('document__folder').filter(
                kind='invoice',state='accepted',checked__isnull=True,
                document__stage__in=['pending','partial','released']).order_by('pk')[:500])
            queued=0
            for r in rows:
                jobs.queue_verify(user,r.pk)
                queued+=1
            if queued:
                audit(request,'invoice.verify.batch',f'unverified:{queued}')
                jobs.wake()
            return result(ok=True,queued=queued,message=(f'已将 {queued} 条未验真发票加入后台验真队列，请稍后刷新查看结果' if queued else '当前没有待验真的发票'))
        if isinstance(data.get('ids'),list):
            ids=data['ids']
            require(0<len(ids)<=200,'请选择 1 至 200 条发票记录')
            pks=[num(x) for x in ids]
            rows=list(InvoiceRecord.objects.select_related('document__folder').filter(
                pk__in=pks,document__stage__in=['pending','partial','released']))
            queued=skipped=0
            for r in rows:
                folder=p.folder_for(user,r.document.folder_id)
                check(p.allowed(user,folder,'invoice_review'))
                if r.kind=='invoice' and r.state not in ('draft','pending','blocked','rejected','void','duplicate','linked'):
                    jobs.queue_verify(user,r.pk)
                    queued+=1
                else:
                    skipped+=1
            if queued:
                audit(request,'invoice.verify.batch',f'selected:{queued}')
                jobs.wake()
            return result(ok=True,queued=queued,skipped=skipped,
                          message=f'已将 {queued} 条发票加入验真队列'+(f'（跳过 {skipped} 条不可验真项）' if skipped else ''))
        r=InvoiceRecord.objects.select_related('document').filter(pk=num(data.get('id'))).first()
        if not r:
            raise Http404
        folder=p.folder_for(user,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review'))
        check(r.document.stage in ('released','partial','pending'))
        try:
            updated=jobs.verify_now(user,r.pk)
        except ocr.Unavailable as exc:
            raise ValidationError(str(exc)) from None
        audit(request,'invoice.verify',r.pk)
        return result(ok=True,id=updated.pk,name=updated.document.filename or updated.document.original,
                      number=updated.fields.get('number',''),state=updated.state,
                      state_label=p.STATES.get(updated.state,updated.state),
                      reason=updated.reason,checked=updated.checked)
    if op=='delete':
        if isinstance(data.get('ids'),list):
            ids=data['ids']
            require(0<len(ids)<=200,'请选择 1 至 200 条发票记录')
            pks=[num(x) for x in ids]
            rows=list(InvoiceRecord.objects.select_related('document').filter(
                pk__in=pks,document__stage__in=['released','partial','pending']).order_by('pk'))
            seen_docs=set()
            trashed=deleted=total_pages=0
            names=[]
            for r in rows:
                if r.document_id in seen_docs:
                    continue
                folder=p.folder_for(user,r.document.folder_id)
                check(p.allowed(user,folder,'invoice_review'))
                seen_docs.add(r.document_id)
                info=jobs.delete_document(user,r.pk)
                if not info:
                    continue
                if info['target_kind']=='learning':
                    audit(request,'learning.trash',info['target_id'])
                elif info['target_kind']=='resource':
                    audit(request,'resource.trash',info['target_id'])
                audit(request,'invoice.trash' if info['mode']=='trashed' else 'invoice.delete',info['doc_id'])
                if info['mode']=='trashed':
                    trashed+=1
                else:
                    deleted+=1
                total_pages+=info['pages']
                names.append(info['name'])
            return result(ok=True,trashed=trashed,deleted=deleted,total_docs=trashed+deleted,
                          total_pages=total_pages,names=names)
        r=InvoiceRecord.objects.select_related('document').filter(pk=num(data.get('id'))).first()
        if not r:
            raise Http404
        folder=p.folder_for(user,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review'))
        info=jobs.delete_document(user,r.pk)
        if not info:
            raise Http404
        if info['target_kind']=='learning':
            audit(request,'learning.trash',info['target_id'])
        elif info['target_kind']=='resource':
            audit(request,'resource.trash',info['target_id'])
        audit(request,'invoice.trash' if info['mode']=='trashed' else 'invoice.delete',info['doc_id'])
        return result(ok=True,**info)
    if op=='select':
        check(can(user,'folder_export'))
        library=data.get('library','learning')
        folder=p.folder_for(user,data['folder']) if data.get('folder') else None
        rows=p.tree(user)
        choices=[x for x in rows.values() if x.library==library and x.parent_id==(folder.pk if folder else None)
                 and str(data.get('q','')).strip().casefold() in x.name.casefold()]
        if data.get('filter') and library=='learning':
            from django.http import QueryDict
            params=QueryDict(data['filter'])
            items,_,_=organize_items(p.LearningItem.objects.filter(pk__in=[x.pk for x in choices]),params)
            selected=set(x.pk for x in items)
            choices=[x for x in choices if x.pk in selected]
        return result(items=[{'id':f.pk,'name':f.name,'path':' / '.join(x['name'] for x in trail(f))} for f in choices])
    if op in ('preview','export'):
        check(can(user,'folder_export'))
        preview,_=folder_export.collect(user,data,request)
        if op=='preview':
            return JsonResponse(preview)
        require(data.get('stamp')==preview['stamp'],'请先预览')
        job=jobs.enqueue(user,'export',{k:data[k] for k in ('ids','stamp','flat','empty') if k in data})
        audit(request,'folder.export',job.pk)
        jobs.wake()
        return result(job=job.pk)
    if op=='scan':
        folder=p.folder_for(user,data.get('folder'))
        if folder.library!='learning':
            catalog_category(folder.library)
        opts=p.option(folder)
        rule=effective_folder_rule(folder)['rule']
        require(opts['verify'] or opts['ocr'],'该目录未开启发票识别')
        upload=request.FILES.get('file')
        require(upload and 0<upload.size<=32*1024*1024,'单份票据应不超过32 MB')
        name=upload_filename(upload)
        if rule:
            check_allowed_extension(rule,name)
        require(Path(name).suffix.lower() in ('.png','.jpg','.jpeg','.bmp','.pdf','.ofd'),'请选择 PDF、OFD 或发票图片')
        token=str(data.get('token',''))
        require(8<=len(token)<=65,'缺少上传任务编号')
        digest=hashlib.sha256()
        for chunk in upload.chunks():
            digest.update(chunk)
        upload.seek(0)
        unique=f'scan-{user.pk}-{token}'
        existing=InvoiceTask.objects.filter(owner=user,key=unique).first()
        if existing:
            return result(job=existing.pk,doc=existing.payload['id'])
        d=InvoiceDocument(owner=user,folder=folder,original=name,digest=digest.hexdigest(),
                          options=dict(opts,rule=jobs.rule_token(rule)),schema=rule.fields if rule else [])
        with transaction.atomic():
            store_upload(p.original(d),upload,d.save)
            task=jobs.enqueue(user,'scan',{'id':str(d.pk)},unique)
        jobs.wake()
        return result(job=task.pk,doc=d.pk)
    if op in ('job','cancel'):
        task=InvoiceTask.objects.filter(owner=user,pk=data.get('job')).first()
        if not task:
            raise Http404
        if op=='cancel':
            InvoiceTask.objects.filter(pk=task.pk,status__in=('waiting','running')).update(status='cancelled',key=None)
            if task.kind=='scan':
                InvoiceDocument.objects.filter(pk=task.payload['id'],stage__in=('reading','draft')).update(stage='cancelled')
            return result(ok=True)
        payload=dict(status=task.status,progress=task.progress,message=task.message)
        if task.kind=='scan' and task.status=='done':
            d=getdoc(user,task.payload['id'])
            payload.update(pages=[dict(r.initial,page=r.page) for r in d.pages.order_by('page')],types=ocr.TYPES)
        return JsonResponse(payload)
    if op=='submit':
        d=jobs.submit(user,getdoc(user,data.get('doc')).pk,data.get('pages'))
        jobs.wake()
        return result(doc=d.pk,state=d.stage,name=d.filename)
    if op=='list':
        return report(user,data)
    if op in ('review','detail'):
        r=InvoiceRecord.objects.select_related('document').filter(pk=num(data.get('id'))).first()
        if not r:
            raise Http404
        folder=p.folder_for(user,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review') or (op=='detail' and p.allowed(user,folder,'invoice_stats')))
        check(r.document.stage in ('released','partial','pending'))
        if op=='detail':
            return result(initial=r.initial,values=r.values,events=list(r.events.order_by('-created').values(
                'created','state','note','details','actor__username')[:100]))
        if r.state=='approval':
            check(can(user,'review'))
        jobs.review(user,r.pk,data.get('action'),str(data.get('note','')),str(data.get('offset','')))
        audit(request,'invoice.review',r.pk)
        jobs.wake()
        return result(ok=True)
    raise Http404


@endpoint(['GET'],authenticated=True)
def download(request,kind,identity):
    user=request.user
    if kind=='export':
        task=InvoiceTask.objects.filter(owner=user,pk=identity,kind='export',status='done').first()
        if not task:
            raise Http404
        check(can(user,'folder_export'))
        folder_export.collect(user,task.payload,request)
        path=p.private(task.pk.hex+'.xlsx')
        name='AuditCabin-文件明细.xlsx'
    else:
        d=InvoiceDocument.objects.filter(pk=identity).exclude(stage='trashed').first()
        if not d:
            raise Http404
        folder=p.folder_for(user,d.folder_id)
        admin=p.allowed(user,folder,'invoice_original')
        check(admin or d.owner_id==user.pk)
        if d.published and not admin:
            from .download_policy import permitted_resources,permitted_learning
            prefix,ident=d.published.split(':',1)
            if prefix=='res':
                item=permitted_resources(p.Resource.active().filter(slug=ident,visible=True,category__visible=True),user).first()
            else:
                item=permitted_learning(p.LearningItem.active().filter(pk=ident,review_status='approved'),user).first()
            check(item)
            denial=require_password(request,item)
            if denial is not None:
                return denial
        denial=require_password(request,folder)
        if denial is not None and not admin:
            return denial
        path=p.original(d)
        name=d.filename or d.original
        if kind=='page':
            row=d.pages.filter(page=num(request.GET.get('page'),1,150)).first()
            check(row and (admin or row.state in p.RELEASED or d.stage=='draft'))
            if path.suffix=='.pdf':
                with tempfile.TemporaryDirectory() as tmp:
                    img=ocr.render(path,row.page,tmp)
                    if request.GET.get('preview'):
                        return HttpResponse(img.read_bytes(),content_type='image/png')
                    from PIL import Image
                    from io import BytesIO
                    out=BytesIO()
                    with Image.open(img) as im:
                        im.convert('RGB').save(out,format='PDF',resolution=200)
                    out.seek(0)
                    return FileResponse(out,as_attachment=True,filename=Path(row.name or name).stem+'.pdf')
            require(path.suffix!='.ofd' or d.pages.count()==1,'多页 OFD 仅支持整份放行后下载')
            if request.GET.get('preview') and path.suffix in ('.png','.jpg','.jpeg','.bmp'):
                from PIL import Image
                resp=HttpResponse(content_type='image/png')
                with Image.open(path) as im:
                    im.save(resp,format='PNG')
                return resp
        else:
            check(kind=='original' and (admin or d.stage=='released'))
    if not path.is_file():
        raise Http404
    return FileResponse(path.open('rb'),as_attachment=True,filename=name,content_type='application/octet-stream')
