"""Session-authenticated invoice and folder export endpoints."""
from collections import defaultdict
from datetime import timedelta
from decimal import Decimal
import hashlib
import os
from pathlib import Path
import shutil
import tempfile
from django.db import transaction
from django.db.models import Count,F,Q,Sum
from django.http import JsonResponse,FileResponse,HttpResponse,Http404
from django.core.exceptions import PermissionDenied,ValidationError
from django.core.paginator import Paginator
from django.utils import timezone
from . import invoice_policy as p, invoice_jobs as jobs, invoice_ocr as ocr, folder_export
from .authority import INVOICE_CAPS, can
from .models import User,InvoiceTask,InvoiceRecord,InvoiceDocument,InvoiceEvent,SiteSettings,FolderInvoicePolicy,LearningItem,Resource,UploadFieldSnapshot,UploadSubmission,Category
from .learning import trail,organize_items,insert_item
from .services import BRAND_NAME, read_json
from .submissions import upload_filename,store_upload,publish_submission,storage_path
from .folder_rules import (clean_attachment_tag,check_allowed_extension,effective_folder_rule,_library_metadata,
                           allocate_attachment_filename,validate_field_value,extract_attachment_suffix,split_filename_extension)
from .views import endpoint,audit,catalog_category
from .download_policy import require_password
from django.core.files import File
from django.utils import timezone as _tz
import json as _json
import re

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


def _parent_inv_pk(fields):
    raw=str((fields or {}).get('matched_invoice_id') or '').strip()
    if raw.startswith('rec:'):
        try:
            return int(raw[4:])
        except ValueError:
            return None
    return None


def _att_matches_query(att,folder_name,q_low):
    d=att.document
    f=att.fields or {}
    hay=[
        d.filename or '',d.original or '',folder_name or '',
        d.owner.username if d.owner else '',att.reason or '',
        str(f.get('tag') or ''),str(f.get('number') or ''),
        str(f.get('matched_invoice_name') or ''),str(f.get('total') or ''),
    ]
    return any(q_low in item.casefold() for item in hay if item)


def _serialize_record(r,folders,user,page_counts,*,attachments=None,auto_expand=False):
    d=r.document
    f=folders[d.folder_id]
    can_review=p.allowed(user,f,'invoice_review')
    can_correct=p.allowed(user,f,'invoice_correct')
    out=dict(id=r.pk,doc=d.pk,name=d.filename,page=r.page,pages=page_counts.get(d.pk,1),
        published=bool(d.published),kind=r.kind,owner=d.owner.username if d.owner else '',owner_id=d.owner_id,
        folder=f.name,state=r.state,reason=r.reason,fields=r.fields,amount=r.amount,effective=r.effective,
        booked=r.booked,checked=r.checked,created=d.created,due=r.due,stage=d.stage,
        original=p.allowed(user,f,'invoice_original'),detail=p.allowed(user,f,'invoice_stats') or can_review or can_correct,
        review=can_review and (r.state!='approval' or can(user,'review')),
        can_delete=can_review,
        can_correct=can_correct,
        can_verify=can_review and r.kind=='invoice' and r.state not in ('draft','pending','blocked','rejected','void','duplicate','linked'))
    if attachments is not None:
        out['attachments']=attachments
        out['attachment_count']=len(attachments)
        out['auto_expand']=bool(auto_expand and attachments)
    return out


REPORT_CAPS = ('invoice_review', 'invoice_stats', 'invoice_original', 'invoice_correct')


def accessible(request, folder):
    return request.user.is_superuser or require_password(request, folder) is None


def visible_folders(request):
    return {k: f for k, f in p.tree(request.user).items() if accessible(request, f)}


def managed_folder(request, identity):
    folder = p.folder_for(request.user, identity)
    if not accessible(request, folder):
        raise PermissionDenied
    return folder


def unverified(request):
    check(can(request.user, 'invoice_cost'))
    return InvoiceRecord.objects.filter(
        kind='invoice', state='accepted', checked__isnull=True,
        document__folder_id__in=visible_folders(request),
        document__stage__in=['pending', 'partial', 'released'])


def report(request,data,*,operation='list'):
    user = request.user
    from . import invoice_columns as columns
    filters=data.get('columns',{})
    facet=operation=='column_values'
    exporting=operation=='report_export'
    key=data.get('column','')
    if filters or facet or exporting:
        check(user.is_staff and data.get('mine') is not True)
        require(isinstance(key,str) and (key in columns.COLUMNS or not key and not facet),'筛选字段无效')
    folders=p.tree(user) if data.get("mine") is True else visible_folders(request)
    ids=[k for k,f in folders.items() if any(p.allowed(user,f,i) for i in REPORT_CAPS)]
    mine=data.get('mine') is True
    base_qs=InvoiceRecord.objects.exclude(document__stage__in=['reading','draft','cancelled','failed','trashed'])
    if mine:
        base_qs=base_qs.filter(document__owner=user,document__folder_id__in=folders)
    else:
        check(any(can(user, cap) for cap in REPORT_CAPS))
        base_qs=base_qs.filter(document__folder_id__in=ids)
    if data.get('folder'):
        base_qs=base_qs.filter(document__folder_id=data['folder'])
    att_rows=list(base_qs.filter(kind='attachment').select_related('document__owner').order_by('document__created','pk'))
    ref_pks={pk for pk in (_parent_inv_pk(a.fields) for a in att_rows) if pk is not None}
    valid_parents=set(base_qs.filter(kind='invoice',pk__in=ref_pks).values_list('pk',flat=True)) if ref_pks else set()
    linked_by_parent={}
    for a in att_rows:
        ppk=_parent_inv_pk(a.fields)
        if ppk in valid_parents:
            linked_by_parent.setdefault(ppk,[]).append(a)
    from . import invoice_bridge
    pub_targets=list({t for t in base_qs.filter(kind='invoice').exclude(document__published__in=['',None]).values_list('document__published',flat=True) if t})
    supp_map=invoice_bridge.supp_entries_for_targets(pub_targets)
    qs=base_qs
    q_text=str(data.get('q') or '').strip()[:100]
    auto_expand_pks=set()
    supp_match_targets=set()
    if q_text:
        q_low=q_text.casefold()
        for ppk,atts in linked_by_parent.items():
            if any(_att_matches_query(a,folders[a.document.folder_id].name,q_low) for a in atts):
                auto_expand_pks.add(ppk)
        if supp_map:
            supp_match_targets={t for t,rows_s in supp_map.items() if any(invoice_bridge._supp_search_match(e,q_low) for e in rows_s)}
            if supp_match_targets:
                auto_expand_pks.update(base_qs.filter(kind='invoice',document__published__in=supp_match_targets).values_list('pk',flat=True))
        flt=Q(document__owner__username__icontains=q_text)|Q(document__filename__icontains=q_text)|Q(document__folder__name__icontains=q_text)
        for field in ('number','code','buyer','seller','buyer_tax','seller_tax'):
            flt|=Q(**{'fields__'+field+'__icontains':q_text})
        if auto_expand_pks:
            flt|=Q(pk__in=auto_expand_pks)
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
    # Hide linked attachments from top-level rows whenever their parent invoice is present in the filtered result
    matched_parent_in_qs=set(qs.filter(kind='invoice',pk__in=linked_by_parent.keys()).values_list('pk',flat=True)) if linked_by_parent else set()
    nested_att_pks=[a.pk for ppk in matched_parent_in_qs for a in linked_by_parent[ppk]]
    top_qs=qs.exclude(pk__in=nested_att_pks) if nested_att_pks else qs
    # The unit of filtering is a main row. Linked children stay with their invoice.
    if filters or facet or exporting:
        top_qs=columns.filtered(top_qs,filters,skip=key if facet else None)
    if facet:
        return result(items=list(columns.choices(top_qs,key)))
    if filters and linked_by_parent:
        parents=top_qs.filter(pk__in=linked_by_parent.keys()).values_list('pk',flat=True)
        nested_att_pks=[a.pk for pk in parents for a in linked_by_parent[pk]]
    exportable=False
    if not mine and user.is_staff:
        restricted=[k for k in ids if not (p.allowed(user,folders[k],'invoice_stats') or p.allowed(user,folders[k],'invoice_review'))]
        exportable=not restricted or not top_qs.filter(document__folder_id__in=restricted).exists()
    if exporting:
        check(exportable)
        require(top_qs.exists(),'当前筛选没有可导出的记录')
        if key:
            return columns.workbook(top_qs,key,linked_by_parent,supp_map)
    inv_qs=top_qs.filter(kind='invoice')
    stats=inv_qs.aggregate(total=Count('pk'),amount=Sum('effective'),ok=Count('pk',filter=Q(state='accepted')),
        waiting=Count('pk',filter=Q(state__in=['review','approval','retry','missing','pending'])),
        duplicate=Count('pk',filter=Q(state__in=['duplicate','linked','blocked'])),
        abnormal=Count('pk',filter=Q(state__in=['void','partial','mismatch'])))
    standalone_att_count=top_qs.filter(kind='attachment').count()
    supp_pub_in_top=set(top_qs.filter(kind='invoice').exclude(document__published__in=['',None]).values_list('document__published',flat=True))
    supp_count_total=sum(len(supp_map.get(t,())) for t in supp_pub_in_top)
    stats['attachments']=len(nested_att_pks)+standalone_att_count+supp_count_total
    sort=str(data.get('sort') or '').strip()
    direction=str(data.get('direction') or 'desc').strip()
    require(direction in ('asc','desc'),'排序方向无效')
    inv_sorts={
        'name':('document__filename','page'),
        'number':('fields__number','fields__date'),
        'owner':('document__owner__username','document__created'),
        'state':('state','document__created'),
        'amount':('effective','amount'),
        'face':('amount',),'page':('page',),'folder':('document__folder__name',),
        'date':('fields__date',),'created':('document__created',),'due':('due',),
        'checked':('checked','document__created'),
    }
    require(not sort or sort in inv_sorts,'排序字段无效')
    if sort in ('amount','checked','face','due'):
        col=inv_sorts[sort][0]
        primary=F(col).desc(nulls_last=True) if direction=='desc' else F(col).asc(nulls_last=True)
        order=(primary,'-document__created','page')
    elif sort:
        prefix='-' if direction=='desc' else ''
        order=tuple(prefix+c for c in inv_sorts[sort])+('-document__created','page')
    else:
        order=('-document__created','page')
    top_qs=top_qs.order_by(*order,'pk')
    if exporting:
        return columns.workbook(top_qs,'',linked_by_parent,supp_map)
    page=Paginator(top_qs.select_related('document__owner'),
                   num(data.get('limit',30),1,200)).get_page(data.get('page',1))
    page_rows=list(page)
    child_atts=[a for r in page_rows if r.kind=='invoice' for a in linked_by_parent.get(r.pk,())]
    doc_ids=list({r.document_id for r in page_rows}|{a.document_id for a in child_atts})
    page_counts=dict(InvoiceRecord.objects.filter(document_id__in=doc_ids).values('document_id').annotate(n=Count('pk')).values_list('document_id','n')) if doc_ids else {}
    entries=[]
    seen_supp_targets=set()
    for r in page_rows:
        d_row=r.document
        nested=([_serialize_record(a,folders,user,page_counts) for a in linked_by_parent.get(r.pk,())]
                if r.kind=='invoice' else [])
        row_entry=_serialize_record(r,folders,user,page_counts,attachments=nested,
                                    auto_expand=(r.pk in auto_expand_pks))
        if r.kind=='invoice' and d_row.published and d_row.published not in seen_supp_targets:
            seen_supp_targets.add(d_row.published)
            for se in supp_map.get(d_row.published,()):
                row_entry['attachments'].append(invoice_bridge.supp_row_entry(se,d_row,folders[d_row.folder_id],user))
            row_entry['attachment_count']=len(row_entry['attachments'])
            if d_row.published in supp_match_targets and row_entry['attachment_count']:
                row_entry['auto_expand']=True
        row_entry['bundle_fallback_hint']=invoice_bridge.bundle_fallback_hint(row_entry.get('attachments'))
        entries.append(row_entry)
    from .services import attach_people
    attach_people(entries + [child for item in entries for child in item['attachments']])
    return result(items=entries,page=page.number,pages=page.paginator.num_pages,stats=stats,can_export=exportable,
                  tab_counts=tab_counts,states=p.STATES,labels=p.LABELS)


def usage(request,data):
    user=request.user
    check(can(user,'invoice_cost'))
    folder=managed_folder(request,data['folder']) if data.get('folder') else None
    if data.get('limits') is not None:
        check(not folder)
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
    count=0 if folder else unverified(request).count()
    return result(used=used,limits={k:limits.get(k,0) for k in ('daily','budget','ocrPrice','verifyPrice')},
        alert=max([k for k in (0,70,90,100) if ratio>=k]),
        tools={k:bool(shutil.which(k)) for k in ('pdftoppm','pdfinfo','pdftotext','tesseract')},
        configured=baidu['configured'],baidu=baidu,unverified_count=count)


def folder_tree_payload(request):
    user=request.user
    rows=visible_folders(request)
    can_publish=can(user,'rules') and can(user,'review')
    caps_map={pk:[k for k in INVOICE_CAPS if p.allowed(user,f,k)] for pk,f in rows.items()}
    allowed_rows={pk:f for pk,f in rows.items() if caps_map[pk] or can_publish}
    ordered=sorted(allowed_rows.values(),key=lambda r:(r.library,(r.name_sort_key or r.name.casefold()),str(r.pk)))
    children_by_parent=defaultdict(list)
    roots_by_lib=defaultdict(list)
    for row in ordered:
        if row.parent_id and row.parent_id in allowed_rows and allowed_rows[row.parent_id].library==row.library:
            children_by_parent[row.parent_id].append(row)
        else:
            roots_by_lib[row.library].append(row)
    file_counts=defaultdict(int)
    if allowed_rows:
        for parent_id,total in (
            LearningItem.active().filter(kind=LearningItem.Kind.FILE,parent_id__in=allowed_rows.keys())
            .values_list('parent_id').annotate(total=Count('pk'))
        ):
            file_counts[parent_id]+=total
        for folder_id,total in (
            Resource.objects.filter(trashed_at__isnull=True,library_folder_id__in=allowed_rows.keys())
            .values_list('library_folder_id').annotate(total=Count('pk'))
        ):
            file_counts[folder_id]+=total
    lib_names,lib_order=_library_metadata()
    sorted_libs=sorted(roots_by_lib.keys(),key=lambda slug:(lib_order.get(slug,9999),slug))
    entries=[]
    libraries=[]
    direct_count=0
    inherited_count=0
    visited=set()

    def describe_policy(node,has_rule):
        own_cfg=getattr(node,'invoice_config',None)
        has_own=bool(own_cfg and own_cfg.options)
        eff_opts=p.option(node)
        eff_ocr=bool(eff_opts['ocr']) if has_rule else False
        eff_verify=bool(eff_opts['verify']) if has_rule else False
        eff_active=eff_ocr or eff_verify
        parent_opts=p.option(node.parent) if node.parent else p.DEFAULT
        parent_active=bool(parent_opts['ocr'] or parent_opts['verify'])
        if not has_rule:
            return has_own,False,False,False,'none',''
        if has_own:
            if eff_active:
                status,source='direct',node.name
            elif parent_active:
                status,source='disabled',node.name
            else:
                status,source='none',''
        else:
            src=None
            if eff_active and node.parent:
                for anc in p.chain(node.parent):
                    cfg=getattr(anc,'invoice_config',None)
                    if cfg and cfg.options:
                        src=anc
                        break
            if eff_active and src is not None:
                status,source='inherited',src.name
            else:
                status,source='none',''
        return has_own,eff_active,eff_ocr,eff_verify,status,source

    def walk(node,lib_slug,lib_label,depth):
        nonlocal direct_count,inherited_count
        if node.pk in visited:
            return
        visited.add(node.pk)
        full_names=[t['name'] for t in trail(node)]
        f_rule=effective_folder_rule(node)['rule']
        has_rule=f_rule is not None
        has_own,eff_active,eff_ocr,eff_verify,policy_status,source_name=describe_policy(node,has_rule)
        if policy_status=='direct':
            direct_count+=1
        elif policy_status=='inherited':
            inherited_count+=1
        kids=children_by_parent.get(node.pk,[])
        has_parent=bool(node.parent_id and node.parent_id in allowed_rows and allowed_rows[node.parent_id].library==lib_slug)
        node_caps=caps_map[node.pk]
        entries.append({
            'id':str(node.pk),
            'name':node.name,
            'library':lib_slug,
            'library_name':lib_label,
            'parent_id':str(node.parent_id) if has_parent else '',
            'depth':depth,
            'path':lib_label+' / '+' / '.join(full_names),
            'short_path':' / '.join(full_names),
            'parent_path':' / '.join(full_names[:-1]),
            'child_folder_count':len(kids),
            'file_count':file_counts.get(node.pk,0),
            'caps':node_caps,
            'can_config':bool(can_publish or any(k in node_caps for k in ('invoice_verify','invoice_cost','invoice_ocr'))),
            'has_folder_rule':has_rule,
            'folder_rule_id':str(f_rule.pk) if f_rule else '',
            'folder_rule_name':f_rule.name if f_rule else '',
            'own_policy':has_own,
            'effective_active':eff_active,
            'effective_ocr':eff_ocr,
            'effective_verify':eff_verify,
            'policy_status':policy_status,
            'policy_source_name':source_name,
            'publication':p.publication(node),
        })
        for child in kids:
            walk(child,lib_slug,lib_label,depth+1)

    for lib_slug in sorted_libs:
        lib_label=lib_names.get(lib_slug,lib_slug)
        before_len=len(entries)
        for root in roots_by_lib[lib_slug]:
            walk(root,lib_slug,lib_label,1)
        lib_rows=entries[before_len:]
        libraries.append({
            'id':lib_slug,
            'name':lib_label,
            'folder_count':len(lib_rows),
            'active_count':sum(1 for r in lib_rows if r['effective_active']),
        })
    return {
        'folders':entries,
        'libraries':libraries,
        'summary':{
            'direct_count':direct_count,
            'inherited_count':inherited_count,
            'effective_count':direct_count+inherited_count,
            'total_folders':len(entries),
        },
        'caps':INVOICE_CAPS,
        'can_publish':can_publish,
        'staff':list(User.objects.filter(is_staff=True,is_superuser=False).values('id','username')) if user.is_superuser else [],
    }


def _folder_invoice_candidates(folder):
    """Collect invoices in the same folder from InvoiceRecord plus rule-snapshot files."""
    candidates=[]
    seen_published=set(
        InvoiceDocument.objects.filter(folder=folder).exclude(published='').values_list('published',flat=True)
    )
    records=(
        InvoiceRecord.objects.filter(
            document__folder=folder,kind='invoice',
            document__stage__in=['pending','partial','released'],
        )
        .exclude(state__in=['rejected','blocked','void','draft'])
        .select_related('document','document__owner')
        .order_by('-document__created','page')
    )
    for r in records:
        d=r.document
        if d.published:
            seen_published.add(d.published)
        total_str=f'{r.amount:.2f}' if r.amount is not None else str(r.fields.get('total') or '')
        candidates.append({
            'id':f'rec:{r.pk}',
            'record_id':r.pk,
            'doc_id':str(d.pk),
            'filename':d.filename or d.original,
            'original':d.original,
            'page':r.page,
            'owner':d.owner.username if d.owner else '', 'owner_id': d.owner_id,
            'number':str(r.fields.get('number') or ''),
            'date':str(r.fields.get('date') or ''),
            'total':total_str,
            'seller':str(r.fields.get('seller') or ''),
            'buyer':str(r.fields.get('buyer') or ''),
            'buyer_tax':str(r.fields.get('buyer_tax') or ''),
            'seller_tax':str(r.fields.get('seller_tax') or ''),
            'fields':dict(r.fields or {}),
            'values':dict(r.values or {}),
            'preview_url':f'/downloads/invoices/page/{d.pk}/?page={r.page}&preview=1',
        })
    # Fallback: include manually uploaded files in the same folder that have invoice-like snapshot values
    rule=effective_folder_rule(folder)['rule']
    if folder.library=='learning':
        plain_items=list(LearningItem.active().filter(parent=folder,kind='file',review_status='approved').select_related('owner').order_by('-updated_at')[:200])
        id_map={p.key(item):item for item in plain_items if p.key(item) not in seen_published}
    else:
        plain_items=list(Resource.active().filter(library_folder=folder,visible=True).order_by('-id')[:200])
        id_map={p.key(item):item for item in plain_items if p.key(item) not in seen_published}
    if id_map:
        snaps={s.identity:s for s in UploadFieldSnapshot.objects.filter(identity__in=id_map.keys())}
        for ident,item in id_map.items():
            snap=snaps.get(ident)
            fname=item.name if isinstance(item,LearningItem) else (item.data.get('filename') or item.data.get('name') or item.slug)
            if rule:
                f_stem,_,_=split_filename_extension(fname,rule.allowed_extensions)
                if extract_attachment_suffix(f_stem,rule)[1]:
                    continue
            if snap:
                schema,vals=snap.schema,snap.values
            elif rule:
                schema,vals,_=folder_export.parse_old(rule,fname)
            else:
                continue
            if not vals:
                continue
            inferred={}
            for f in (schema or []):
                mapped_key=p.ALIASES.get(f.get('label',''))
                v=str(vals.get(f.get('key',''),'') or '').strip()
                if mapped_key and v:
                    inferred[mapped_key]=v
            extra_inv=vals.get('__invoice__') if isinstance(vals,dict) and isinstance(vals.get('__invoice__'),dict) else {}
            for k,v in extra_inv.items():
                val=str(v or '').strip()
                if k in p.LABELS and val:
                    inferred[k]=val
            if not inferred.get('total') and not inferred.get('number'):
                continue
            amt=folder_export.amounts(inferred.get('total',''))
            total_str=f'{amt:.2f}' if amt is not None else ''
            owner_name=(item.owner.username if item.owner else '') if isinstance(item,LearningItem) else str(item.data.get('author',''))
            candidates.append({
                'id':ident,
                'record_id':None,
                'doc_id':'',
                'filename':fname,
                'original':snap.filename if snap else fname,
                'page':1,
                'owner':owner_name, 'owner_id':item.owner_id if isinstance(item, LearningItem) else
                    (getattr(getattr(item, 'submission', None), 'uploader_id', None) or item.data.get('owner_id')),
                'number':inferred.get('number',''),
                'date':inferred.get('date',''),
                'total':total_str,
                'seller':inferred.get('seller',''),
                'buyer':inferred.get('buyer',''),
                'buyer_tax':inferred.get('buyer_tax',''),
                'seller_tax':inferred.get('seller_tax',''),
                'fields':inferred,
                'values':dict(vals),
                'preview_url':'',
            })
    from .services import attach_people
    attach_people(candidates)
    return candidates


def _norm_entity(text):
    s=re.sub(r'[\s()（）·\-_]+','',str(text or '')).lower()
    for noise in ('有限责任公司','股份有限公司','有限公司','科技有限公司','科技','公司','出行','打车'):
        s=s.replace(noise,'')
    return s


def _match_folder_invoices(extracted, match_fields, candidates):
    active_fields=[]
    for k in (match_fields or ['amount']):
        if k in ocr.ATTACHMENT_FIELDS and str(extracted.get(k) or '').strip():
            active_fields.append(k)
    if not active_fields:
        return 'none',[]
    matched=[]
    for inv in candidates:
        ok=True
        for k in active_fields:
            val=str(extracted.get(k) or '').strip()
            if k=='amount':
                a1,a2=folder_export.amounts(val),folder_export.amounts(inv.get('total',''))
                if a1 is None or a2 is None or a1!=a2:
                    ok=False;break
            elif k=='date':
                d1=re.sub(r'\D','',val)
                d2=re.sub(r'\D','',str(inv.get('date') or ''))
                if not d1 or not d2 or d1!=d2:
                    ok=False;break
            elif k=='number':
                if not inv.get('number') or val!=str(inv['number']).strip():
                    ok=False;break
            elif k=='tax_id':
                v_up=val.upper()
                if v_up not in (str(inv.get('buyer_tax') or '').upper(), str(inv.get('seller_tax') or '').upper()):
                    ok=False;break
            elif k in ('seller','buyer'):
                target=str(inv.get(k) or '')
                if not target:
                    ok=False;break
                n1,n2=_norm_entity(val),_norm_entity(target)
                direct=(val.lower() in target.lower()) or (target.lower() in val.lower())
                fuzzy=bool(n1 and n2 and len(n1)>=2 and (n1 in n2 or n2 in n1))
                if not (direct or fuzzy):
                    ok=False;break
        if ok:
            matched.append(inv['id'])
    if len(matched)==1:
        return 'unique',matched
    if len(matched)>1:
        return 'ambiguous',matched
    return 'none',[]


@endpoint(['POST'],authenticated=True)
def api(request,op):
    user=request.user
    data=request.POST if op in ('scan','attachment_scan') else read_json(request)
    if op=='folders':
        check(user.is_staff)
        return result(**folder_tree_payload(request))
    if op=='policy':
        folder=managed_folder(request,data.get('folder'))
        check(any(p.allowed(user,folder,k) for k in p.OPTIONS) or user.is_superuser or can(user,'rules') and can(user,'review'))
        if 'publication' in data or 'grants' in data or 'options' in data or data.get('inherit'):
            with transaction.atomic():
                p.update_config(user,folder,data)
                audit(request,'invoice.policy',folder.pk)
            folder=managed_folder(request,folder.pk)
        rule=effective_folder_rule(folder)['rule']
        own=getattr(folder,'invoice_config',None)
        return result(options=p.option(folder),labels=p.LABELS,fields=rule.fields if rule else [],
                      auto_mapping=p.auto_mapping(rule),
                      folder_rule_id=str(rule.pk) if rule else '',
                      folder_rule_name=rule.name if rule else '',
                      grants={k:v for k,v in own.grants.items() if k!='publication'} if own and user.is_superuser else {},
                      publication=own.grants.get('publication','inherit') if own else 'inherit',
                      effective=p.publication(folder),inherited_publication=p.publication(folder.parent),can_publish=can(user,'rules') and can(user,'review'),
                      inherited=not bool(own and own.options))
    if op=='apply_rules':
        check(user.is_staff)
        apply_ids=data.get('apply_ids') or []
        disable_ids=data.get('disable_ids') or []
        clear_ids=data.get('clear_ids') or []
        require(all(isinstance(x,list) for x in (apply_ids,disable_ids,clear_ids)),'目录列表格式无效')
        require(len(apply_ids)+len(disable_ids)+len(clear_ids)<=500,'单次最多批量更新 500 个文件夹')
        s_apply,s_disable,s_clear=set(map(str,apply_ids)),set(map(str,disable_ids)),set(map(str,clear_ids))
        require(not ((s_apply&s_disable)|(s_apply&s_clear)|(s_disable&s_clear)),'同一文件夹不能重复出现在多个变更列表中')
        raw_opts=data.get('options') if isinstance(data.get('options'),dict) else {}
        raw_mapping=data.get('mapping') if isinstance(data.get('mapping'),dict) else None
        source_rule_id=str(data.get('source_rule_id') or '')
        pub_val=data.get('publication')
        can_pub=can(user,'rules') and can(user,'review')
        with transaction.atomic():
            for fid in s_apply:
                folder=managed_folder(request,fid)
                can_ocr=p.allowed(user,folder,'invoice_ocr')
                can_ver=p.allowed(user,folder,'invoice_verify')
                check(can_ocr or can_ver or user.is_superuser)
                rule=effective_folder_rule(folder)['rule']
                require(rule is not None,f'文件夹「{folder.name}」未关联规则文件夹，无法启用发票规则')
                folder_opts={}
                for cap,keys in p.OPTIONS.items():
                    if cap=='invoice_cost' or not p.allowed(user,folder,cap):
                        continue
                    for k in keys:
                        if k=='mapping':
                            continue
                        if k in raw_opts:
                            folder_opts[k]=raw_opts[k]
                if not folder_opts.get('ocr') and not folder_opts.get('verify'):
                    if can_ocr or user.is_superuser:
                        folder_opts['ocr']=True
                    elif can_ver:
                        folder_opts['verify']=True
                if raw_mapping is not None and (can_ocr or user.is_superuser) and source_rule_id and str(rule.pk)==source_rule_id:
                    folder_opts['mapping']=raw_mapping
                payload={'options':folder_opts}
                if can_pub and pub_val in ('inherit','direct','manual'):
                    payload['publication']=pub_val
                p.update_config(user,folder,payload)
            for fid in s_disable:
                folder=managed_folder(request,fid)
                can_ocr=p.allowed(user,folder,'invoice_ocr')
                can_ver=p.allowed(user,folder,'invoice_verify')
                check(can_ocr or can_ver or user.is_superuser)
                off_opts={}
                if can_ocr or user.is_superuser:
                    off_opts['ocr']=False
                if can_ver or user.is_superuser:
                    off_opts['verify']=False
                p.update_config(user,folder,{'options':off_opts})
            for fid in s_clear:
                folder=managed_folder(request,fid)
                check(can(user,'invoice_ocr') or can(user,'invoice_verify'))
                row=FolderInvoicePolicy.objects.select_for_update().filter(folder=folder).first()
                if row and row.options:
                    row.options={}
                    row.save(update_fields=['options'])
            if s_apply or s_disable or s_clear:
                audit(request,'invoice.policy.batch',f'apply:{len(s_apply)},disable:{len(s_disable)},clear:{len(s_clear)}')
        out=folder_tree_payload(request)
        out.update(applied=len(s_apply),disabled=len(s_disable),cleared=len(s_clear))
        return result(**out)
    if op=='usage':
        return usage(request,data)
    if op=='baidu':
        check(can(user,'invoice_cost'))
        baidu=ocr.save_baidu_config(data)
        audit(request,'invoice.baidu','main')
        return result(ok=True,baidu=baidu)
    if op=='baidu_test':
        check(can(user,'invoice_cost'))
        service=data.get('service','ocr')
        require(service in ('ocr','verify'),'测试服务类型无效')
        try:
            reply=ocr.test_credentials(service=service,ak=data.get('ak',''),sk=data.get('sk',''))
        except ocr.Unavailable as exc:
            raise ValidationError(str(exc)) from None
        return result(**reply)
    if op=='verify':
        if data.get('list_unverified'):
            rows=list(unverified(request).select_related('document__folder').order_by('pk')[:500])
            items=[dict(id=r.pk,name=r.document.filename or r.document.original,page=r.page,
                        number=r.fields.get('number',''),folder=r.document.folder.name) for r in rows]
            return result(ok=True,items=items,total=len(items))
        if data.get('all_unverified'):
            rows=list(unverified(request).select_related('document__folder').order_by('pk')[:500])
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
                folder=managed_folder(request,r.document.folder_id)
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
        folder=managed_folder(request,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review') or unverified(request).filter(pk=r.pk).exists())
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
        def _audit_removed(entry):
            if entry['target_kind']=='learning':
                audit(request,'learning.trash',entry['target_id'])
            elif entry['target_kind']=='resource':
                audit(request,'resource.trash',entry['target_id'])
            audit(request,'invoice.trash' if entry['mode']=='trashed' else 'invoice.delete',entry['doc_id'])
        if isinstance(data.get('ids'),list):
            ids=data['ids']
            require(0<len(ids)<=200,'请选择 1 至 200 条发票记录')
            pks=[num(x) for x in ids]
            rows=list(InvoiceRecord.objects.select_related('document').filter(
                pk__in=pks,document__stage__in=['released','partial','pending']).order_by('pk'))
            seen_docs=set()
            trashed=deleted=total_pages=attachments_removed=0
            names=[]
            for r in rows:
                if str(r.document_id) in seen_docs:
                    continue
                folder=managed_folder(request,r.document.folder_id)
                check(p.allowed(user,folder,'invoice_review'))
                seen_docs.add(str(r.document_id))
                info=jobs.delete_document(user,r.pk)
                if not info:
                    continue
                _audit_removed(info)
                for att_info in info.get('removed_attachments',()):
                    seen_docs.add(str(att_info['doc_id']))
                    _audit_removed(att_info)
                attachments_removed+=info.get('attachments_removed',0)
                if info['mode']=='trashed':
                    trashed+=1
                else:
                    deleted+=1
                total_pages+=info['pages']
                names.append(info['name'])
            return result(ok=True,trashed=trashed,deleted=deleted,total_docs=trashed+deleted,
                          total_pages=total_pages,attachments_removed=attachments_removed,names=names)
        r=InvoiceRecord.objects.select_related('document').filter(pk=num(data.get('id'))).first()
        if not r:
            raise Http404
        folder=managed_folder(request,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review'))
        info=jobs.delete_document(user,r.pk)
        if not info:
            raise Http404
        _audit_removed(info)
        for att_info in info.get('removed_attachments',()):
            _audit_removed(att_info)
        return result(ok=True,**{k:v for k,v in info.items() if k!='removed_attachments'})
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
    if op=='attachment_scan':
        folder=p.folder_for(user,data.get('folder'))
        if folder.library!='learning':
            catalog_category(folder.library)
        opts=p.option(folder)
        rule=effective_folder_rule(folder)['rule']
        require(rule is not None,'该目录未关联规则文件夹，请先在「资源与管理 → 规则文件夹」中配置')
        require(opts['verify'] or opts['ocr'],'该目录未开启发票规则')
        upload=request.FILES.get('file')
        require(upload and 0<upload.size<=32*1024*1024,'单份附件应不超过 32 MB')
        name=upload_filename(upload)
        if rule.allowed_extensions:
            check_allowed_extension(rule,name)
        require(Path(name).suffix.lower() in ('.pdf','.png','.jpg','.jpeg','.bmp'),'附件 OCR 仅支持 PDF、PNG、JPG、BMP 格式')
        try:
            match_fields=_json.loads(data.get('match_fields') or '["amount"]')
            keywords=_json.loads(data.get('keywords') or '[]')
        except ValueError:
            raise ValidationError('识别字段参数无效') from None
        if not isinstance(match_fields,list):
            match_fields=['amount']
        match_fields=[k for k in match_fields if k in ocr.ATTACHMENT_FIELDS] or ['amount']
        if not isinstance(keywords,list):
            keywords=[]
        keywords=[str(k).strip()[:30] for k in keywords if str(k).strip()][:8]
        digest=hashlib.sha256()
        for chunk in upload.chunks():
            digest.update(chunk)
        upload.seek(0)
        d=InvoiceDocument(owner=user,folder=folder,original=name,digest=digest.hexdigest(),
                          stage='draft',options=dict(opts,mode='attachment',match_fields=match_fields,keywords=keywords),
                          schema=rule.fields)
        with transaction.atomic():
            store_upload(p.original(d),upload,d.save)
            rec=InvoiceRecord.objects.create(document=d,page=1,kind='attachment',state='draft',initial={'kind':'attachment','data':{}})
        scan_res=ocr.scan_attachment(p.original(d),folder,opts,match_fields=match_fields,keywords=keywords)
        candidates=_folder_invoice_candidates(folder)
        match_status,matched_ids=_match_folder_invoices(scan_res['extracted'],match_fields,candidates)
        rec.initial={'kind':'attachment','data':scan_res['extracted'],'text_preview':scan_res['text_preview']}
        rec.save(update_fields=['initial'])
        return result(
            doc=str(d.pk),
            original=name,
            preview_url=f'/downloads/invoices/page/{d.pk}/?page=1&preview=1',
            extracted=scan_res['extracted'],
            text_preview=scan_res['text_preview'],
            cloud_used=scan_res['cloud_used'],
            message=scan_res['message'],
            match_fields=match_fields,
            match_status=match_status,
            matched_ids=matched_ids,
            folder_invoices=candidates,
            rule={'id':str(rule.pk),'name':rule.name,'separator':rule.separator,'fields':rule.fields,'allowed_extensions':rule.allowed_extensions},
            mapping=p.mapping(rule,opts),
            labels=p.LABELS,
            attachment_fields=ocr.ATTACHMENT_FIELDS,
        )
    if op=='attachment_submit':
        doc_id=data.get('doc')
        raw_values=data.get('values') if isinstance(data.get('values'),dict) else {}
        matched_id=str(data.get('matched_invoice_id') or '').strip()
        tag=str(data.get('tag') or '').strip()
        extracted=data.get('extracted') if isinstance(data.get('extracted'),dict) else {}
        with transaction.atomic():
            d=InvoiceDocument.objects.select_for_update().filter(pk=doc_id,owner=user).first()
            if not d:
                raise Http404
            if d.stage in ('released','pending'):
                return result(ok=True,doc=str(d.pk),filename=d.filename,state=d.stage)
            require(d.stage=='draft','附件任务已取消或失效，请重新上传')
            folder=p.folder_for(user,d.folder_id)
            rule=effective_folder_rule(folder)['rule']
            require(rule is not None,'目录规则已变化，请刷新后重试')
            opts=p.option(folder)
            tag=clean_attachment_tag(tag,rule) or clean_attachment_tag(opts.get('attachment_tag'),rule) or '行程单'
            clean_values={}
            for f in rule.fields:
                k=f['key']
                clean_values[k]=validate_field_value(f,raw_values.get(k,''),rule.separator)
            if folder.library=='learning':
                used_keys=set(LearningItem.active().filter(parent=folder,library='learning').values_list('name_key',flat=True))
            else:
                used_keys={
                    str(r.data.get('filename') or r.data.get('name') or '').casefold()
                    for r in Resource.active().filter(library_folder=folder)
                }
            final_name=allocate_attachment_filename(rule,d.original,clean_values,used_keys,tag=tag)
            matched_number=''
            matched_name=''
            if matched_id:
                candidates=_folder_invoice_candidates(folder)
                hit=next((c for c in candidates if c['id']==matched_id),None)
                if hit:
                    matched_number=hit.get('number','')
                    matched_name=hit.get('filename','')
            direct_pub=p.direct(user,folder) or not opts.get('manual',True)
            orig_path=p.original(d)
            require(orig_path.is_file(),'附件原件已丢失，请重新上传')
            with File(orig_path.open('rb'),name=final_name) as upload:
                if folder.library=='learning':
                    item=insert_item(user,folder,final_name,upload)
                    item.review_status='approved' if direct_pub else 'pending'
                    item.save(update_fields=['review_status'])
                    p.capture(item,rule,clean_values,d.original)
                    pub_key=p.key(item)
                else:
                    category=Category.objects.get(slug=folder.library,visible=True)
                    sub=UploadSubmission(category=category,category_name=category.name,uploader=user,
                        uploader_name=user.username,target_folder=folder.pk,title=Path(final_name).stem[:100],
                        status='approved' if direct_pub else 'pending',size=upload.size,filename=final_name,
                        reviewed_at=_tz.now() if direct_pub else None)
                    store_upload(storage_path(sub),upload,sub.save)
                    if direct_pub:
                        item=publish_submission(sub,category,folder=folder)
                        sub.resource=item
                        sub.save(update_fields=['resource'])
                        p.capture(item,rule,clean_values,d.original)
                        pub_key=p.key(item)
                    else:
                        p.capture(sub,rule,clean_values,d.original,sub=True)
                        pub_key=''
            amt_dec=folder_export.amounts(extracted.get('amount',''))
            reason=(f'关联发票：{matched_number}（{matched_name}）' if matched_number
                    else (f'关联文件：{matched_name}' if matched_name else '独立附件'))
            rec=d.pages.filter(page=1).first()
            rec_fields={
                'number':matched_number,
                'date':str(extracted.get('date') or ''),
                'total':f'{amt_dec:.2f}' if amt_dec is not None else '',
                'matched_invoice_id':matched_id,
                'matched_invoice_name':matched_name,
                'tag':tag,
            }
            if rec is None:
                rec=InvoiceRecord.objects.create(
                    document=d,page=1,kind='attachment',name=final_name,fields=rec_fields,values=clean_values,
                    amount=amt_dec,booked=None,effective=None,state='accepted' if direct_pub else 'approval',
                    reason=reason,initial={'kind':'attachment','data':extracted},
                )
            else:
                rec.kind='attachment'
                rec.name=final_name
                rec.fields=rec_fields
                rec.values=clean_values
                rec.amount=amt_dec
                rec.booked=None
                rec.effective=None
                rec.state='accepted' if direct_pub else 'approval'
                rec.reason=reason
                rec.save()
            InvoiceEvent.objects.create(record=rec,state=rec.state,actor=user,note=reason[:245],details={'attachment':True})
            d.filename=final_name
            d.published=pub_key
            d.stage='released' if direct_pub else 'pending'
            d.save(update_fields=['filename','published','stage'])
            audit(request,'invoice.attachment.submit',d.pk)
        return result(ok=True,doc=str(d.pk),filename=final_name,state=d.stage)
    if op=='scan':
        folder=p.folder_for(user,data.get('folder'))
        if folder.library!='learning':
            catalog_category(folder.library)
        opts=p.option(folder)
        rule=effective_folder_rule(folder)['rule']
        require(rule is not None,'该目录未关联规则文件夹，请先在「资源与管理 → 规则文件夹」中配置')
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
        if op=='cancel' and data.get('doc') and not data.get('job'):
            InvoiceDocument.objects.filter(pk=data['doc'],owner=user,stage__in=('reading','draft')).update(stage='cancelled')
            return result(ok=True)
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
    if op in ('list','column_values','report_export'):
        response=report(request,data,operation=op)
        if op=='report_export':
            audit(request,'invoice.report.export',data.get('column') or 'details')
        return response
    if op=='uploader_candidates':
        from . import invoice_correct
        return invoice_correct.uploader_candidates(request, data)
    if op=='change_owner':
        from . import invoice_correct
        return invoice_correct.change_owner(request, data)
    if op=='correct_load':
        from . import invoice_correct
        return invoice_correct.correct_load(request, data)
    if op=='correct_save':
        from . import invoice_correct
        return invoice_correct.correct_save(request, data)
    if op=='supp_edit':
        from . import invoice_bridge
        return invoice_bridge.edit_supplementary(request, data)
    if op=='supp_delete':
        from . import invoice_bridge
        return invoice_bridge.delete_supplementary(request, data)
    if op in ('review','detail'):
        r=InvoiceRecord.objects.select_related('document').filter(pk=num(data.get('id'))).first()
        if not r:
            raise Http404
        folder=managed_folder(request,r.document.folder_id)
        check(p.allowed(user,folder,'invoice_review') or (op=='detail' and (p.allowed(user,folder,'invoice_stats') or p.allowed(user,folder,'invoice_correct') or r.document.owner_id==user.pk)))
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


@endpoint(['GET','HEAD'],authenticated=True)
def supp_download(request,identity,attachment,inline=False):
    from . import invoice_bridge
    return invoice_bridge.serve_supplementary(request,identity,attachment,inline=inline)


@endpoint(['GET'],authenticated=True)
def download(request,kind,identity):
    if kind=='inline':
        from . import invoice_bridge
        return invoice_bridge.inline_file_preview(request,identity)
    user=request.user
    if kind=='export':
        task=InvoiceTask.objects.filter(owner=user,pk=identity,kind='export',status='done').first()
        if not task:
            raise Http404
        check(can(user,'folder_export'))
        folder_export.collect(user,task.payload,request)
        path=p.private(task.pk.hex+'.xlsx')
        name=f'{BRAND_NAME}-文件明细.xlsx'
    else:
        d=InvoiceDocument.objects.filter(pk=identity).exclude(stage='trashed').first()
        if not d:
            raise Http404
        folder=p.folder_for(user,d.folder_id)
        admin=p.allowed(user,folder,'invoice_original')
        library_access=not (admin or d.owner_id==user.pk)
        if library_access and (kind not in ('bundle','original') or not d.published or d.stage!='released'):
            raise PermissionDenied
        check(admin or d.owner_id==user.pk or library_access)
        if d.published and not user.is_superuser:
            from .download_policy import permitted_resources,permitted_learning
            prefix,ident=d.published.split(':',1)
            if prefix=='res':
                item=permitted_resources(p.Resource.active().filter(slug=ident,visible=True,category__visible=True),user).first()
            else:
                item=permitted_learning(p.LearningItem.active().filter(pk=ident,review_status='approved'),user).first()
            check(item)
            if library_access:
                p.guard_file(item)
            denial=require_password(request,item)
            if denial is not None:
                return denial
        denial=require_password(request,folder)
        if denial is not None and not user.is_superuser:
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
        elif kind=='bundle':
            check(admin or d.stage=='released')
        else:
            check(kind=='original' and (admin or d.stage=='released'))
    if not path.is_file():
        raise Http404
    if kind=='bundle':
        from . import invoice_bridge
        ch,sp=(invoice_bridge.library_bundle_files(request,folder,d) if library_access
               else invoice_bridge.bundle_files_for_doc(user,folder,d,admin))
        if not ch and not sp:
            return FileResponse(path.open('rb'),as_attachment=True,filename=name,content_type='application/octet-stream')
        body,fname,ctype=invoice_bridge.merge_or_zip_bundle((name,path),ch,sp)
        return FileResponse(body,as_attachment=True,filename=fname,content_type=ctype)
    return FileResponse(path.open('rb'),as_attachment=True,filename=name,content_type='application/octet-stream')
