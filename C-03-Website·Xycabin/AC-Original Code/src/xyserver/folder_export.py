"""Build a stable, permission-filtered export plan shared by preview, worker and download."""
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from functools import lru_cache
import re
from django.core.exceptions import ValidationError
from . import account_excel, download_policy as access
from .models import LearningItem, Resource, InvoiceRecord, InvoiceDocument, UploadFieldSnapshot, InvoiceTask
from .folder_rules import (validate_field_value, split_filename_extension, effective_folder_rule,
                           strip_auto_timestamp_suffix)
from .invoice_policy import allowed, tree, stamp, require, key, STATES, RELEASED, LABELS, ALIASES
from .invoice_ocr import TYPES

BASE = ['文件名称','原始文件名','页码','上传人']
DETAIL = ['核验状态','说明','票面金额','初次入库金额','当前有效金额','最近查验时间']
STANDARD = ['文件名称','原始文件名','上传人','发票号','发票号码','开票日期','价税合计','不含税金额',
            '购买方名称','购买方税号','销售方名称','页码','销售方税号','税额','票种',*DETAIL]
MONEY = {'价税合计','不含税金额','税额','票面金额','初次入库金额','当前有效金额'}
MONEY_FORMAT = '#,##0.00_);[Red](#,##0.00)'
BAD = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def parse_old(rule,name):
    if not rule:
        return [],{},''
    schema = rule.fields
    stem = strip_auto_timestamp_suffix(split_filename_extension(name,rule.allowed_extensions)[0], rule)
    parts = stem.split(rule.separator)
    # Bound the number of alternatives. A value is usable only if all parses agree.
    @lru_cache(None)
    def paths(i,j):
        if i==len(schema):
            return [()] if j==len(parts) else []
        f = schema[i]
        results = []
        if j<len(parts) and parts[j]:
            try:
                val = validate_field_value(f,parts[j],rule.separator)
                results.extend((val,*tail) for tail in paths(i+1,j+1))
            except ValidationError:
                pass
        if not f.get('required'):
            results.extend(('',*tail) for tail in paths(i+1,j))
        return results[:32]
    candidates = paths(0,0)
    values = {}
    if len(candidates)<32:
        for i,f in enumerate(schema):
            found = {p[i] for p in candidates}
            if len(found)==1:
                values[f['key']] = found.pop()
    if not candidates and all(f.get('required') for f in schema) and len(parts)==len(schema):
        for f,v in zip(schema,parts):
            try:
                values[f['key']] = validate_field_value(f,v,rule.separator)
            except ValidationError:
                pass
    missing = [f['label'] for f in schema if f['key'] not in values]
    return schema,values,('待核对 · '+'、'.join(missing) if missing else '历史文件名解析')


def amounts(v):
    try:
        amount=Decimal(str(v))
        if amount.is_finite() and amount.adjusted()<15:
            return amount
    except InvalidOperation:
        pass
    return None


def mapped(schema,values):
    out={}
    for f in schema:
        v = values.get(f['key'],values.get(f['label'],''))
        kind=f.get('field_type','text')
        if f['label']=='票种' and str(v) in TYPES:
            v=TYPES[str(v)]
        if kind=='number' and not re.search('号码|税号|编号|代码|账号|证件|电话|工号',f['label']):
            value=amounts(v)
            if value is not None and len(str(v).replace('.',''))<=15 and not re.match('^0[0-9]',str(v)):
                v=value
        out[(f['label'],kind)] = v
    return out


def collect(user, params, request=None):
    ids = params.get('ids')
    require(type(params.get('flat', True)) is bool and type(params.get('empty', True)) is bool,
            '请选择有效的排版和空目录选项')
    require(isinstance(ids,list) and 0<len(ids)<=5000 and all(isinstance(s,str) for s in ids),'请选择 1 至 5000 个目录')
    folders=tree(user)
    by_id={str(i):x for i,x in folders.items()}
    selected={s:by_id[s] for s in ids if s in by_id}
    excluded=False
    children=defaultdict(list)
    for f in folders.values():
        children[f.parent_id].append(f)
    def eligible(x):
        if not allowed(user,x,'folder_export'):
            return False
        # Export must never bypass an inherited download password.
        return user.is_superuser or not access.effective_password(x)
    selected_ok={x.pk:x for x in selected.values() if eligible(x)}
    excluded=len(selected_ok)!=len(set(ids))
    roots=[]
    for x in selected_ok.values():
        ancestor=x.parent
        while ancestor and ancestor.pk not in selected_ok and eligible(ancestor):
            ancestor=ancestor.parent
        if not ancestor or ancestor.pk not in selected_ok:
            roots.append(x)
    sections={}
    sheets=[]
    for root in roots:
        stack=[(root,())]
        groups=[]
        while stack:
            x,path=stack.pop()
            if not eligible(x):
                excluded=True
                continue
            if x.pk in sections:
                continue
            group={'path':path,'folder':str(x.pk),'rows':[]}
            groups.append(group)
            sections[x.pk]=group
            stack.extend((c,(*path,c.name)) for c in reversed(children[x.pk]))
        sheets.append((root.name,groups))
    require(sheets,'没有可以导出的文件夹，请核对授权或重新选择')
    files=access.permitted_learning(LearningItem.active().filter(parent_id__in=sections,kind='file',review_status='approved'),user)
    resources=access.permitted_resources(Resource.active().filter(library_folder_id__in=sections,visible=True,category__visible=True),user)
    snapshots={s.identity:s for s in UploadFieldSnapshot.objects.all()}
    pages=InvoiceRecord.objects.filter(document__folder_id__in=sections,document__stage__in=['pending','partial','released'],state__in=RELEASED).select_related('document','document__owner').order_by('document_id','page')
    emitted=set(InvoiceDocument.objects.filter(stage__in=['pending','partial','released']).exclude(published='').values_list('published',flat=True))
    visible=set()
    for records,prefix,ident in [(files,'file:','pk'),(resources,'res:','slug')]:
        visible.update(prefix+str(pk) for pk,pwd in records.values_list(ident,'download_password')
                       if not pwd or user.is_superuser)
    count=0
    supp_parents={}
    for r in pages:
        d=r.document
        if d.published and d.published not in visible:
            excluded=True
            continue
        row=mapped(d.schema,r.values)
        for k,label in LABELS.items():
            v=r.fields.get(k,'')
            if v and not any(i[0]==label for i in row):
                if k in ('total','net','tax'):
                    val=amounts(v)
                elif k=='type':
                    val=TYPES.get(v,v)
                else:
                    val=v
                row[(label,'invoice')]=val
        state=STATES[r.state] if r.kind=='invoice' else '关联附件'
        row.update(zip(BASE,[d.filename,d.original,r.page,d.owner.username if d.owner else '']))
        row.update(zip(DETAIL,[state,r.reason,r.amount,r.booked,r.effective,r.checked.isoformat() if r.checked else '']))
        # Include the relationship in the preview stamp. Never find parents by file name or amount.
        row['_id']=f'rec:{r.pk}'
        row['_attachment']=r.kind!='invoice'
        row['_parent']=str(r.fields.get('matched_invoice_id') or '') if row['_attachment'] else ''
        row['_linked']=r.state=='linked'
        row['_fields']={label:r.fields[k] for k,label in LABELS.items() if k in r.fields}
        sections[d.folder_id]['rows'].append(row)
        if r.kind=='invoice' and d.published:
            supp_parents.setdefault(d.published,(sections[d.folder_id]['rows'],row))
        count+=1
    for qs in (files.select_related('owner'),resources):
        for item in qs.iterator(chunk_size=500):
            uid=key(item)
            if uid in emitted:
                continue
            catalog=isinstance(item,Resource)
            parent=item.library_folder_id if catalog else item.parent_id
            if item.download_password and not user.is_superuser:
                excluded=True
                continue
            if catalog:
                name=item.data.get('filename') or item.data.get('name') or item.slug
                sub=getattr(item,'submission',None)
                owner=(sub.uploader.username if sub and sub.uploader_id else item.data.get('author',''))
            else:
                name=item.name
                owner=item.owner.username if item.owner else ''
            saved=snapshots.get(uid)
            if saved:
                schema,values,note=saved.schema,saved.values,''
            else:
                schema,values,note=parse_old(effective_folder_rule(folders[parent])['rule'],name)
            row=mapped(schema,values)
            inv_extra=values.get('__invoice__') if isinstance(values,dict) and isinstance(values.get('__invoice__'),dict) else {}
            if inv_extra:
                row['_fields']={label:inv_extra[k] for k,label in LABELS.items() if inv_extra.get(k)}
                for k,label in LABELS.items():
                    v=inv_extra.get(k,'')
                    if v and not any(i[0]==label for i in row):
                        if k in ('total','net','tax'):
                            val=amounts(v)
                        elif k=='type':
                            val=TYPES.get(v,v)
                        else:
                            val=v
                        row[(label,'invoice')]=val
            row.update(zip(BASE,[name,saved.filename if saved else name,'',owner]))
            row['说明']=note
            row['_id']=uid
            sections[parent]['rows'].append(row)
            supp_parents.setdefault(uid,(sections[parent]['rows'],row))
            count+=1
    # Include supplementary file_attachments entries on visible parent items, marked 补充附件.
    if supp_parents:
        from . import file_attachments
        targets=list(supp_parents)
        idx=file_attachments.indexes(targets)
        for target,(rows_list,parent_row) in supp_parents.items():
            entries=sorted(idx.get(target,()),key=lambda e:(e.get('created_at',''),e.get('id','')))
            for e in entries:
                name=e.get('name') or '附件'
                tag=(e.get('tag') or '').strip()
                note=(e.get('note') or '').strip()
                summary=' · '.join(x for x in (tag,note) if x)
                srow={}
                srow.update(zip(BASE,[name,name,'',e.get('owner') or '']))
                srow.update(zip(DETAIL,['补充附件',summary,None,None,None,'']))
                srow['_id']='fa:'+str(e.get('id'))
                srow['_attachment']=True
                srow['_parent']=parent_row['_id']
                rows_list.append(srow)
                count+=1
    # Denied directories and files never contribute to the preview totals.
    digest=stamp([(name,[(g['folder'],g['path'],[list(r.items()) for r in g['rows']]) for g in groups]) for name,groups in sheets])
    preview=dict(sheets=[n for n,_ in sheets],folders=len(sections),rows=count,excluded=excluded,
                 pending=sum('待核对' in r.get('说明','') for g in sections.values() for r in g['rows']),
                 stamp=stamp([digest,excluded,params.get('flat',True),params.get('empty',True)]))
    if params.get('stamp'):
        require(params['stamp']==preview['stamp'],'数据或权限已变化，请重新预览并确认')
    return preview,sheets


def ordered_details(rows):
    """Only group attachments with an authorized parent in the same directory."""
    parents = {r['_id'] for r in rows if r['_id'] and not r.get('_attachment')}
    children = defaultdict(list)
    for row in rows:
        if row.get('_parent') in parents:
            children[row['_parent']].append(row)
    for row in rows:
        if row.get('_parent') not in children:
            yield row
            yield from children.get(row['_id'], ())


def standard_values(row):
    values = {k:row[k] for k in BASE+DETAIL if k in row}
    for field, value in row.items():
        if not isinstance(field, tuple) or value in ('', None):
            continue
        label = field[0]
        if label in STANDARD and label not in BASE+DETAIL:
            values[label] = value
        if label in ALIASES:
            values.setdefault(LABELS[ALIASES[label]], value)
    for label, value in row.get('_fields', {}).items():
        if value not in (None, ''):
            if label=='票种':
                value=TYPES.get(str(value), value)
            values[label]=value
    if row.get('_attachment') or row.get('_linked'):
        if values.get('票面金额') is None:
            values['票面金额']=values.get('价税合计')
        values['价税合计']=values['不含税金额']=None
    elif values.get('价税合计') in (None, ''):
        values['价税合计']=values.get('票面金额')
    for label in MONEY:
        if values.get(label) not in (None, ''):
            number=amounts(values[label])
            if number is not None:
                values[label]=number
    for label in ('发票号','发票号码','购买方税号','销售方税号'):
        if values.get(label) is not None:
            values[label]=str(values[label])
    return [values.get(k) for k in STANDARD]


def standard_sheet(ws,groups,cols,depth,empty,task):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    extra=[k for k in cols if k[0] not in STANDARD or k[0] in BASE+DETAIL]
    labels=[f'第{i+1}级文件夹' for i in range(depth)]
    used=set(STANDARD+labels)
    for label,kind in extra:
        name=label if label not in used else f'{label}（{kind}）'
        while name in used:
            name+='*'
        labels.append(name)
        used.add(name)
    headers=STANDARD+labels
    require(len(headers)<=16384,'工作表列数超出上限，请拆分选择')
    ws.sheet_view.zoomScale=85
    ws.sheet_view.zoomScaleNormal=85
    body=Font(name='宋体',size=11,bold=True)
    heading=Font(name='宋体',size=11,bold=True,color='FFFFFF')
    blue=PatternFill('solid',fgColor='255D93')
    center=Alignment(horizontal='center',vertical='center')
    for letter in ('G','H'):
        cell=ws[letter+'1']
        cell.value=f'=SUBTOTAL(9,{letter}3:{letter}1048576)'
        cell.font=body
    for j,label in enumerate(headers,1):
        cell=ws.cell(2,j,BAD.sub('',label))
        cell.data_type='s'
        cell.font=heading
        cell.fill=blue
        cell.alignment=center
        ws.column_dimensions[get_column_letter(j)].width={1:36+2/3,2:31,7:10+1/9,8:12+5/9}.get(j,24)
    ws.row_dimensions[2].height=22
    line=2
    parents={g['path'][:i] for g in groups if g['rows'] for i in range(len(g['path']))}
    for group in groups:
        loc=group['path']
        rows=group['rows']
        if not rows and empty and loc not in parents:
            rows=[{'_id':None,'文件名称':'无可导出明细'}]
        for row in ordered_details(rows):
            line+=1
            require(line<=1048576,'行数超过工作表上限，请拆分选择')
            if task and line%500==0:
                require(InvoiceTask.objects.filter(pk=task.pk,status='running').exists(),'任务已取消')
            ws.row_dimensions[line].height=19
            values=standard_values(row)+list(loc)+[None]*(depth-len(loc))+[row.get(k) for k in extra]
            for j,v in enumerate(values,1):
                cell=ws.cell(line,j)
                if isinstance(v,str):
                    cell.value=BAD.sub('',v)
                    cell.data_type='s'
                else:
                    cell.value=v
                cell.font=body
                cell.alignment=center
                if headers[j-1] in MONEY or isinstance(v,Decimal):
                    cell.number_format=MONEY_FORMAT
    ws.auto_filter.ref=f'A2:{get_column_letter(len(headers))}{line}'


def generate(user,params,path,task=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    preview,sheets=collect(user,params)
    flat=params.get('flat',True)
    book=Workbook()
    book.remove(book.active)
    used=set()
    for idx,(name,groups) in enumerate(sheets):
        title=re.sub(r'[\[\]*?:/\\\x00-\x1f]','_',name).strip(" '")[:31] or '目录'
        base,n=title,1
        while title.casefold() in used:
            n+=1
            suffix=f' ({n})'
            title=base[:31-len(suffix)]+suffix
        used.add(title.casefold())
        ws=book.create_sheet(title)
        ws.sheet_properties.outlinePr.summaryBelow=False
        ws.sheet_view.showGridLines=False
        ws.freeze_panes='B3'
        ws.sheet_properties.pageSetUpPr.fitToPage=True
        cols=list(dict.fromkeys(k for g in groups for r in g['rows'] for k in r if isinstance(k,tuple)))
        depth=max(len(g['path']) for g in groups)
        if flat:
            standard_sheet(ws,groups,cols,depth,params.get('empty',True),task)
            if task:
                InvoiceTask.objects.filter(pk=task.pk,status='running').update(progress=int(95*(idx+1)/len(sheets)))
            continue
        width=len(BASE)+len(cols)+len(DETAIL)
        require(width<=16384,'工作表列数超出上限，请拆分选择')
        line=0
        def write(values,color='',level=0,merge=False):
            nonlocal line
            line+=1
            require(line<=1048576,'行数超过工作表上限，请拆分选择')
            ws.row_dimensions[line].outlineLevel=min(level,7)
            ws.row_dimensions[line].height=22 if color else 19
            for i,v in enumerate(values,1):
                cell=ws.cell(line,i)
                if isinstance(v,str):
                    cell.value=BAD.sub('',v)
                    cell.data_type='s'
                else:
                    cell.value=v
                    if isinstance(v,Decimal):
                        cell.number_format='#,##0.00;[Red]-#,##0.00'
                if color:
                    cell.fill=PatternFill('solid',fgColor=color)
                    cell.font=Font(bold=True,color='FFFFFF' if color in ('173054','255D93') else '203D60')
                if merge:
                    cell.alignment=Alignment(indent=min(35,level),vertical='center')
                else:
                    cell.alignment=Alignment(horizontal='center',vertical='center')
            if merge:
                ws.merge_cells(start_row=line,end_row=line,start_column=1,end_column=width)
        def header(keys):
            labels=[k[0] if sum(c[0]==k[0] for c in cols)==1 else f'{k[0]}（{k[1]}）' for k in keys]
            write(BASE+labels+DETAIL,'255D93')
        write([name+'  ·  仅统计确认时已授权范围  ·  '+('已过滤无导出权限项' if preview['excluded'] else '按目录权限导出')],'173054',merge=True)
        total=Decimal(0)
        for group in groups:
            loc=group['path']
            level=len(loc)
            rows=group['rows']
            if level and (rows or params.get('empty',True) or any(g['path'][:level]==loc and g['rows'] for g in groups)):
                write([loc[-1]],'CDE2FB' if level==1 else 'E3EEFB',level-1,True)
            if not rows:
                if params.get('empty',True) and not any(g['path'][:level]==loc and g['rows'] for g in groups):
                    write(['无可导出明细'],'F2F6FC',level,True)
                continue
            last=None
            subtotal=Decimal(0)
            for row in rows:
                keys=[k for k in row if isinstance(k,tuple)]
                if last!=keys:
                    header(keys)
                    ws.row_dimensions[line].outlineLevel=min(7,level)
                    last=keys
                val=row.get('当前有效金额')
                if val is None and not row.get('核验状态'):
                    val=next((amounts(row[k]) for k in keys if k[0] in ('价税合计','发票金额','金额','价税合计金额')),None)
                subtotal+=val or 0
                write([row.get(k,'') for k in [*BASE,*keys,*DETAIL]],
                      'FFE7C7' if '待核对' in row.get('说明','') else '',level)
                if task and line%500==0:
                    require(InvoiceTask.objects.filter(pk=task.pk,status='running').exists(),'任务已取消')
            total+=subtotal
            if level:
                write(['本级小计',subtotal],'EFF6FC',level)
        write(['工作表合计',total],'173054')
        for col in range(1,width+1):
            ws.column_dimensions[get_column_letter(col)].width=31 if col<=depth+2 else 24
        if task:
            InvoiceTask.objects.filter(pk=task.pk,status='running').update(progress=int(95*(idx+1)/len(sheets)))
    book.save(path)
