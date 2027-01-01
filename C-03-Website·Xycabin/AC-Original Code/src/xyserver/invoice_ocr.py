"""Local extraction and explicitly budgeted Baidu invoice requests."""
import base64
from datetime import datetime
from decimal import Decimal
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from cryptography.fernet import Fernet, InvalidToken
from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction
from django.db.models import Sum
from django.utils import timezone
from .invoice_policy import require, original, LABELS, option
from .models import InvoiceApiUsage, SiteSettings

TYPES={'elec_invoice_normal':'数电普通发票','elec_invoice_special':'数电专用发票',
       'normal':'增值税普通发票','special':'增值税专用发票','elec_normal':'增值税电子普通发票'}
ATTACHMENT_FIELDS={
    'amount':'金额（匹配发票价税合计）',
    'date':'日期（匹配开票日期）',
    'number':'发票号码（直接匹配票号）',
    'seller':'销售方 / 商家名称',
    'buyer':'购买方名称',
    'tax_id':'税号（购/销方税号）',
}
ATTACHMENT_SHORT_LABELS={
    'amount':'金额','date':'日期','number':'发票号码','seller':'销售方名称','buyer':'购买方名称','tax_id':'税号',
}
OCR_ENGINES={
    'vat_invoice':'增值税发票识别（结构化字段）',
    'general_basic':'通用文字识别（标准版）',
    'general':'通用文字识别（标准含位置版）',
    'accurate_basic':'通用文字识别（高精度版）',
    'accurate':'通用文字识别（高精度含位置版）',
}
BAIDU_SETTINGS_KEY='invoice_baidu'
CURRENCY=r'(-?\d{1,15}\.\d\d)'
LOCK=threading.Lock()
TOKENS={}


class Unavailable(Exception):
    pass


def _baidu_cipher():
    digest=hashlib.sha256(b'xycabin-baidu-v1\0'+settings.SECRET_KEY.encode('utf-8')).digest()
    return Fernet(base64.urlsafe_b64encode(digest))


def _encrypt(value):
    return _baidu_cipher().encrypt(value.encode('utf-8')).decode('ascii')


def _decrypt(token):
    if not token:
        return ''
    try:
        return _baidu_cipher().decrypt(token.encode('ascii')).decode('utf-8')
    except (InvalidToken, UnicodeError, ValueError):
        raise Unavailable('百度接口凭证无法读取，请在「调用API」重新保存') from None


def _mask(value):
    if not value:
        return ''
    if len(value)<=8:
        return '****'
    return value[:4]+'****'+value[-4:]


def _clean_secret(value,label):
    text=str(value or '').strip()
    if re.search(r'[\x00-\x1f\x7f]',text):
        raise ValidationError(f'{label}不能包含换行或控制字符')
    if len(text)>256:
        raise ValidationError(f'{label}长度超出限制')
    return text


def baidu_config_raw():
    return SiteSettings.objects.filter(key=BAIDU_SETTINGS_KEY).values_list('data',flat=True).first() or {}


def active_ocr_engine(cfg=None):
    cfg=baidu_config_raw() if cfg is None else cfg
    engine=cfg.get('ocr_engine','vat_invoice')
    return engine if engine in OCR_ENGINES else 'vat_invoice'


def public_baidu_config():
    cfg=baidu_config_raw()
    has_db=bool(cfg.get('ak_encrypted') and cfg.get('sk_encrypted'))
    env_ok=bool(os.getenv('XYCABIN_BAIDU_AK') and os.getenv('XYCABIN_BAIDU_SK'))
    separate=bool(cfg.get('separate_verify'))
    has_verify=bool(cfg.get('verify_ak_encrypted') and cfg.get('verify_sk_encrypted'))
    return {
        'ocr_engine':active_ocr_engine(cfg),
        'ocr_engines':OCR_ENGINES,
        'has_credentials':has_db,
        'ak_hint':cfg.get('ak_hint','') if has_db else '',
        'env_fallback':env_ok,
        'configured':has_db or env_ok,
        'separate_verify':separate,
        'has_verify_credentials':has_verify,
        'verify_ak_hint':cfg.get('verify_ak_hint','') if has_verify else '',
        'verify_configured':has_verify if separate else (has_db or env_ok),
    }


def save_baidu_config(data):
    require(isinstance(data,dict),'配置格式无效')
    with transaction.atomic():
        row,_=SiteSettings.objects.select_for_update().get_or_create(key=BAIDU_SETTINGS_KEY)
        cfg=dict(row.data or {})
        if 'ocr_engine' in data:
            engine=str(data.get('ocr_engine','')).strip()
            require(engine in OCR_ENGINES,'不支持的百度 OCR 接口类型')
            cfg['ocr_engine']=engine
        clear=bool(data.get('clear_credentials'))
        ak=_clean_secret(data.get('ak',''),'API Key')
        sk=_clean_secret(data.get('sk',''),'Secret Key')
        require(not (clear and (ak or sk)),'不能同时清除和填写新凭证')
        if clear:
            for k in ('ak_encrypted','sk_encrypted','ak_hint'):
                cfg.pop(k,None)
        elif ak or sk:
            require(bool(ak and sk),'保存新凭证时请同时填写 API Key 和 Secret Key')
            cfg['ak_encrypted']=_encrypt(ak)
            cfg['sk_encrypted']=_encrypt(sk)
            cfg['ak_hint']=_mask(ak)
        if 'separate_verify' in data:
            cfg['separate_verify']=bool(data.get('separate_verify'))
        clear_verify=bool(data.get('clear_verify_credentials'))
        vak=_clean_secret(data.get('verify_ak',''),'验真 API Key')
        vsk=_clean_secret(data.get('verify_sk',''),'验真 Secret Key')
        require(not (clear_verify and (vak or vsk)),'不能同时清除和填写新验真凭证')
        if clear_verify:
            for k in ('verify_ak_encrypted','verify_sk_encrypted','verify_ak_hint'):
                cfg.pop(k,None)
        elif vak or vsk:
            require(bool(vak and vsk),'保存验真独立凭证时请同时填写 API Key 和 Secret Key')
            cfg['verify_ak_encrypted']=_encrypt(vak)
            cfg['verify_sk_encrypted']=_encrypt(vsk)
            cfg['verify_ak_hint']=_mask(vak)
        row.data=cfg
        row.save(update_fields=['data'])
    with LOCK:
        TOKENS.clear()
    return public_baidu_config()


def resolve_credentials(service):
    cfg=baidu_config_raw()
    if service=='verify' and cfg.get('separate_verify'):
        ak=_decrypt(cfg.get('verify_ak_encrypted',''))
        sk=_decrypt(cfg.get('verify_sk_encrypted',''))
        if ak and sk:
            return ak,sk
        raise Unavailable('已启用独立验真凭证，但尚未填写验真 API Key / Secret Key')
    ak=_decrypt(cfg.get('ak_encrypted',''))
    sk=_decrypt(cfg.get('sk_encrypted',''))
    if ak and sk:
        return ak,sk
    ak,sk=os.getenv('XYCABIN_BAIDU_AK'),os.getenv('XYCABIN_BAIDU_SK')
    if ak and sk:
        return ak,sk
    raise Unavailable('服务端尚未配置百度接口凭证，请前往「发票管理 → 调用API」配置')


def total_usage(folder=None):
    now=timezone.localtime()
    rows=InvoiceApiUsage.objects.filter(created__gte=now.replace(day=1,hour=0,minute=0,second=0,microsecond=0))
    if folder:
        rows=rows.filter(folder=folder)
    return {'calls':rows.count(),'today':rows.filter(created__date=now.date()).count(),
            'estimate':rows.aggregate(s=Sum('estimate'))['s'] or Decimal('0')}


def reserve(folder, service):
    with transaction.atomic():
        row,_=SiteSettings.objects.select_for_update().get_or_create(key='invoice_budget')
        root=row.data
        unit=Decimal(str(root.get('ocrPrice' if service=='ocr' else 'verifyPrice',0)))
        pairs=[(root,total_usage())]
        if folder is not None:
            pairs.append((option(folder),total_usage(folder)))
        for limits,used in pairs:
            daily=int(limits.get('daily') or 0)
            if daily>0 and used['today']>=daily:
                raise Unavailable('云端每日调用次数已达上限，请调整限额或明日重试')
            budget=Decimal(str(limits.get('budget') or 0))
            if budget>0 and unit>0 and used['estimate']+unit>budget:
                raise Unavailable('本月云端费用已达上限，请调整预算或等待下月恢复')
        InvoiceApiUsage.objects.create(folder=folder,service=service,estimate=unit)


def remote(path,body):
    req=urllib.request.Request('https://aip.baidubce.com/'+path,
        data=urllib.parse.urlencode(body).encode(),
        headers={'Accept':'application/json','Content-Type':'application/x-www-form-urlencoded'})
    try:
        with urllib.request.urlopen(req,timeout=18) as res:
            return json.loads(res.read(2*1024*1024))
    except urllib.error.HTTPError as exc:
        try:
            payload=json.loads(exc.read(256*1024).decode('utf-8','replace'))
            if isinstance(payload,dict):
                return payload
        except Exception:
            pass
        raise


def fetch_token(ak,sk,*,force=False):
    cache_key=hashlib.sha256((ak+'\0'+sk).encode('utf-8')).hexdigest()
    with LOCK:
        cached=TOKENS.get(cache_key)
        if not force and cached and time.monotonic()<cached[1]:
            return cached[0]
    reply=remote('oauth/2.0/token',dict(grant_type='client_credentials',client_id=ak,client_secret=sk))
    if not isinstance(reply,dict) or not reply.get('access_token'):
        desc=str(reply.get('error_description') or reply.get('error') or '鉴权响应无效') if isinstance(reply,dict) else '鉴权响应无效'
        raise Unavailable('百度鉴权失败：'+desc[:120])
    token=reply['access_token']
    expires=int(reply.get('expires_in',3600))
    with LOCK:
        TOKENS[cache_key]=(token,time.monotonic()+max(60,expires-120))
    return token


def test_credentials(service='ocr',ak='',sk=''):
    ak=_clean_secret(ak,'API Key') if ak else ''
    sk=_clean_secret(sk,'Secret Key') if sk else ''
    if ak or sk:
        require(bool(ak and sk),'测试临时凭证时请同时填写 API Key 和 Secret Key')
    else:
        ak,sk=resolve_credentials(service)
    try:
        fetch_token(ak,sk,force=True)
    except Unavailable:
        raise
    except Exception:
        raise Unavailable('无法连接百度智能云鉴权接口，请检查服务器网络后重试') from None
    engine=active_ocr_engine()
    return {
        'ok':True,
        'service':service,
        'engine':engine,
        'engine_label':OCR_ENGINES[engine],
        'message':'百度智能云鉴权成功，可正常获取 Access Token（当前 OCR 接口：'+OCR_ENGINES[engine]+'）'
                  if service=='ocr' else '百度智能云发票验真凭证鉴权成功，可正常调用验真接口',
    }


def _baidu_error_message(result,api):
    code=result.get('error_code')
    msg=str(result.get('error_msg') or '')
    if code in (6,18,19,17,282000,282003,282004):
        hints={
            6:f'百度应用未开通「{api}」接口权限，请在百度智能云控制台勾选开通',
            17:f'百度接口「{api}」今日免费或购买额度已耗尽',
            18:f'百度接口「{api}」请求过于频繁（QPS 超限），请稍后重试',
            19:f'百度接口「{api}」调用总额度已耗尽，请检查资源包余额',
        }
        if code in hints:
            return hints[code]
    if code:
        return f'百度接口返回错误（{code}）：{msg[:100]}'
    return '接口未返回有效字段，请核对服务权限及额度'


def call(folder,service,body,*,api_name=None):
    ak,sk=resolve_credentials(service)
    cache_key=hashlib.sha256((ak+'\0'+sk).encode('utf-8')).hexdigest()
    try:
        token=fetch_token(ak,sk)
        reserve(folder,service)
        api=api_name or (active_ocr_engine() if service=='ocr' else 'vat_invoice_verification')
        result=remote('rest/2.0/ocr/v1/'+api+'?access_token='+urllib.parse.quote(token,safe=''),body)
        if not isinstance(result,dict):
            raise Unavailable('接口返回格式异常，请稍后重试')
        if result.get('error_code') in (110,111):
            with LOCK:
                TOKENS.pop(cache_key,None)
        if result.get('error_code'):
            raise Unavailable(_baidu_error_message(result,api))
        if service=='ocr' and api!='vat_invoice':
            if not isinstance(result.get('words_result'),list):
                raise Unavailable(_baidu_error_message(result,api))
            return result['words_result']
        if service=='verify':
            merged={}
            if isinstance(result.get('words_result'),dict):
                merged.update(result['words_result'])
            for k,v in result.items():
                if k!='words_result':
                    merged[k]=v
            if 'VerifyResult' in merged:
                return merged
            raise Unavailable(_baidu_error_message(result,api))
        if isinstance(result.get('words_result'),dict):
            return result['words_result']
        raise Unavailable(_baidu_error_message(result,api))
    except Unavailable:
        raise
    except Exception:
        raise Unavailable('接口暂时不可用，稍后重试') from None


def words_to_text(words_result):
    items=[row for row in (words_result or []) if isinstance(row,dict) and row.get('words')]
    if not items:
        return ''
    if all(isinstance(row.get('location'),dict) for row in items):
        ordered=sorted(items,key=lambda r:(int(r['location'].get('top',0)),int(r['location'].get('left',0))))
        lines=[]
        for row in ordered:
            loc=row['location']
            top=int(loc.get('top',0))
            height=max(10,int(loc.get('height',20)))
            left=int(loc.get('left',0))
            text=str(row['words']).strip()
            if not text:
                continue
            if lines and abs(top-lines[-1]['top'])<=max(12,min(height,lines[-1]['height'])*0.6):
                lines[-1]['parts'].append((left,text))
            else:
                lines.append({'top':top,'height':height,'parts':[(left,text)]})
        return '\n'.join(' '.join(t for _,t in sorted(line['parts'],key=lambda p:p[0])) for line in lines)
    return '\n'.join(str(row['words']).strip() for row in items if str(row['words']).strip())


def normalize(s):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(s))).replace('−','-').replace('￥','¥')


def first(pattern,s):
    match=re.search(pattern,s)
    return match[1] if match else ''


def parse(text):
    lines=[normalize(x) for x in text.splitlines()]
    raw='\n'.join(lines)
    nums=re.findall(r'(?<!\d)\d{20}(?!\d)',raw)
    num=first(r'发票号码[:：]?(\d{20}|\d{8})(?!\d)',raw) or (nums[0] if nums else '')
    date=first(r'开票日期[:：]?(20\d\d[年./-]\d{1,2}[月./-]\d{1,2})',raw) or first(r'(20\d\d[年./-]\d{1,2}[月./-]\d{1,2})',raw)
    if date:
        y,m,d=re.split(r'\D',date)
        date=f'{y}{int(m):02}{int(d):02}'
    ids=re.findall(r'(?<![A-Z0-9])([0-9A-Z]{18})(?![A-Z0-9])',raw)
    names=[]
    for line in lines:
        if '公司' in line or '名称' in line or '事务所' in line:
            names.extend(re.findall(r'(?:名称|.称|购方|销方)[:：]([^|丨\n:]+?)(?=销[售|丨]|名称|统一社会|[|丨]|$)',line))
    names=[x.rstrip('销|丨') for x in names if len(x)>2 and '单价' not in x]
    total=first(r'(?:小写\)?|价税合计)[^\d-]{0,6}'+CURRENCY, raw)
    net=tax=''
    for line in lines:
        if ('合' in line or '¥' in line) and '大写' not in line:
            values=re.findall(CURRENCY,line.replace(',',''))
            if len(values)==2:
                net,tax=values
    number_type=('elec_invoice_special' if '专用发票' in raw else 'elec_invoice_normal') if len(num)==20 else (
        'special' if '专用发票' in raw else 'elec_normal' if '电子' in raw else 'normal')
    out=dict(number=num,date=date,total=total,net=net,tax=tax,
             code=first(r'发票代码:?(\d{10,12})',raw), check=first(r'校验码:?\d*(\d{6})',raw),
             buyer=names[0] if names else '',seller=names[1] if len(names)>1 else '',
             buyer_tax=ids[0] if ids else '',seller_tax=ids[1] if len(ids)>1 else '',type=number_type)
    kind='invoice' if num or '发票' in raw else 'attachment' if re.search('审批单|行程单|报销单',raw) else 'unknown'
    if len(set(nums))>1 or raw.count('发票号码')>1:
        kind='split'
    return out,kind


def proc(args,timeout=35):
    try:
        r=subprocess.run(args,capture_output=True,timeout=timeout,check=True,env={
            k:v for k,v in os.environ.items() if not k.startswith(('XYCABIN_','AUDITCABIN_'))})
        return r.stdout.decode('utf8','replace')
    except (OSError,subprocess.SubprocessError):
        return ''


def page_count(path):
    if path.suffix=='.pdf':
        info=proc(['pdfinfo',str(path)])
        n=int(first(r'Pages:\s+(\d+)',info) or 0)
        require(0<n<=150 and not re.search(r'Encrypted:\s+yes',info),'PDF 无法读取、已加密或超过150页，请拆分或检查 Poppler')
        return n
    if path.suffix=='.ofd':
        from zipfile import ZipFile
        with ZipFile(path) as z:
            n=sum(bool(re.search(r'/Pages/Page_\d+/Content.xml$',i,re.I)) for i in z.namelist())
        require(0<n<=150,'请检查 OFD 文件或转换为 PDF')
        return n
    from PIL import Image
    with Image.open(path) as img:
        require(img.width*img.height<=30000000 and img.format in ('PNG','JPEG','BMP'),'图片无效或尺寸过大')
        img.verify()
    return 1


def _pdf_info(path,page):
    worker=Path(__file__).with_name('invoice_pdf.py')
    raw=proc([sys.executable,'-B',str(worker),'text',str(path),str(page)])
    try:
        info=json.loads(raw)
    except ValueError:
        info=None
    require(isinstance(info,dict) and isinstance(info.get('regions'),list) and isinstance(info.get('text'),str),
            'PDF 票面完整性检查失败，请检查服务器 PDFium 组件或重新导出 PDF')
    return info


def _visible(image,regions):
    from PIL import Image
    try:
        with Image.open(image) as img:
            w,h=img.size
            if img.format!='PNG' or w*h>12000000 or min(w,h)<8:
                return False
            red=img.convert('RGB').getchannel('R')
            if red.getextrema()[0]>=245:
                return False
            for region in regions:
                hits=0
                for x,y,r,b in region:
                    area=(max(0,int(x*w)),max(0,int(y*h)),min(w,int(r*w)+1),min(h,int(b*h)+1))
                    if area[2]<=area[0] or area[3]<=area[1]:
                        continue
                    tile=red.crop(area)
                    if sum(tile.histogram()[:150])>=max(2,tile.width*tile.height*.012):
                        hits+=1
                if hits < len(region)*.60:
                    return False
            return True
    except (OSError,ValueError,Image.DecompressionBombError):
        return False


def render(path,page,tmp,*,info=None):
    if path.suffix.lower()!='.pdf':
        return path
    image=Path(tmp)/f'page-{page}.png'
    # tmp is private to this document. Only publish a file after validation.
    if image.is_file():
        return image
    if info is None:
        info=_pdf_info(path,page)
    prefix=image.with_name(f'candidate-{page}')
    candidate=prefix.with_suffix('.png')
    worker=Path(__file__).with_name('invoice_pdf.py')
    for command in (
        ['pdftoppm','-f',str(page),'-l',str(page),'-singlefile','-scale-to','2400','-png',str(path),str(prefix)],
        [sys.executable,'-B',str(worker),'render',str(path),str(page),str(candidate)],
    ):
        candidate.unlink(missing_ok=True)
        proc(command)
        if _visible(candidate,info['regions']):
            candidate.replace(image)
            return image
    raise ValidationError('PDF 票面空白或关键字段缺失，两种渲染方式均未通过检查。请检查中文字体和 CMap，或上传完整票面图片')


def _merge_native(primary,secondary):
    # Never assemble fields across conflicting documents.
    if any(primary.get(k) and secondary.get(k) and primary[k]!=secondary[k] for k in ('number','date','total')):
        return primary
    return {**secondary,**{k:v for k,v in primary.items() if v}}


def local(path,page,tmp):
    if path.suffix=='.ofd':
        return {},'unknown'
    fields={}
    native_kind='unknown'
    if path.suffix.lower()=='.pdf':
        text=proc(['pdftotext','-layout','-f',str(page),'-l',str(page),str(path),'-'])
        info=_pdf_info(path,page)
        fields,native_kind=parse(text)
        extra,status=parse(info['text'])
        if 'split' in (native_kind,status):
            return {},'split'
        if status=='invoice' and (native_kind!='invoice' or complete(extra) or not fields.get('number')):
            fields,extra=extra,fields
            native_kind='invoice'
        if native_kind=='invoice':
            fields=_merge_native(fields,extra)
            if '专用发票' in normalize(text+info['text']):
                fields['type']='elec_invoice_special' if len(fields.get('number',''))==20 else 'special'
        image=render(path,page,tmp,info=info)
        if complete(fields):
            return fields,native_kind
    else:
        image=path
    def read(lang):
        return proc(['tesseract',str(image),'stdout','-l',lang,'--psm','6'])
    data,kind=parse(read('chi_sim'))
    more,status=parse(read('chi_sim+eng'))
    for k,v in more.items():
        if k.endswith('_tax') and v:
            # Unified social credit codes use neither the letter O nor I.
            data[k]=v.replace('O','0').replace('I','1')
        elif not data.get(k) and v:
            data[k]=v
    if kind=='unknown':
        kind=status
    if status=='split':
        kind=status
    if kind!='split' and native_kind=='invoice':
        data=_merge_native(fields,data)
        kind='invoice'
    elif kind=='unknown' and native_kind=='attachment':
        kind='attachment'
    return data,kind


def _clean_money(raw_val):
    try:
        dec=Decimal(str(raw_val).replace(',','').strip())
        if dec.is_finite() and dec>=0 and dec<Decimal('1000000000000'):
            return f'{dec:.2f}'
    except Exception:
        pass
    return ''


def parse_attachment(text, keywords=None):
    raw_lines=[unicodedata.normalize('NFKC',x).replace('−','-').replace('￥','¥').strip() for x in str(text or '').splitlines()]
    lines=[x for x in raw_lines if x]
    joined='\n'.join(lines)
    compact='\n'.join(re.sub(r'\s+','',x) for x in lines)

    # 1. Amounts: prioritize explicit summary totals (e.g., 滴滴出行行程报销单 "合计 154.70元" / "共X笔...154.70元")
    priority_amounts=[]
    for pat in (
        r'(?:合计|总计|价税合计|实付(?:金额)?|支付(?:总)?金额|应付(?:金额)?|报销(?:总)?金额|金额合计|费用合计|小写\s*\)?)[^\d\n-]{0,14}(?:¥|RMB|CNY)?\s*([\d,]{1,12}\.\d{2})\s*元?',
        r'共\s*\d+\s*笔[^\n]{0,24}?([\d,]{1,12}\.\d{2})\s*元',
    ):
        for m in re.finditer(pat, joined, re.I):
            val=_clean_money(m.group(1))
            if val and val not in priority_amounts:
                priority_amounts.append(val)
    tagged_amounts=[]
    for m in re.finditer(r'(?:(?:¥|RMB|CNY)\s*([\d,]{1,12}\.\d{2})|([\d,]{1,12}\.\d{2})\s*元)', joined, re.I):
        val=_clean_money(m.group(1) or m.group(2))
        if val and val not in tagged_amounts:
            tagged_amounts.append(val)
    other_amounts=[]
    for m in re.finditer(r'(?<!\d)([\d,]{1,12}\.\d{2})(?!\d)', joined):
        val=_clean_money(m.group(1))
        if val and val not in other_amounts:
            other_amounts.append(val)
    if priority_amounts:
        primary_amount=priority_amounts[-1]
    elif tagged_amounts:
        primary_amount=max(tagged_amounts, key=lambda x: Decimal(x))
    elif other_amounts:
        primary_amount=max(other_amounts, key=lambda x: Decimal(x))
    else:
        primary_amount=''
    all_amounts=[]
    for bucket in ([primary_amount] if primary_amount else [], priority_amounts, tagged_amounts, other_amounts):
        for v in bucket:
            if v and v not in all_amounts:
                all_amounts.append(v)

    # 2. Dates (prefer labeled dates like 申请日期 / 开票日期 / 行程日期)
    dates=[]
    for m in re.finditer(r'(20\d\d)[年./-](\d{1,2})[月./-](\d{1,2})', joined):
        d_str=f'{m.group(1)}{int(m.group(2)):02}{int(m.group(3)):02}'
        if d_str not in dates:
            dates.append(d_str)
    labeled_date=first(r'(?:申请日期|开票日期|报销日期|交易日期|行程起止日期|日期)[:：\s]{0,4}(20\d\d[年./-]\d{1,2}[月./-]\d{1,2})', joined)
    if labeled_date:
        parts=re.split(r'\D', labeled_date)
        primary_date=f'{parts[0]}{int(parts[1]):02}{int(parts[2]):02}'
    else:
        primary_date=dates[0] if dates else ''

    # 3. Invoice number & Tax IDs
    nums=re.findall(r'(?<!\d)\d{20}(?!\d)', compact)
    number=first(r'发票号码[:：]?(\d{20}|\d{8})(?!\d)', compact) or (nums[0] if nums else '')
    tax_ids=[]
    for tid in re.findall(r'(?<![A-Z0-9])([0-9A-Z]{18})(?![A-Z0-9])', compact):
        if any(c.isdigit() for c in tid) and tid not in tax_ids:
            tax_ids.append(tid)

    # 4. Seller / Buyer hints (supporting travel itineraries like 滴滴出行, 高德打车, 携程, 铁路 etc.)
    seller=first(r'(?:销售方(?:名称)?|商户(?:名称)?|服务商|开票方)[:：\s]{0,3}([^\n\r|丨]{2,40})', joined).strip()
    buyer=first(r'(?:购买方(?:名称)?|抬头|公司名称|单位名称)[:：\s]{0,3}([^\n\r|丨]{2,40})', joined).strip()
    if not seller:
        for brand in ('滴滴出行','滴滴','高德打车','高德','携程','去哪儿','美团','曹操出行','T3出行','中国铁路','12306','顺丰','京东'):
            if brand in joined:
                seller=brand
                break
    if not seller:
        for line in lines:
            m=re.search(r'([\u4e00-\u9fa5A-Za-z0-9()（）]{2,36}(?:有限公司|分公司|事务所|集团|中心))', line)
            if m and m.group(1)!=buyer:
                seller=m.group(1)
                break

    # 5. Custom keywords extraction
    custom={}
    for raw_kw in (keywords or []):
        kw=str(raw_kw or '').strip()[:30]
        if not kw:
            continue
        val=''
        pat=re.compile(re.escape(kw)+r'[\s:：为是]{0,4}([^\n\r]{1,64})')
        for line in lines:
            m=pat.search(line)
            if m:
                val=m.group(1).strip(' :：;；,，')
                break
        custom[kw]=val

    return {
        'amount':primary_amount,
        'amounts':all_amounts[:10],
        'date':primary_date,
        'dates':dates[:8],
        'number':number,
        'seller':seller[:60],
        'buyer':buyer[:60],
        'tax_id':tax_ids[0] if tax_ids else '',
        'tax_ids':tax_ids[:4],
        'custom':custom,
    }


def _run_tesseract(image, psm='6'):
    """Run Tesseract for attachment OCR with explicit failure status (unlike silent proc).

    Returns (text, status) where status is 'ok', 'error' (non-zero exit or timeout)
    or 'missing' (Tesseract binary not found).
    """
    env={k:v for k,v in os.environ.items() if not k.startswith(('XYCABIN_','AUDITCABIN_'))}
    try:
        r=subprocess.run(
            ['tesseract',str(image),'stdout','-l','chi_sim+eng','--psm',str(psm)],
            capture_output=True,timeout=35,check=False,env=env,
        )
    except FileNotFoundError:
        return '', 'missing'
    except (OSError,subprocess.SubprocessError):
        return '', 'error'
    text=r.stdout.decode('utf8','replace') if r.stdout else ''
    return text, 'ok' if r.returncode==0 else 'error'


def _merge_missing_fields(target, extra):
    for k in ('amount','date','number','seller','buyer','tax_id'):
        if not target.get(k) and extra.get(k):
            target[k]=extra[k]
    for list_k in ('amounts','dates','tax_ids'):
        for v in extra.get(list_k,[]):
            if v not in target[list_k]:
                target[list_k].append(v)
    for kw,val in (extra.get('custom') or {}).items():
        if not target['custom'].get(kw) and val:
            target['custom'][kw]=val


def scan_attachment(path, folder, opts, *, match_fields=None, keywords=None):
    fields_order=[]
    for k in (match_fields or ['amount']):
        if k in ATTACHMENT_FIELDS and k not in fields_order:
            fields_order.append(k)
    req_fields=set(fields_order or ['amount'])
    chunks=[]
    message=''
    cloud_used=False
    ocr_images=[]
    tess_missing=False
    tess_error=False
    with tempfile.TemporaryDirectory() as tmp:
        if path.suffix.lower()=='.pdf':
            info=proc(['pdfinfo',str(path)])
            pages=min(max(int(first(r'Pages:\s+(\d+)',info) or 1),1),3)
            for pg in range(1,pages+1):
                txt=proc(['pdftotext','-layout','-f',str(pg),'-l',str(pg),str(path),'-'])
                if not txt.strip():
                    txt=_pdf_info(path,pg)['text']
                if txt.strip():
                    chunks.append(txt)
            if not ''.join(chunks).strip():
                for pg in range(1,pages+1):
                    img=render(path,pg,tmp)
                    ocr_images.append(img)
                    txt,st=_run_tesseract(img,psm='6')
                    tess_missing=tess_missing or st=='missing'
                    tess_error=tess_error or st=='error'
                    chunks.append(txt)
        else:
            ocr_images=[path]
            txt,st=_run_tesseract(path,psm='6')
            tess_missing=tess_missing or st=='missing'
            tess_error=tess_error or st=='error'
            chunks.append(txt)
        raw_text='\n'.join(chunks)
        extracted=parse_attachment(raw_text, keywords=keywords)
        missing_primary=any(not extracted.get(k) for k in req_fields if k in ATTACHMENT_FIELDS)
        missing_kw=any(not extracted['custom'].get(k) for k in (keywords or []) if str(k or '').strip())

        # Multi-layout local rescan (--psm 11 sparse text) before spending cloud OCR quota.
        # Big centered amounts on payment screenshots (e.g. -840.00) are often dropped by --psm 6.
        if ocr_images and (missing_primary or missing_kw or not raw_text.strip()):
            extra_chunks=[]
            for img in ocr_images:
                txt,st=_run_tesseract(img,psm='11')
                tess_missing=tess_missing or st=='missing'
                tess_error=tess_error or st=='error'
                if txt.strip():
                    extra_chunks.append(txt)
            if extra_chunks:
                extra_text='\n'.join(extra_chunks)
                raw_text=(raw_text+'\n'+extra_text).strip()
                _merge_missing_fields(extracted, parse_attachment(extra_text, keywords=keywords))
            missing_primary=any(not extracted.get(k) for k in req_fields if k in ATTACHMENT_FIELDS)
            missing_kw=any(not extracted['custom'].get(k) for k in (keywords or []) if str(k or '').strip())

        cloud_error=''
        if opts.get('cloud') and option(folder).get('cloud') and (missing_primary or missing_kw or not raw_text.strip()):
            try:
                engine=active_ocr_engine()
                api_name=engine if engine!='vat_invoice' else 'general_basic'
                img=render(path,1,tmp) if path.suffix.lower()=='.pdf' else path
                body={'image':base64.b64encode(img.read_bytes()).decode()}
                if len(urllib.parse.urlencode(body))>8*1024*1024:
                    raise Unavailable('附件页面超出云端识别限制')
                words=call(folder,'ocr',body,api_name=api_name)
                cloud_text=words_to_text(words)
                if cloud_text:
                    cloud_used=True
                    raw_text=(raw_text+'\n'+cloud_text).strip()
                    cloud_parsed=parse_attachment(cloud_text, keywords=keywords)
                    _merge_missing_fields(extracted, cloud_parsed)
            except Unavailable as exc:
                cloud_error=str(exc)

        missing_fields=[ATTACHMENT_SHORT_LABELS[k] for k in fields_order if k in ATTACHMENT_SHORT_LABELS and not str(extracted.get(k) or '').strip()]
        missing_kws=[]
        for kw in (keywords or []):
            clean=str(kw or '').strip()
            if clean and clean not in missing_kws and not str(extracted['custom'].get(clean) or '').strip():
                missing_kws.append(clean)
        if cloud_error:
            message=cloud_error
        elif missing_fields or missing_kws:
            parts=[*missing_fields, *(f'关键词「{k}」' for k in missing_kws)]
            target_desc='、'.join(parts)
            if not raw_text.strip() and (tess_missing or tess_error):
                if tess_missing:
                    message=f'本地离线识别组件（Tesseract）未安装或不可用，未识别到{target_desc}'
                else:
                    message=f'本地离线文字识别异常或超时，未识别到{target_desc}'
            else:
                message=f'未识别到{target_desc}'
            message+=('，可在右侧手动填写后点击「按当前值重新匹配」' if missing_fields else '，可在下方关键词栏手动补充')
    return {
        'extracted':extracted,
        'text_preview':raw_text.strip()[:600],
        'cloud_used':cloud_used,
        'message':message,
    }


def complete(data):
    return all(data.get(k) for k in ('total','buyer','seller','buyer_tax','seller_tax','date','number'))


def scan(doc,page):
    path=original(doc)
    with tempfile.TemporaryDirectory() as tmp:
        data,kind=local(path,page,tmp)
        if path.suffix=='.pdf' and doc.options['verify'] and kind=='invoice' and complete(data):
            # Verify the rendered page too, since a PDF can contain an invisible text layer.
            optical,visual=local(render(path,page,tmp),page,tmp)
            if visual=='split':
                kind='split'
            elif visual!='invoice' or any(optical.get(k)!=data.get(k) for k in ('number','date','total')):
                kind='unknown'
        message=''
        if doc.options['cloud'] and option(doc.folder)['cloud'] and kind not in ('split','attachment') and not complete(data):
            try:
                engine=active_ocr_engine()
                image=render(path,page,tmp)
                if image.suffix=='.ofd':
                    if engine!='vat_invoice':
                        raise Unavailable('OFD 格式仅支持「增值税发票识别」接口，请在调用API中切换接口或转为 PDF')
                    body={'ofd_file':base64.b64encode(image.read_bytes()).decode(),'ofd_file_num':page}
                else:
                    body={'image':base64.b64encode(image.read_bytes()).decode()}
                if len(urllib.parse.urlencode(body))>8*1024*1024:
                    raise Unavailable('单页超出云端识别限制')
                info=call(doc.folder,'ocr',body,api_name=engine)
                if engine=='vat_invoice':
                    for key,field in dict(number='InvoiceNum',code='InvoiceCode',date='InvoiceDate',
                            total='AmountInFiguers',buyer='PurchaserName',buyer_tax='PurchaserRegisterNum',
                            seller='SellerName',seller_tax='SellerRegisterNum',net='TotalAmount',tax='TotalTax',
                            check='CheckCode').items():
                        val=normalize(info.get(field,'')).replace('¥','')
                        if val:
                            data[key]=re.sub(r'\D','',val) if key=='date' else val[-6:] if key=='check' else val
                    if data.get('number'):
                        kind='invoice'
                        data['type']=('elec_invoice_' if len(data['number'])==20 else '')+(
                            'special' if '专用' in str(info.get('InvoiceType','')) else 'normal')
                else:
                    cloud_data,cloud_kind=parse(words_to_text(info))
                    for k,v in cloud_data.items():
                        if v and (not data.get(k) or k in ('number','date','total','buyer','seller','buyer_tax','seller_tax')):
                            data[k]=v
                    if cloud_kind=='split':
                        kind='split'
                    elif cloud_kind=='invoice' or data.get('number'):
                        kind='invoice'
                    elif kind=='unknown':
                        kind=cloud_kind
            except Unavailable as exc:
                message=str(exc)
        return dict(data=data,kind=kind,message=message)


def verify(folder,fields):
    t=fields['type']
    inv_date=re.sub(r'\D','',str(fields.get('date','')))
    inv_total=normalize(fields.get('total','')).replace(',','').replace('¥','')
    body=dict(
        invoice_type={'normal':'normal_invoice','special':'special_vat_invoice','elec_normal':'elec_normal_invoice'}.get(t,t),
        invoice_num=str(fields.get('number','')).strip(),
        invoice_date=inv_date,
        invoice_code='',
        check_code='',
    )
    if t.startswith('elec_invoice_'):
        body['total_amount']=inv_total
    else:
        body['invoice_code']=str(fields.get('code','')).strip()
        if t=='special':
            body['total_amount']=normalize(fields.get('net','')).replace(',','').replace('¥','')
        else:
            body['check_code']=str(fields.get('check','')).strip()[-6:]
    result=call(folder,'verify',body)
    code=str(result.get('VerifyResult','')).strip()
    sign=str(result.get('InvalidSign','') or '').strip().upper()
    verify_msg=str(result.get('VerifyMessage','') or '').strip()[:120]
    if code in ('0002','1020','1021','9999','1005',''):
        detail_msg=verify_msg or '请检查接口权限、发票要素或服务状态'
        raise Unavailable(f'百度查验未完成（{code or "无返回码"}）：{detail_msg}')
    state={'0006':'mismatch','0009':'missing'}.get(code,'review')
    if code=='0001':
        state={'N':'ok','':'ok','0':'ok','Y':'void','QH':'void','H':'void','BH':'partial'}.get(sign,'review')
        if state=='ok':
            date=re.sub(r'\D','',str(result.get('InvoiceDate') or ''))
            if date and date!=inv_date:
                state='mismatch'
            gross=result.get('AmountInFiguers') or result.get('AmountInFigures') or result.get('AmountWithTax')
            if gross:
                try:
                    if Decimal(normalize(gross).replace(',','').replace('¥',''))!=Decimal(inv_total):
                        state='mismatch'
                except ArithmeticError:
                    state='review'
        for k,key in (('buyer_tax','PurchaserRegisterNum'),('seller_tax','SellerRegisterNum'),('number','InvoiceNum')):
            if state=='ok' and fields.get(k) and result.get(key) and normalize(fields[k])!=normalize(result[key]):
                state='mismatch'
    return state,dict(code=code,sign=sign,message=verify_msg)
