"""Build a versioned offline page, online chunks and a cumulative update in one stage.

The baseline directory is an immutable pre-change copy of src. The input website
may be an isolated checkout with pinned configuration. Never silently upgrade a
sibling add-in or replace the actual production template during a site release.
"""
import argparse
import difflib
import gzip
import hashlib
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile

import online_assets
import site_core

TOOLS = Path(__file__).resolve().parent
SRC = TOOLS.parent
ROOT = SRC.parents[1]
BUILD = ROOT/'AD-Temporary Space/build'
DEPLOY = TOOLS/'deploy'
BASES = {
    'perf-r23': '4b86c2cbb38d0cb4d7c7c0b8fdbb11b944ae4b1bb80f5ecf51de6bb863ef80c7',
    'invoice-r24': '4aa62b78944a0beb8410be6720092de538c7dfad26cb038102de9c8b51766ef0',
}
SERVER = ('run_server.py', 'xyserver/views.py', 'xyserver/invoice_jobs.py',
          'xyserver/recycle.py', 'xyserver/middleware.py')
MODULES = ('invoice_columns.py','site_bundles.py','site_lazy.js',
           'runtime_workers.py','site_delivery.py','file_offload.py')


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read(path):
    return path.read_text(encoding='utf-8')


def put(path, value):
    path.write_text(value, encoding='utf-8', newline='\n')


def sha(data):
    return hashlib.sha256(data).hexdigest()


def packed(value):
    return json.dumps(value, sort_keys=True, ensure_ascii=False, indent=2)+'\n'


def historical(key):
    package = BUILD/'server-update'/('auditcabin-site-update-20261226-'+key+'.tar.gz')
    require(sha(package.read_bytes()) == BASES[key], 'Unexpected baseline: '+key)
    with tarfile.open(package) as tar:
        return {entry.name:tar.extractfile(entry).read() for entry in tar if entry.isfile()}


def fragments(before, after, name):
    a, b = before.splitlines(True), after.splitlines(True)
    changes = []
    for group in difflib.SequenceMatcher(None, a, b, autojunk=False).get_grouped_opcodes(2):
        old = ''.join(a[group[0][1]:group[-1][2]])
        new = ''.join(b[group[0][3]:group[-1][4]])
        # The deployed revision label predates the desktop preview.
        if 'X-AuditCabin-Architecture' in new:
            old = old.split("20261220-skies'\n")[1]
            new = new.split("20261220-skies'\n")[1]
        # A server may use a different preview directory in the following function.
        # Match the entire removed media handler and the next signature, not its body.
        if name=='xyserver/views.py' and 'def media_response(' in old:
            boundary = 'def local_attachment(filename):\n'
            if boundary in old and boundary in new:
                old_head, _, old_tail = old.partition(boundary)
                new_head, _, new_tail = new.partition(boundary)
                if old_tail == new_tail:
                    old, new = old_head+boundary, new_head+boundary
        require(old and new and before.count(old)==1 and after.count(new)==1, name+' ambiguous fragment '+old[:60])
        changes.append([old,new])
    result = before
    for old,new in changes:
        result = result.replace(old,new)
    require(changes and result==after,'Cannot replay '+name)
    return changes


def page_outputs(stage, site):
    target = stage/'offline.snapshot.html'
    reference = read(site/'AA-Program/XyCabin.html')
    for file in SRC.glob('site_*'):
        if file.is_file():
            require((site/'AC-Original Code/src'/file.name).read_bytes()==file.read_bytes(), file.name+' stale input')
    site_core.build(site,target)
    generated = read(target)
    require(site_core.embedded_snapshot(reference)==generated, 'Refresh the approved offline snapshot first')
    target.write_bytes(reference.encode())
    site_core.validate_snapshot(target)
    subprocess.run([sys.executable,'-B',str(site/'AC-Original Code/src/tools/site_probe.py'),
                    '--html',str(target)],cwd=site,check=True)
    manifest = online_assets.build(generated, stage/'online')
    online_assets.preview_shell(generated, manifest)
    for item in manifest.values():
        file = stage/'online'/item['file']
        if file.suffix=='.js':
            subprocess.run(['node','--check'],input=file.read_bytes(),check=True)
    return {'offline':sha(target.read_bytes()),'assets':manifest}


def archive(path, folder):
    members = sorted(folder.iterdir())
    put(folder/'SHA256SUMS',''.join(sha(p.read_bytes())+'  '+p.name+'\n' for p in members))
    with path.open('xb') as stream, gzip.GzipFile(filename='',fileobj=stream,mode='wb',mtime=0) as gz, \
            tarfile.open(mode='w',fileobj=gz) as tar:
        for p in members+[folder/'SHA256SUMS']:
            entry = tarfile.TarInfo(p.name)
            entry.size = p.stat().st_size
            entry.mode = 0o700 if p.suffix=='.sh' else 0o600
            with p.open('rb') as f:
                tar.addfile(entry,f)


def server_update(stage, baseline, version, metadata):
    folder = stage/'package'
    folder.mkdir()
    first, second = historical('perf-r23'), historical('invoice-r24')
    patches = dict(bundles=json.loads(first['patch.json']),invoices=json.loads(second['patch.json']),
                   server={key:fragments(read(baseline/key),read(SRC/key),key) for key in SERVER})
    for key, parts in patches['invoices'].items():
        body = read(baseline/key)
        if key=='site_learning.js':
            require(body==read(SRC/key)+'\n'+read(SRC/'site_invoices.js'),'split script differs')
        else:
            require(body==read(SRC/key),'invoice baseline changed: '+key)
        for _, after in parts:
            require(body.count(after)==1,'unknown invoice version: '+key)
    require(second['invoice_columns.py']==(SRC/'xyserver/invoice_columns.py').read_bytes(),'invoice backend changed')
    modules = ['xyserver/'+k for k in MODULES]
    previous = {k:sha(first[Path(k).name].replace(b'\r\n',b'\n')) for k in modules if Path(k).name in first}
    info = dict(name=version, bases=BASES, modules=modules, predecessors=previous,
                template=metadata, schema=1)
    put(folder/'release.json',packed(info))
    put(folder/'patch.json',packed(patches))
    for key in modules:
        shutil.copyfile(SRC/key,folder/Path(key).name)
    for name in ('apply-update.sh','probe.py','update.py'):
        put(folder/name,read(DEPLOY/name))
    for file in folder.glob('*.py'):
        compile(read(file),file.name,'exec')
    package = stage/('auditcabin-site-update-'+version+'.tar.gz')
    archive(package,folder)
    digest = sha(package.read_bytes())
    put(stage/(package.name+'.sha256'),digest+'  '+package.name+'\n')
    summary = package.name+'\n'+str(package.stat().st_size)+' 字节\nSHA-256 '+digest+'\n'
    template = read(DEPLOY/'command.sh.in').replace('__PACKAGE__',package.name).replace('__SHA256__',digest)
    doc = summary+read(DEPLOY/'operator.txt').replace('__RELEASE__',version)
    for key, title in [('check-apply-verify','正常更新'),('check','只读预检'),('verify','独立验证'),('rollback','仅需恢复时回滚')]:
        steps = '\n'.join('sh "$stage/apply-update.sh" '+act+' "$@"' for act in key.split('-'))
        script = template.replace('__STEPS__',steps)
        put(stage/(key+'.sh'),script)
        doc += '\n'+title+'\n\n'+script
    put(stage/('服务器更新与回滚指令-'+version+'.txt'),doc)
    put(stage/('文件清单-'+version+'.txt'),summary+packed(info)+'\n'+
        '\n'.join(dict.fromkeys([*patches['bundles'],*patches['invoices'],*SERVER,*modules,'AA-Program/XyCabin.html']))+
        '\n\n'+read(folder/'SHA256SUMS'))
    print(summary)


def catalog(path):
    return {f.relative_to(path).as_posix():sha(f.read_bytes()) for f in sorted(path.rglob('*'))
            if f.is_file() and f!=path/'manifest.json'}


def site_delta(before,after,label):
    """Find unambiguous context for both apply and reverse verification."""
    if before==after:
        return []
    old,new=before.splitlines(True),after.splitlines(True)
    diff=difflib.SequenceMatcher(None,old,new,autojunk=len(old)>9000)
    for padding in (1,2,3,5,8,16):
        result=[]
        test=before
        for block in diff.get_grouped_opcodes(padding):
            a=''.join(old[block[0][1]:block[-1][2]])
            b=''.join(new[block[0][3]:block[-1][4]])
            if not (a and b and before.count(a)==test.count(a)==after.count(b)==1 and
                    before.count(b)==test.count(b)==a.count(b) and after.count(a)==b.count(a)):
                break
            test=test.replace(a,b)
            result.append([a,b])
        else:
            if test==after:
                return result
    raise ValueError('Ambiguous fragment, inspect baseline: '+label)


def page_sections(page):
    start=page.index('<script id="site-data"')
    end=page.index('</script>',page.index('<script id="installer-assets"',start))+len('</script>')
    return {'head':page[:start],'scripts':page[end:]},page[start:end]


def website_patch(stage,baseline,version,metadata,old_page,parent_html,files):
    from deploy.ssh_receiver import SITE_VERSION,SITE_TRUSTED,validate
    require(re.fullmatch(SITE_VERSION,version),'Expected YYYYMMDD-site-<revision>')
    require(re.fullmatch('[0-9a-f]{64}',parent_html or ''),'Expected last production HTML SHA-256')
    require(old_page and files,'Supply --base-page and --files')
    source_delta={}
    for key in sorted(set(files)):
        require(re.fullmatch(r'site_template\.html|site_[a-z_]+\.(?:js|css)|xyserver/[a-z_]+\.py',key),'Unsupported file: '+key)
        data=site_delta(read(baseline/key),read(SRC/key),key)
        require(data,'Unchanged file: '+key)
        source_delta[key]=data
    old,protected=page_sections(read(old_page))
    new,current=page_sections(read(stage/'offline.snapshot.html'))
    require(protected==current,'Protected configuration or installer data changed')
    page_delta={k:site_delta(old[k],new[k],k) for k in old if old[k]!=new[k]}
    require(not page_delta or any(not f.endswith('.py') for f in files),'Unlisted frontend changes')
    for file in baseline.glob('site_*'):
        if file.suffix in ('.css','.js','.html') and (SRC/file.name).is_file():
            require(file.name in source_delta or read(file)==read(SRC/file.name),'Unlisted file: '+file.name)
    info=dict(name=version,schema=2,parent_html=parent_html)
    folder=stage/'package'
    folder.mkdir()
    put(folder/'release.json',packed(info))
    put(folder/'patch.json',json.dumps(dict(sources=source_delta,page=page_delta),ensure_ascii=False,separators=(',',':')))
    for name,checksum in SITE_TRUSTED.items():
        code=read(DEPLOY/('site_update.py' if name=='update.py' else name))
        require(sha(code.encode())==checksum,'Unapproved site engine: '+name)
        put(folder/name,code)
    package=stage/('auditcabin-site-update-'+version+'.tar.gz')
    archive(package,folder)
    digest=sha(package.read_bytes())
    validate(package.read_bytes(),version,digest)
    # Run the exact pinned validator and plan against the local source snapshot.
    # The production hash is independently checked again on the server.
    import runpy
    module=runpy.run_path(str(folder/'update.py'))
    with tempfile.TemporaryDirectory(dir=stage) as scratch:
        root=Path(scratch).resolve()
        (root/'AA-Program').mkdir()
        page=root/'AA-Program/XyCabin.html'
        put(page,read(old_page))
        for k in source_delta:
            (root/'src'/k).parent.mkdir(parents=True,exist_ok=True)
            put(root/'src'/k,read(baseline/k))
        module['RELEASE']['parent_html']=sha(page.read_bytes())
        state,paths,_,target=module['plan'](root/'src',root)
        require(state=='before' and target['page']==read(stage/'offline.snapshot.html').encode(),'Snapshot mismatch')
        for k,file in paths.items():
            if k!='page':
                require(target[k]==read(SRC/k).encode(),'Wrong resulting source: '+k)
            file.write_bytes(target[k])
        require(module['plan'](root/'src',root)[0]=='after','Not idempotent')
    put(stage/(package.name+'.sha256'),digest+'  '+package.name+'\n')
    summary=package.name+'\n'+str(package.stat().st_size)+' 字节\nSHA-256 '+digest+'\n'
    template=read(DEPLOY/'command.sh.in').replace('__PACKAGE__',package.name).replace('__SHA256__',digest)
    doc=summary+'受限 SSH 网站更新，核对原页面摘要 '+parent_html+'。不迁移数据库。服务短暂重启。备份 /var/backups/auditcabin-'+version+'\n'
    for key,title in [('check-apply-verify','正常更新'),('check','只读预检'),('verify','独立验证'),('rollback','仅需恢复时回滚')]:
        steps='\n'.join('sh "$stage/apply-update.sh" '+act+' "$@"' for act in key.split('-'))
        script=template.replace('__STEPS__',steps)
        put(stage/(key+'.sh'),script)
        doc+='\n'+title+'\n\n'+script
    put(stage/('服务器更新与回滚指令-'+version+'.txt'),doc)
    put(stage/('文件清单-'+version+'.txt'),summary+packed(info)+packed(metadata)+'\n'.join(source_delta)+'\nAA-Program/XyCabin.html\n'+read(folder/'SHA256SUMS'))
    print(summary)


def release(version, baseline, site, old_page=None, parent_html=None, files=None):
    require(re.fullmatch(r'[0-9]{8}-[a-z0-9-]+',version),'Invalid release tag')
    releases = BUILD/'releases'
    releases.mkdir(exist_ok=True)
    destination = releases/version
    out = BUILD/'server-update'
    with tempfile.TemporaryDirectory(dir=BUILD) as tmp:
        stage = Path(tmp)/version
        stage.mkdir()
        metadata = page_outputs(stage,site)
        if version[8:].startswith('-site-'):
            website_patch(stage,baseline,version,metadata,old_page,parent_html,files)
        else:
            server_update(stage,baseline,version,metadata)
        files = catalog(stage)
        put(stage/'manifest.json',packed(dict(version=version,files=files)))
        if destination.exists():
            require(read(destination/'manifest.json')==read(stage/'manifest.json') and catalog(destination)==files,
                    'Version exists with different contents. Use a new version.')
        else:
            stage.rename(destination)
    for f in destination.iterdir():
        if f.is_file() and f.name.endswith(('.gz','.sha256','.txt')):
            target = out/f.name
            if target.exists():
                require(f.read_bytes()==target.read_bytes(),'Refusing to overwrite '+target.name)
            else:
                with target.open('xb') as stream:
                    stream.write(f.read_bytes())
    print('PASS release',destination)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version')
    parser.add_argument('--baseline',type=Path,required=True)
    parser.add_argument('--site',type=Path,default=ROOT)
    parser.add_argument('--base-page',type=Path)
    parser.add_argument('--parent-html')
    parser.add_argument('--files',nargs='+')
    args = parser.parse_args()
    release(args.version,args.baseline.resolve(),args.site.resolve(),args.base_page,args.parent_html,args.files)
