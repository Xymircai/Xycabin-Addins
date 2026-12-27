import secrets
import argparse,hashlib,json,os,re,shutil,subprocess,sys,tempfile,time
from pathlib import Path
HERE=Path(__file__).resolve().parent
RELEASE=json.loads((HERE/'release.json').read_text('utf8'))
BACKUP=Path('/var/backups')/('auditcabin-'+RELEASE['name'])
STAGES=json.loads((HERE/'patch.json').read_text('utf8'))
BUNDLES=STAGES['bundles']
PATCH=STAGES['invoices']
CHANGES=STAGES['server']
SOURCES=tuple(dict.fromkeys([*BUNDLES,*PATCH,*CHANGES]))
ADDED=RELEASE['modules']
MARKERS=['site_admin.js','xyserver/settings.py','xyserver/models.py','xyserver/site_startup.py',
         'xyserver/migrations/0025_audit_target_action.py',*SOURCES]
def need(ok,msg):
    if not ok:
        raise RuntimeError(msg)

def digest(data):
    return hashlib.sha256(data).hexdigest()

def safe(path):
    need(path.is_absolute() and path.resolve()==path and not path.is_symlink(),'unexpected path or link: '+str(path))
    return path

def ctl(*args):
    return subprocess.check_output(['systemctl',*args],text=True,timeout=120).strip()

def runtime(service):
    pid=int(ctl('show','-p','MainPID','--value',service))
    need(pid>1,'service is not running')
    proc=Path('/proc')/str(pid)
    env=dict(v.split('=',1) for v in os.fsdecode((proc/'environ').read_bytes()).split('\0') if '=' in v)
    argv=os.fsdecode((proc/'cmdline').read_bytes()).split('\0')
    cwd=(proc/'cwd').resolve(strict=True)
    exe=(proc/'exe').resolve(strict=True)
    choices=[Path(a) for a in argv if a.startswith('/') and Path(a).name.startswith('python')]
    if env.get('VIRTUAL_ENV'):
        choices.append(Path(env['VIRTUAL_ENV'])/'bin/python')
    choices.extend(Path(a).parent/'python' for a in argv[:2] if a.startswith('/'))
    python=next((p for p in choices if p.is_file() and p.resolve()==exe),None)
    need(python,'cannot confirm service Python interpreter')
    st=proc.stat()
    groups=[int(x) for x in next(l for l in (proc/'status').read_text().splitlines() if l.startswith('Groups:')).split()[1:]]
    return cwd,argv,str(python),dict(env=env,user=st.st_uid,group=st.st_gid,extra_groups=groups)

def locate(root,rt):
    cwd,argv=rt[:2]
    valid=[]
    for src in (root/'src',root/'AC-Original Code/src'):
        safe(src)
        missing=[p for p in MARKERS if not safe(src/p).is_file()]
        print(src,'missing:',missing)
        if not missing:
            valid.append(src)
    matches=[s for s in valid if cwd.is_relative_to(s) or any(a.startswith(str(s)+'/') or a==str(s) for a in argv)]
    if len(valid)==1 and cwd==root and not matches:
        matches=valid
    need(len(matches)==1,'service/source mismatch or ambiguous roots: '+str(cwd))
    if not ('serve' in argv and any(v.endswith('run_server.py') for v in argv)):
        print('Custom WSGI entry: verify web thread and worker settings separately')
    print('source',matches[0],'service cwd',cwd,'python',rt[2])
    return matches[0]

def probe(rt,root,src,state,db=''):
    result=subprocess.run([rt[2],'-B','-',str(root),state,db],cwd=src,input=(HERE/'probe.py').read_bytes(),
                   stdout=subprocess.PIPE,check=True,timeout=300,**rt[3])
    output=result.stdout.decode('utf8')
    print(output,flush=True)
    ids=re.findall(r'^DBID ([0-9a-f]{64})$',output.splitlines()[-1])
    need(len(ids)==1,'missing DB fingerprint')
    if state=='after':
        probe.delivery=json.loads(next(l[9:] for l in output.splitlines() if l.startswith('DELIVERY ')))
    return ids[0]

def save(path,data,mode=0o644):
    safe(path)
    fd,name=tempfile.mkstemp(dir=path.parent)
    try:
        with os.fdopen(fd,'wb') as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        if path.exists():
            st=path.stat()
            if hasattr(os,'chown'):
                os.chown(name,st.st_uid,st.st_gid)
            mode=st.st_mode & 0o777
        os.chmod(name,mode)
        os.replace(name,path)
    finally:
        Path(name).unlink(missing_ok=True)

def health(service,root,src,state,db):
    ctl('start',service)
    time.sleep(2)
    need(ctl('is-active',service)=='active','service inactive')
    live=runtime(service)
    need(locate(root,live)==src,'service switched source')
    probe(live,root,src,state,db)

def transform(label,content,patches):
    # Keep byte offsets outside the uniquely identified fragments unchanged, including line endings.
    text=content.decode('utf8')
    states=set()
    for n,(old,new) in enumerate(patches,1):
        variants=[(old,new)]
        if '\n' in old or '\n' in new:
            variants.append((old.replace('\n','\r\n'),new.replace('\n','\r\n')))
        found=[]
        for a,b in variants:
            counts=(text.count(a),text.count(b))
            if counts==(1,a.count(b)):
                found.append(('before',a,b))
            if counts==(b.count(a),1):
                found.append(('after',a,b))
        need(len(found)==1,'unknown or repeated fragment '+label+' #'+str(n)+' near '+old[:62])
        state,a,b=found[0]
        states.add(state)
        if state=='before':
            text=text.replace(a,b)
    need(len(states)==1,'mixed state: '+label)
    return states.pop(),text.encode('utf8')

def get(path):
    safe(path)
    return path.read_bytes() if path.exists() else None

def protected(content):
    tags={}
    for key in ('site-data','installer-assets'):
        sections=re.findall(rb'<script id="'+key.encode('ascii')+rb'" type="application/json">(.*?)</script>',content,re.S)
        need(len(sections)==1,'expected single '+key)
        json.loads(sections[0])
        tags[key]=digest(sections[0])
    return tags

def plan(src,root):
    paths={k:safe(src/k) for k in (*SOURCES,*ADDED)}
    paths['page']=safe(root/'AA-Program/XyCabin.html')
    old={k:get(p) for k,p in paths.items()}
    need(old['page'] and old['page'].count(b'function createCabinSession(')==1,'expected r22d HTML')
    page=old['page']
    head,sep,body=page.partition(b'</head>')
    need(sep and body.count(b'<script id="installer-assets"')==1,'missing HTML shell')
    cut=body.index(b'</script>',body.index(b'<script id="installer-assets"'))+len(b'</script>')
    markup,script=body[:cut],body[cut:]
    updated={}
    states=set()
    for key in PATCH:
        side,updated[key]=transform(key,old[key],PATCH[key])
        states.add(side)
        if key.endswith('.py'):
            compile(updated[key],key,'exec')
            continue
        if key.endswith('.css'):
            side,head=transform('HTML '+key,head,PATCH[key])
        else:
            side,script=transform('HTML '+key,script,PATCH[key])
        states.add(side)
    need(len(states)==1,'mixed HTML and source files')
    state=states.pop()
    updated['page']=head+sep+markup+script
    need(protected(page)==protected(updated['page']),'protected assets changed')
    need(script.count(b'function invoiceHeaderFilters(')==1,'unexpected filter entry')
    columns='xyserver/invoice_columns.py'
    updated[columns]=(HERE/Path(columns).name).read_bytes()
    need(old[columns]==(None if state=='before' else updated[columns]),'file conflict: '+columns)
    # Independent r23/r24 baselines. Replay only recognised, coherent stages.
    installed=b"X-AuditCabin-Architecture" in old['xyserver/views.py']
    if installed:
        need(state=='after','missing invoice update')
        side='after'
        updated.update({k:old[k] for k in BUNDLES})
        need(transform('route',old['xyserver/urls.py'],BUNDLES['xyserver/urls.py'])[0]=='after','bundle route missing')
    else:
        stages=set()
        for key in BUNDLES:
            side,updated[key]=transform(key,old[key],BUNDLES[key])
            stages.add(side)
        need(len(stages)==1,'mixed views and routes')
    print('bundles',side,'invoices',state)
    state='after' if installed else 'before'
    for key in ADDED:
        if key==columns:
            continue
        data=(HERE/Path(key).name).read_bytes()
        previous=RELEASE['predecessors'].get(key)
        if installed:
            need(old[key]==data,'unexpected installed module: '+key)
        elif previous and side=='after':
            need(old[key] and digest(old[key].replace(b'\r\n',b'\n'))==previous,'modified bundle module: '+key)
        else:
            need(old[key] is None,'file conflict: '+key)
        updated[key]=data
    for key in CHANGES:
        current,updated[key]=transform(key,updated.get(key,old[key]),CHANGES[key])
        need(current==state,'mixed server state: '+key)
    for key,data in updated.items():
        if key.endswith('.py'):
            compile(data,key,'exec')
    need(updated['xyserver/urls.py'].count(b'media/site-code/')==1,'duplicate bundle route')
    need(updated['xyserver/views.py'].count(b'def site_code(')==1,'duplicate site_code')
    need(state!='after' or updated==old,'partial update')
    print(RELEASE['name'],state,'HTML',digest(updated['page']),'preserved',protected(page),flush=True)
    return state,paths,old,updated

def put(path,data):
    if data is None:
        safe(path).unlink()
    else:
        save(path,data)

def prepare_nginx(backup):
    # Stage private templates only. Never edit or reload a live virtual host.
    config=probe.delivery
    path=config['root']
    if os.name!='posix' or not re.fullmatch(r'/[ \w./-]+',path) or path=='/':
        print('No Nginx templates generated for this runtime path')
        return
    token=secrets.token_hex(32)
    folder=backup/'nginx'
    if folder.exists():
        return
    blocks=[]
    for name in config['folders']:
        need(name in ('learning','music','release-downloads','submissions','submission-tutorials'),'unexpected alias')
        blocks.append('location ^~ /_auditcabin/files/'+name+'/ {\n'
                      '    internal;\n    alias "'+path+'/'+name+'/";\n'
                      '    disable_symlinks on;\n    autoindex off;\n'
                      '    add_header Cache-Control "private, no-store" always;\n'
                      '    add_header X-Content-Type-Options nosniff always;\n}\n')
    with tempfile.TemporaryDirectory(dir=backup) as tmp:
        stage=Path(tmp)
        save(stage/'locations.conf','\n'.join(blocks).encode(),0o600)
        save(stage/'proxy.conf',('proxy_set_header X-Cabin-Proxy '+token+';\n').encode(),0o600)
        save(stage/'service.conf',('[Service]\nEnvironment=XYCABIN_ACCEL_TOKEN='+token+'\n').encode(),0o600)
        stage.rename(folder)
    print('Nginx templates staged only',folder)


def main(action,root,service):
    safe(root)
    rt=runtime(service)
    src=locate(root,rt)
    state,paths,cur,updated=plan(src,root)
    db=probe(rt,root,src,state)
    backup=safe(BACKUP)
    meta=safe(backup/'receipt.json')
    def expected(a,b):
        return dict(release=RELEASE['name'],manifest=digest((HERE/'SHA256SUMS').read_bytes()),src=str(src),root=str(root),service=service,db=db,
                    files={k:dict(path=str(paths[k]),before=None if a[k] is None else digest(a[k]),after=digest(b[k])) for k in paths})
    if action in ('verify','rollback'):
        need(state=='after','release is not installed')
    if state=='after' or backup.exists():
        need(get(backup/'release.json')==(HERE/'release.json').read_bytes(),'release manifest changed')
        receipt=json.loads(meta.read_text('utf8'))
        old={k:get(backup/k) for k in paths}
        need(receipt==expected(old,updated) and (state=='after' or cur==old),'backup mismatch or subsequent file edit')
    if state=='before' or action=='rollback':
        for folder in (src,paths['page'].parent,backup.parent):
            need(shutil.disk_usage(folder).free>max(128*1024**2,3*sum(len(v) for v in cur.values() if v)),'insufficient space: '+str(folder))
    need(ctl('is-active',service)=='active','inactive service')
    if action in ('check','verify') or (action=='apply' and state=='after'):
        return
    if not backup.exists():
        with tempfile.TemporaryDirectory(dir=backup.parent,prefix='.auditcabin-') as temp:
            stage=Path(temp)
            for k,data in cur.items():
                if data is not None:
                    (stage/k).parent.mkdir(parents=True,exist_ok=True)
                    save(stage/k,data,0o600)
            save(stage/'release.json',(HERE/'release.json').read_bytes(),0o600)
            save(stage/'receipt.json',json.dumps(expected(cur,updated),ensure_ascii=False,indent=2).encode(),0o600)
            stage.rename(backup)
    print('backup',backup,flush=True)
    dest='after' if action=='apply' else 'before'
    target=updated if action=='apply' else old
    changed=[]
    try:
        ctl('stop',service)
        need(all(get(p)==cur[k] for k,p in paths.items()),'files changed during check')
        for k,p in paths.items():
            if cur[k]!=target[k]:
                put(p,target[k])
                changed.append(k)
        need(plan(src,root)[0]==dest,'unexpected file state')
        health(service,root,src,dest,db)
        if dest=='after':
            prepare_nginx(backup)
        need(all(get(p)==target[k] for k,p in paths.items()),'unexpected postflight changes')
    except BaseException:
        if changed:
            ctl('stop',service)
            need(all(get(paths[k])==target[k] for k in changed),'concurrent edit, inspect backup')
            for k in reversed(changed):
                put(paths[k],cur[k])
        health(service,root,src,state,db)
        print('RESTORED',state)
        raise

if __name__=='__main__':
    import fcntl
    parser=argparse.ArgumentParser()
    parser.add_argument('action',choices=['check','apply','verify','rollback'])
    parser.add_argument('--root',type=Path,required=True)
    parser.add_argument('--service',required=True,choices=['auditcabin.service'])
    args=parser.parse_args()
    with open('/run/lock/auditcabin-update.lock','a') as lock:
        fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
        main(args.action,args.root,args.service)
        print('PASS',args.action)
