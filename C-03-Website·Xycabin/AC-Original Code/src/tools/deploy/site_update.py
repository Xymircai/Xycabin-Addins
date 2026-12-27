"""Pinned patch installer. Existing website files only. No arbitrary hooks or migrations."""
import argparse,hashlib,json,os,re,shutil,subprocess,sys,tempfile,time
from pathlib import Path
HERE=Path(__file__).resolve().parent
RELEASE=json.loads((HERE/'release.json').read_text('utf8'))
PATCH=json.loads((HERE/'patch.json').read_text('utf8'))
SOURCES=tuple(PATCH['sources'])
ALLOWED=frozenset("""
site_admin.css site_admin.js site_api.js site_app.js
site_audio.js site_auth.js site_batch.js site_daily.css
site_daily.js site_downloads.js site_fortune.css site_fortune.js
site_gate.js site_guide_editor.js site_invoices.js site_learning.js
site_motion.js site_session.js site_shared.js site_style.css
site_template.html site_uploads.js site_visits.js xyserver/views.py
xyserver/urls.py xyserver/services.py xyserver/site_gate.py xyserver/site_startup.py
xyserver/visits.py xyserver/music_library.py xyserver/invoice_api.py xyserver/invoice_columns.py
xyserver/invoice_jobs.py xyserver/learning.py xyserver/submissions.py
""".split())
MARKERS=['site_admin.js','xyserver/settings.py','xyserver/models.py','xyserver/views.py',
         'xyserver/migrations/0025_audit_target_action.py',*SOURCES]


def need(ok,msg):
    if not ok:
        raise RuntimeError(msg)


def validate():
    need(set(RELEASE)=={'name','schema','parent_html'} and RELEASE['schema']==2,'release schema')
    need(re.fullmatch(r'[0-9]{8}-site-[a-z0-9-]{1,42}',RELEASE['name']),'version')
    need(re.fullmatch(r'[0-9a-f]{64}',RELEASE['parent_html']),'parent hash')
    need(set(PATCH)=={'sources','page'} and SOURCES and set(SOURCES)<=ALLOWED,'website files')
    need(set(PATCH['page'])<={'head','scripts'},'HTML segment')
    if PATCH['page']:
        need(any(not k.endswith('.py') for k in SOURCES),'unexpected HTML change')
    for parts in [*PATCH['sources'].values(),*PATCH['page'].values()]:
        need(isinstance(parts,list) and 1<=len(parts)<=512,'patch count')
        for pair in parts:
            need(isinstance(pair,list) and len(pair)==2 and pair[0]!=pair[1] and
                 all(isinstance(x,str) and x and '\x00' not in x and '\r' not in x for x in pair),'patch type')


validate()
BACKUP=Path('/var/backups')/('auditcabin-'+RELEASE['name'])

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
    need(st.st_uid!=0 and ctl('show','-p','User','--value',service)=='auditcabin','unexpected service account')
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
    result=subprocess.run([rt[2],'-B','-',str(root),'after',db],cwd=src,input=(HERE/'probe.py').read_bytes(),
                   stdout=subprocess.PIPE,check=True,timeout=300,**rt[3])
    output=result.stdout.decode('utf8')
    print(output,flush=True)
    ids=re.findall(r'^DBID ([0-9a-f]{64})$',output.splitlines()[-1])
    need(len(ids)==1,'missing DB fingerprint')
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
    paths={key:safe(src/key) for key in SOURCES}
    paths['page']=safe(root/'AA-Program/XyCabin.html')
    cur={key:p.read_bytes() for key,p in paths.items()}
    updated={}
    states=set()
    for key in SOURCES:
        side,updated[key]=transform(key,cur[key],PATCH['sources'][key])
        states.add(side)
        if key.endswith('.py'):
            compile(updated[key],key,'exec')
    page=cur['page']
    start=page.index(b'<script id="site-data"')
    end=page.index(b'</script>',page.index(b'<script id="installer-assets"',start))+len(b'</script>')
    areas={'head':page[:start], 'scripts':page[end:]}
    for key,fragments in PATCH['page'].items():
        side,areas[key]=transform('page/'+key,areas[key],fragments)
        states.add(side)
    updated['page']=areas['head']+page[start:end]+areas['scripts']
    need(len(states)==1,'HTML/source baseline conflict')
    state=states.pop()
    if state=='before':
        need(digest(page)==RELEASE['parent_html'],'production HTML has changed')
    else:
        need(cur==updated,'partial update')
    keep=protected(page)
    need(keep==protected(updated['page']),'protected assets changed')
    print(RELEASE['name'],state,'HTML',digest(page),'target',digest(updated['page']),'preserved',keep,flush=True)
    return state,paths,cur,updated


def put(path,data):
    if data is None:
        safe(path).unlink()
    else:
        save(path,data)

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
        need(old['page'] and digest(old['page'])==RELEASE['parent_html'],'backup baseline')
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
