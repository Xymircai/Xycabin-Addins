function createCabinAdmin(D,doc,win,api,notify,motion,icon,transfers,onMusicSync,mountRail,railIcon,brand){
 "use strict";
 var T=D.text;
 var root=doc.getElementById("admin-content"),dialog=doc.getElementById("admin-editor"),form=doc.getElementById("admin-editor-form"),fields=doc.getElementById("admin-editor-fields"),controls={},submitAction=null,sequence=0;
 var editorRequest=0,saveButton=doc.getElementById('admin-editor-save');
 var tabs=[['users',T.admin_users,'◎'],['content',T.admin_content,'▤'],['resources',T.admin_resources,'⇩'],['welcome',T.admin_welcome,'↓'],['uploads',T.admin_uploads,'✓'],['invoices','发票管理','▧'],['visits',T.admin_visits,'◷'],['recycle',T.admin_recycle,'♲'],['settings',T.admin_settings,'⚙']];
 var panel=null,tabLinks=new Map(),closeOperations=null;
 function n(tag,cls,text){var node=doc.createElement(tag);if(cls)node.className=cls;if(text!==undefined)node.textContent=text;return node}
 function b(text,cls,action){var button=n('button',cls,text);button.type='button';if(action)button.addEventListener('click',action);return button}
 function a(text,href,cls){var link=n('a',cls,text);return cabinLink(link,href)}
 function note(text){return n('p','admin-hint',text)}
 function pill(text,good){return n('span','admin-pill'+(good?' positive':''),text)}
 function statusError(message){var p=n('p','admin-error',message);p.setAttribute('role','alert');return p}
 function date(value){return value?new Date(value).toLocaleString('zh-CN',{hour12:false}):'—'}
 function values(){var data={};Object.keys(controls).forEach(function(k){var input=controls[k];data[k]=input.type==='checkbox'?input.checked:input.type==='number'?Number(input.value):input.type==='file'?input.files[0]:input.value});return data}
 function field(label,key,value,options,parent){
  options=options||{};var wrap=n('div','admin-field'),id='admin-edit-'+key,title=n('label','',label);title.htmlFor=id;
  var input=n(options.options?'select':options.type==='textarea'?'textarea':'input');input.id=id;
  if(options.options)options.options.forEach(function(o){var option=n('option','',o[1]);option.value=o[0];input.appendChild(option)});
  else if(options.type!=='textarea')input.type=options.type||'text';
  if(options.type==='checkbox')input.checked=!!value;else input.value=value===undefined?'':value;
  if(options.type==='number'){input.min='0';input.max='10000'}
  if(options.type==='password')input.autocomplete='new-password';
  input.required=!!options.required;input.readOnly=!!options.readonly;if(options.options&&options.readonly)input.disabled=true;if(options.type==='textarea')input.rows=options.rows||3;
  if(options.maxLength)input.maxLength=options.maxLength;
  controls[key]=input;
  if(options.type==='password'){
   var box=n('div','auth-login-password admin-password-box'),
       eye=n('button','auth-password-icon');
   cabinPasswordEye(doc,input,eye);
   box.append(input,eye);wrap.append(title,box);
  }else wrap.append(title,input);
  if(options.hint)wrap.appendChild(note(options.hint));(parent||fields).appendChild(wrap);return input;
 }
 function editor(title,build,save){
  controls={};fields.replaceChildren();doc.getElementById('admin-editor-title').textContent=title;
  doc.getElementById('admin-editor-error').hidden=true;
  saveButton.hidden=!save;saveButton.disabled=false;saveButton.textContent='保存';
  doc.getElementById('admin-editor-cancel').textContent=save?'取消':'关闭';
  submitAction=save;build();dialog.showModal();dialog.scrollTop=0;
  ++editorRequest;
  var first=fields.querySelector('input:not([readonly]),select,textarea');if(first)first.focus({preventScroll:true});
 }
 function closeEditor(){
  ++editorRequest;
  if(dialog.open)dialog.close();
 }
 function leaveRoute(){
  ++sequence;
  closeEditor();
  doc.cabinRowMenu?.close();
  closeOperations?.();
 }

 ['admin-editor-close','admin-editor-cancel'].forEach(function(id){doc.getElementById(id).addEventListener('click',closeEditor)});
 dialog.addEventListener('close',function(){if(dialog.open)return;form.reset();fields.replaceChildren();controls={};submitAction=null});
 form.addEventListener('input',function(){doc.getElementById('admin-editor-error').hidden=true});
 form.addEventListener('submit',async function(e){
  e.preventDefault();
  var save=submitAction;
  if(saveButton.disabled||!save||!form.reportValidity())return;
  saveButton.disabled=true;
  try{await save(values());if(dialog.open&&submitAction===save)closeEditor()}
  catch(error){if(dialog.open&&submitAction===save){var p=doc.getElementById('admin-editor-error');p.textContent=error.message;p.hidden=false;p.scrollIntoView({block:'nearest'})}}
  finally{if(submitAction===save)saveButton.disabled=false}
 });
 function reload(){
  try{win.sessionStorage.setItem('xy-cabin-soft-reload',String(Date.now()))}catch(error){}
  var reduced=win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if(reduced||!win.setTimeout){win.location.reload();return}
  doc.documentElement.classList.add('site-soft-exit');
  win.setTimeout(function(){win.location.reload()},135);
 }
 function reloadCategory(identity){
  try{win.sessionStorage.setItem('auditcabin-open-admin-category',identity)}catch(error){}
  reload();
 }
 function has(key){
  var u=api.getUser();
  return !!u?.is_admin&&(u.is_superuser||!Array.isArray(u.permissions)||u.permissions.includes(key))
 }
 function choice(label,items){
  var select=n('select','ac-control');select.setAttribute('aria-label',label);
  items.forEach(function(o){var opt=n('option','',o[1]);opt.value=o[0];select.append(opt)});return select
 }
 function tick(label,checked,change){
  var input=n('input');input.type='checkbox';input.checked=checked;input.setAttribute('aria-label',label);
  input.onchange=function(){change(input.checked)};return input
 }
 function pages(holder,res,load){
  var index=res.page,max=res.page_count;
  holder.replaceChildren(n('span','ac-count','共 '+res.total.toLocaleString('zh-CN')+' 条'));
  function jump(text,to,disabled){
   var button=b(text,'ac-btn',function(){load(to)});button.disabled=disabled;holder.append(button)
  }
  jump('首页',1,index===1);jump('上一页',index-1,index===1);
  var input=n('input','ac-control');input.type='number';input.min=1;input.max=max;input.value=index;
  input.setAttribute('aria-label','跳至页码');
  input.onkeydown=function(e){if(e.key==='Enter'){e.preventDefault();go()}};
  function go(){load(Math.min(max,Math.max(1,parseInt(input.value,10)||1)))}
  holder.append(input,n('span','','/ '+max),b('跳转','ac-btn',go));jump('下一页',index+1,index===max);jump('末页',max,index===max)
 }
 function makeSortButton(th,label,key,defaultDir,state,onSort){
  var on=state.key===key,dir=state.direction;
  th.setAttribute('aria-sort',on?(dir==='asc'?'ascending':'descending'):'none');
  var mark=n('span','learning-sort-mark',on?(dir==='asc'?'↑':'↓'):'↕');
  mark.setAttribute('aria-hidden','true');
  var trigger=b(label,'learning-sort',function(){
   var nextDir=state.key===key?(state.direction==='asc'?'desc':'asc'):(defaultDir||'asc');
   onSort(key,nextDir);
  });
  trigger.append(mark);th.append(trigger);
  return {th:th,mark:mark,key:key};
 }
 function syncSortMarks(entries,state){
  entries.forEach(function(item){
   var on=state.key===item.key;
   item.th.setAttribute('aria-sort',on?(state.direction==='asc'?'ascending':'descending'):'none');
   item.mark.textContent=on?(state.direction==='asc'?'↑':'↓'):'↕';
  });
 }
 function ledger(card,labels,sortOpts){
  var box=n('div','ac-scroll'),table=n('table','ac-table'),head=n('thead'),titles=n('tr'),body=n('tbody');
  labels.forEach(function(label){
   var th=n('th');th.scope='col';
   if(sortOpts&&label&&typeof label==='object'&&label.key)makeSortButton(th,label.label,label.key,label.defaultDir,sortOpts.state,sortOpts.onSort);
   else th.append(label);
   titles.append(th);
  });
  head.append(titles);table.append(head,body);box.append(table);card.append(box);return body
 }
 var accounts='/api/admin/accounts/',excel=accounts+'excel/';
 function postAccount(data){return api.request(accounts,{method:'POST',data:data})}
 function accountPasswordHint(){
  return api.getUser()?.is_superuser?'超级管理员可设置任意长度和字符组合的密码。':'密码需为 8–64 个字符，包含数字和符号。'
 }
 function userEditor(user,refresh,matrix){
  var grantData=function(){return {}};
  editor(user?'编辑用户':'新增用户',function(){
   field('用户名','username',user?.username||'',{required:true,readonly:!!user&&!has('rename')});
   field('邮箱','email',user?.email||'',{
    type:'email',readonly:!!user&&(user.is_superuser||!has('email')||user.needs_activation),
    hint:user?.is_superuser?'新设备登录需要邮箱验证。请在个人设置中验证并换绑邮箱。':''
   });
   if(!user?.is_superuser){
    var enabled=field('账号启用','active',user?user.active:true,{type:'checkbox'});
    enabled.disabled=!!user&&!has('state')
   }
   var me=api.getUser(),relaxPwd=!!me?.is_superuser;
   if(!user||has('password')&&!user.needs_activation){
    var pwdInput=field(user?'设置新密码':'初始密码','password','',{
     type:'password',required:!user&&!relaxPwd,
     hint:accountPasswordHint()+(user?'留空保留现有密码。':relaxPwd?'留空将允许无密码登录。':'')
    });
    if(user&&relaxPwd&&!user.is_superuser&&user.id!==me.id){
     var clearPwd=field('设为空密码（允许无密码登录）','clear_password',false,{type:'checkbox'});
     clearPwd.addEventListener('change',function(){
      if(clearPwd.checked){pwdInput.value='';pwdInput.disabled=true}
      else pwdInput.disabled=false;
     });
    }
   }
   if(!matrix||user?.is_superuser||user?.needs_activation)return;
   var role=field('角色','role',user?.role||'user',{options:[['user','普通用户'],['admin','管理员']]}),
       panel=n('section','ac-grants'),tools=n('div','ac-tools'),grid=n('div','ac-grid'),checks={},templates=matrix.templates;
   var projects=field('允许使用项目集成管理（内测中）','project_access',user?.project_access,{
    type:'checkbox',hint:'管理员默认可用。单独授权普通用户不会授予后台管理权限。'
   }),individual=projects.checked;
   projects.onchange=()=>{individual=projects.checked};
   var select=choice('权限模板',[['','自定义权限']].concat(Object.keys(matrix.presets).map(k=>['preset:'+k,k]),Object.keys(templates).map(k=>['saved:'+k,'我的模板 · '+k])));
   function use(keys){Object.keys(checks).forEach(k=>checks[k].checked=keys.includes(k))}
   Object.entries(matrix.labels).forEach(function(pair){
    var label=n('label'),key=pair[0];
    checks[key]=tick(pair[1],false,function(){});label.append(checks[key],pair[1]);grid.append(label)
   });
   select.onchange=function(){var v=select.value;if(v)use(v.startsWith('saved:')?templates[v.slice(6)]:matrix.presets[v.slice(7)])};
   use(user?.permissions||[]);
   if(user?.source?.name&&Object.hasOwn(templates,user.source.name))select.value='saved:'+user.source.name;
   function selected(){return Object.keys(checks).filter(k=>checks[k].checked)}
   grantData=function(){
    if(role.value!=='admin')return {};
    var name=select.value.startsWith('saved:')?select.value.slice(6):'';
    if(user?.is_admin&&name===user.source?.name&&JSON.stringify(selected().sort())===JSON.stringify((user.permissions||[]).slice().sort()))return {};
    return {permissions:selected(),template:name,base:templates[name]}
   };
   tools.append(select,b('全选','ac-btn',()=>use(Object.keys(checks))),b('清空','ac-btn',()=>use([])));
   if(user?.previous?.permissions)tools.append(b('载入历史授权','ac-btn',()=>{select.value='';use(user.previous.permissions)}));
   tools.append(b('保存为模板','ac-btn',async function(){
    var name=win.prompt('模板名称，同名保存只更新模板，已授权人员需手动同步。',grantData().template);
    if(!name||!name.trim())return;name=name.trim();
    try{
     var known=Object.hasOwn(templates,name);
     if(known&&!win.confirm('更新模板「'+name+'」？'))return;
     var result=await postAccount({action:'template',name:name,permissions:selected(),base:known?templates[name]:null});
     templates=matrix.templates=result.templates;
     if(!known){var opt=n('option','','我的模板 · '+name);opt.value='saved:'+name;select.append(opt)}
     select.value='saved:'+name;notify('模板已保存，原账号授权保持不变')
    }catch(e){win.alert(e.message)}
   }));
   panel.append(tools,note('账号相关权限需同时勾选查看账号。批量导入还需批量操作及对应字段权限。删除曲目需同时允许编辑音乐盒。'),grid);
   fields.append(panel);role.onchange=function(){
    panel.hidden=role.value!=='admin';
    projects.disabled=!panel.hidden;
    projects.checked=projects.disabled||individual;
   };role.onchange()
  },async function(data){
   if(data.role==='admin'&&!win.confirm('确认授予所选管理员权限？'))throw new Error('请核对权限后重新保存');
   var payload=Object.assign(data,grantData());
   if(payload.role==='admin'||payload.project_access===!!user?.project_access)delete payload.project_access;
   if(payload.clear_password)payload.password='';
   await api.request('/api/admin/users/'+(user?user.id+'/':''),{method:user?'PATCH':'POST',data:payload});
   if(user&&user.id===api.getUser().id)await api.refreshSession();
   notify('用户信息已保存');await refresh()
  })
 }
 async function usersPage(container){
  var endpoint='/api/admin/users/',selected=new Set(),page=1,trash=false,revision=0,last,loaded=false,sortKey='role',sortDir='desc';
  var matrix=api.getUser().is_superuser?await api.request(accounts):null;
  var stats=n('div','ac-metrics'),card=n('section','admin-card ac-card'),filters=n('form','ac-tools'),
      actions=n('div','ac-tools'),bulk=n('div','ac-tools ac-selection'),pager=n('div','ac-pages'),
      q=n('input','ac-control'),role=choice('角色',[['','全部角色'],['admin','管理员'],['user','普通用户']]),
      state=choice('状态',[['','全部状态'],['1','启用'],['0','停用'],['pending','待激活']]),
      reg=choice('审核',[['','全部审核状态'],['pending','待审核注册'],['approved','已通过'],['rejected','未通过'],['unsent','待发送通知']]);
  q.type='search';q.placeholder='搜索用户名或邮箱';q.setAttribute('aria-label',q.placeholder);
  filters.append(q,role,state,reg,b('查询','ac-btn primary',reset),b('重置','ac-btn',clear));
  filters.onsubmit=function(e){e.preventDefault();reset()};
  var timer;
  q.oninput=function(){++revision;list.inert=true;actions.inert=true;selected.clear();bulk.hidden=true;clearTimeout(timer);timer=setTimeout(reset,300)};
  [reg,state,role].forEach(x=>x.onchange=reset);
  var area=n('div'),list=n('div'),notice=note(''),heading=n('div','ac-tools');
  heading.append(n('strong','','账号目录'),actions);
  card.append(heading,filters,bulk,notice,list,pager);area.append(stats,card);container.append(area);
  function clear(){q.value=role.value=state.value=reg.value='';reset()}
  function reset(){clearTimeout(timer);selected.clear();return load(1)}
  function refresh(){selected.clear();return load(page)}
  function query(){
   var v=new URLSearchParams({q:q.value.trim(),active:state.value,role:role.value,trash:trash?'1':'0'});
   if(reg.value==='unsent')v.set('notification','unsent');else v.set('registration',reg.value);
   if(sortKey){v.set('sort',sortKey);v.set('direction',sortDir)}
   return v
  }
  function commands(){
   actions.replaceChildren();heading.firstChild.textContent=trash?'账号回收站':'账号目录';
   if(has('restore'))actions.append(b(trash?'返回用户列表':'账号回收站','ac-btn',function(){trash=!trash;sortKey=trash?'':'role';sortDir=trash?'asc':'desc';clear()}));
   if(trash){
    actions.append(note('保留 '+last.days+' 天，恢复后默认停用。'));
    if(has('retention'))actions.append(b('保留期限','ac-btn',function(){
     editor('设置账号保留期限',function(){field('保留天数','days',last.days,{type:'number',required:true,hint:'缩短期限可能使现有记录立即到期。'})},async function(data){
      if(!win.confirm('确认调整保留期限？到期账号将被永久清理。'))throw new Error('未调整保留期限');
      await postAccount({action:'retention',days:data.days});await refresh()
     })
    }));
    return
   }
   if(matrix?.device_owners?.length){
    const peers=choice('其他超级管理员的加载项设备',[['','其他超管的加载项设备'],...matrix.device_owners.map(u=>[String(u.id),u.username])]);
    peers.onchange=()=>{const user=matrix.device_owners.find(u=>String(u.id)===peers.value);peers.value='';if(user)devices(user)};
    actions.append(peers);
   }
   if(has('import')&&has('bulk'))actions.append(a('下载模板',excel+'?template=1','ac-btn'),b('导入 Excel','ac-btn',chooseSheet));
   if(has('export'))actions.append(b('导出 Excel','ac-btn',function(){
    var params=query();if(selected.size)params.set('ids',Array.from(selected).join(','));
    var anchor=a('',excel+'?'+params);anchor.download='FinAxis-users.xlsx';anchor.click()
   }));
   if(has('create'))actions.append(b('＋ 新增用户','ac-btn primary',()=>userEditor(null,refresh,matrix)))
  }
  function chooseSheet(){
   var file=n('input');file.type='file';file.accept='.xlsx';
   file.onchange=async function(){
    if(!file.files.length)return;
    var payload=new win.FormData();payload.append('file',file.files[0]);
    try{
     var res=await api.request(excel,{method:'POST',form:payload}),picked={};
     editor('导入预览 · '+res.rows.length+' 行',function(){
      fields.append(note('新用户首次登录须自行验证邮箱并修改密码。已有用户仅更新勾选字段，空邮箱不覆盖。'));
      if(res.rows.some(r=>r.fields.includes('new')))field('新用户统一临时密码','password','',{type:'password',hint:accountPasswordHint()+'临时密码有效期为 7 天。共享密码可能被他人抢先使用，请及时通知用户。'});
      var preview=n('div','ac-preview'),checks=[];
      function all(on){checks.forEach(x=>{x.checked=on;x.onchange()})}
      fields.append(b('全选可导入项','ac-btn',()=>all(true)),b('清空','ac-btn',()=>all(false)),preview);
      res.rows.forEach(function(row){
       var line=n('div','ac-diff');line.append(n('strong','','第 '+row.line+' 行 · '+row.name),note(row.reason));
       row.fields.forEach(function(key){
        var label=n('label'),desc=key==='new'?'新增 '+(row.email||''):((key==='email'?'邮箱':'用户名')+' '+(row.original[key]||'空')+' → '+(key==='email'?row.email:row.name));
        var box=tick(desc,key==='new',function(on){
         var set=new Set(picked[row.line]);if(on)set.add(key);else set.delete(key);
         if(set.size)picked[row.line]=Array.from(set);else delete picked[row.line]
        });box.onchange();checks.push(box);label.append(box,desc);line.append(label)
       });preview.append(line)
      })
     },async function(data){
      var done=await api.request(excel,{method:'POST',data:{token:res.token,picked:picked,password:data.password}});
      notify('新增 '+done.created+' 人，更新 '+done.updated+' 人，跳过 '+done.skipped+' 行');await refresh()
     })
    }catch(e){notify(e.message)}
   };file.click()
  }
  async function apply(action,label,ids){
   var template='';
   if(['sync','promote'].includes(action)){
    var names=Object.keys(matrix.templates);
    if(action==='sync'&&!names.length)return notify('请先在管理员编辑页保存自定义模板');
    template=win.prompt('输入模板名 '+names.join(' / ')+(action==='promote'?'。留空将不授予权限。':''),names[0]||'');
    if(template===null)return;
    if((template||action==='sync')&&!Object.hasOwn(matrix.templates,template))return notify('请选择已有模板')
   }
   try{
    var res=await postAccount({action:action,ids:ids,template:template}),affected=res.rows.filter(x=>!x.reason).length;
    editor(label+' · 确认影响范围',function(){
     fields.append(note('将执行 '+affected+' 人，排除 '+(ids.length-affected)+' 人。'+(action==='purge'?'彻底删除不可恢复。':'预览在 10 分钟内有效。')));
     if(action==='temporary')field('新临时密码','password','',{type:'password',required:true,hint:accountPasswordHint()+'临时密码有效期为 7 天。'});
     var list=n('div','ac-preview');fields.append(list);
     res.rows.forEach(function(row){
      var line=n('div','ac-diff');line.append(n('strong','',row.name),note(row.reason||label));
      ['added','removed'].forEach(k=>{if(row[k]?.length)line.append(note((k==='added'?'增加 ':'移除 ')+row[k].map(v=>matrix.labels[v]).join('、')))});
      list.append(line)
     });
     saveButton.disabled=!affected
    },async function(data){
     var result=await postAccount({action:action,token:res.token,password:data.password});
     await refresh();
     notice.hidden=false;notice.textContent='成功 '+result.done+' 人 · 跳过 '+result.skipped.length+' 人 · 失败 '+result.failed+' 人 '+result.skipped.map(r=>r.name+'（'+r.reason+'）').join('、')
    })
   }catch(e){notify(e.message)}
  }
  async function review(user,action){
   if(action==='reject'&&!win.confirm('拒绝 '+user.username+' 的注册申请？'))return;
   try{var result=await api.request(endpoint+user.id+'/registration/',{method:'POST',data:{action:action}});notify(result.message);await refresh()}catch(e){notify(e.message)}
  }
  function selection(){
   bulk.replaceChildren();bulk.hidden=!selected.size;
   if(bulk.hidden)return;
   bulk.append(n('strong','','已选 '+selected.size+' 人'),b('清空','ac-btn',()=>{selected.clear();render()}));
   if(has('bulk')||has('export'))bulk.append(b('全选筛选结果（'+last.total+'）','ac-btn',async function(){
    var rev=revision;
    try{var data=await api.request(endpoint+'?'+query()+'&ids=1');if(rev===revision){selected=new Set(data.ids);render()}}catch(e){notify(e.message)}
   }));
   var buttons=trash?[['restore','恢复'],['purge','彻底删除']]:[['enable','启用','state'],['disable','停用','state'],['temporary','重置临时密码','password'],['delete','删除']];
   if(matrix&&!trash)buttons.push(['promote','任命管理员'],['demote','转为普通用户'],['sync','同步模板']);
   if(has('bulk')||selected.size===1)buttons.forEach(function(o){
    if(!matrix&&!has(o[2]||o[0]))return;
    bulk.append(b(o[1],'ac-btn'+(['purge','delete'].includes(o[0])?' danger':''),()=>apply(o[0],o[1],Array.from(selected))))
   })
  }
  function devices(user){
   editor('加载项设备 · '+user.username,function(){
    const panel=n('div','device-panel');
    fields.append(panel);
    cabinDevicePanel(doc,win,api,panel,user,false);
   },null);
  }
  function render(){
   list.replaceChildren();commands();selection();
   var all=tick('全选本页',false,function(on){last.items.forEach(u=>on?selected.add(u.id):selected.delete(u.id));render()});
   function sync(){var count=last.items.filter(u=>selected.has(u.id)).length;all.checked=!!count&&count===last.items.length;all.indeterminate=!!count&&!all.checked}
   sync();
   var body=ledger(list,[
    all,
    {key:'account',label:'账号 / 邮箱',defaultDir:'asc'},
    {key:'role',label:'角色',defaultDir:'desc'},
    {key:'state',label:'状态',defaultDir:'desc'},
    {key:'date',label:trash?'移除 / 到期':'注册时间',defaultDir:'desc'},
    '操作'
   ],{state:{key:sortKey,direction:sortDir},onSort:function(key,dir){sortKey=key;sortDir=dir;load(1)}});
   last.items.forEach(function(u){
    var row=n('tr'),check=n('td'),name=n('td'),role=n('td'),state=n('td'),dateCell=n('td','num'),cell=n('td'),tools=n('div','ac-inline');
    var own=u.id===api.getUser().id,editable=!u.is_admin||!!matrix,approved=u.registration_status==='approved';
    check.append(tick('选择 '+u.username,selected.has(u.id),function(on){on?selected.add(u.id):selected.delete(u.id);sync();selection()}));
    const account=n('div','ac-account-cell'),meta=n('div','ac-account-meta');
    const person=own&&cabinPerson.current?.id===u.id?cabinPerson.current:{name:u.nickname||u.username,avatar:u.avatar};
    const portrait=cabinAvatar(doc,person,'cabin-avatar ac-account-avatar');
    portrait.dataset.cabinAvatar=u.id;portrait.dataset.cabinAvatarName=person.name;
    meta.append(n('strong','',u.username+(own?' · 我':'')),n('small','',u.email||'未设置邮箱'));
    account.append(portrait,meta);name.append(account);
    role.append(pill(u.is_superuser?'超级管理员':u.is_admin?'管理员':'普通用户',u.is_admin));
    state.append(pill(!approved?(u.registration_status==='pending'?'待审核':'未通过'):!u.active?'停用':u.needs_activation?'待激活':'启用',u.active&&!u.needs_activation));
    dateCell.textContent=date(trash?u.removed:u.created_at);
    if(trash){
     dateCell.append(n('small','',u.removed_by+' · '+date(u.expires)+' 到期'));
     if(editable)tools.append(b('恢复','ac-btn',()=>apply('restore','恢复',[u.id])))
    }else if(editable){
     if(approved&&(matrix||['email','rename','password','state'].some(has)))tools.append(b('编辑','ac-btn',()=>userEditor(u,refresh,matrix)));
     if(api.getUser().is_superuser||(!u.is_admin&&!u.is_superuser&&has('users')&&has('state'))){
      tools.append(b('加载项设备','ac-btn',()=>devices(u)));
     }
     if(has('approve')&&u.registration_status==='pending')tools.append(b('通过','ac-btn',()=>review(u,'approve')),b('拒绝','ac-btn danger',()=>review(u,'reject')));
     if(has('approve')&&approved&&u.active&&u.registration_reviewed&&!u.approval_email_sent)tools.append(b('重发通知','ac-btn',()=>review(u,'retry-email')));
     if(!own&&has('delete'))tools.append(b('删除','ac-btn danger',()=>apply('delete','删除',[u.id])))
    }
    if(!tools.childElementCount)tools.append(note('只读'));cell.append(tools);row.append(check,name,role,state,dateCell,cell);body.append(row)
   });
   if(!last.items.length)list.append(note('没有匹配的账号，请调整筛选条件。'));
   pages(pager,last,load)
  }
  async function load(index){
   var ticket=++revision;
   list.inert=true;actions.inert=true;bulk.inert=true;
   try{
    var result=await Promise.all([api.request(endpoint+'?'+query()+'&page='+index),api.request('/api/admin/overview/')]);
    if(ticket!==revision)return;
    last=result[0];page=last.page;var overview=result[1];
    stats.replaceChildren();
    [['可管理用户',overview.users],['有效管理员',overview.administrators],['资源条目',overview.resources]].forEach(function(item){
     var metric=n('div');metric.append(n('span','',item[0]),n('strong','num',item[1]));stats.append(metric)
    });
    notice.hidden=true;render();loaded=true
   }catch(e){if(ticket===revision){if(!loaded)throw e;list.replaceChildren(statusError(e.message));pager.replaceChildren();bulk.hidden=true;actions.replaceChildren()}}
   finally{if(ticket===revision){list.inert=false;actions.inert=false;bulk.inert=false}}
  }
  await load(1)
 }
 function iconField(selected){
  var labels={home:'首页',guide:'指南',feedback:'反馈',addins:'加载项',skills:'Skill',tools:'效率工具',theme:'夜间',music:'音乐',admin:'管理'};
  var wrap=n('div','admin-field'),label=n('span','admin-icon-label','图标'),value=n('input');
  var picker=n('details','admin-icon-picker'),summary=n('summary','admin-icon-current'),options=n('div','admin-icon-options');
  label.id='admin-icon-label';
  summary.id='admin-icon-current';
  summary.setAttribute('aria-labelledby',label.id+' '+summary.id);
  value.type='hidden';
  controls.icon=value;
  function choose(key){
   value.value=key;
   summary.replaceChildren(n('span','',labels[key]||key),icon(key));
   Array.from(options.children).forEach(function(option){option.setAttribute('aria-pressed',String(option.dataset.icon===key))});
  }
  Object.keys(D.icons).forEach(function(key){
   var option=b(labels[key]||key,'admin-icon-option',function(){choose(key);picker.open=false;summary.focus()});
   option.dataset.icon=key;
   option.appendChild(icon(key));
   options.appendChild(option);
  });
  picker.append(summary,options);
  picker.addEventListener('keydown',function(e){if(picker.open&&e.key==='Escape'){e.preventDefault();e.stopPropagation();picker.open=false;summary.focus()}});
  picker.addEventListener('focusout',function(e){if(!picker.contains(e.relatedTarget))picker.open=false});
  choose(selected);
  wrap.append(label,picker,value);
  fields.appendChild(wrap);
 }
 function categoryEditor(item){
  editor(item?'修改分类':'新增分类',function(){
   field('分类标识','id',item?item.id:'',{required:true,readonly:!!item,hint:'使用小写字母、数字或连字符，创建后保持不变。'});
   field('分类名称','name',item?item.name:'',{required:true});
   field('简短说明','caption',item?item.caption:'');
   iconField(item?item.icon:'tools');
   field('排序（数字小的在前）','position',item?item.position:10,{type:'number'});
   if(!item||!['addins','skills','tools'].includes(item.id)){
    field('显示在顶部导航','show_in_nav',!!item?.show_in_nav,{type:'checkbox',hint:'仅公开分类生效。排序与侧栏一致，两个入口可分别设置。'});
   }
   field('公开显示','visible',item?item.visible:true,{type:'checkbox',hint:item&&item.protected?'内置加载项分类须保留公开。':''});
  },async function(data){
   var result=await api.request('/api/admin/categories/'+(item?item.id+'/':''),{method:item?'PATCH':'POST',data:data});
   reloadCategory(result.item.id);
  });
 }
 function resourceEditor(item,categories,initialCategory){
  function mediaEditor(box,slug,guide){
   const apiPath='/api/admin/resources/'+slug+'/media/'+guide+'/';
   const group=n('details','media-editor'),list=n('div'),pick=n('input'),status=note('');
   let loaded=false,running=false,replace='';
   function choose(id){replace=id;pick.multiple=!id;pick.click()}
   pick.type='file';pick.hidden=true;pick.accept='.mp4,.webm,.gif,.png,.jpg,.jpeg,.webp';
   const add=b('上传视频或实操图','ac-btn',()=>choose(''));
   group.append(n('summary','','案例素材 · 上传、排序与替换'),note('支持 MP4、WebM、GIF、PNG、JPG 和 WebP。第一项用于卡片预览，变更立即生效。'),list,add,pick,status);
   box.append(group);
   function render(items){
    list.replaceChildren();
    const resource=[...(D.products||[]),...(D.catalog||[])].find(r=>r.id===slug);
    const live=resource?.guides.find(g=>g.id===guide);
    if(live){
     const local=(live.tutorials||[]).filter(m=>!m.src.startsWith('/media/submission-tutorials/'));
     live.tutorials=items.map(m=>({kind:/\.(webm|mp4)$/i.test(m.name)?'video':'image',src:'/media/submission-tutorials/'+m.id,alt:live.title})).concat(local);
    }
    const order=items.map(x=>x.id);
    items.forEach(({name,id},i)=>{
     function move(j){
      const next=order.slice();[next[j],next[i]]=[next[i],next[j]];
      submit([{method:'PATCH',data:{order:next}}]);
     }
     const line=n('div','admin-row-actions'),up=b('↑','ac-btn',()=>move(i-1)),down=b('↓','ac-btn',()=>move(i+1));
     up.disabled=!i;down.disabled=i===items.length-1;
     line.append(n('span','',name),up,down,b('替换','ac-btn',()=>choose(id)),b('移除','ac-btn',()=>{
      if(win.confirm('移除素材「'+name+'」？'))submit([{method:'DELETE',data:{id}}]);
     }));list.append(line);
    });
   }
   async function submit(requests){
    if(running)return;
    running=true;add.disabled=list.inert=true;status.textContent='加载中…';
    try{
     for(const options of requests)render((await api.request(apiPath,options)).items);
     loaded=true;status.textContent=requests[0].method?'已保存':'';
    }catch(e){status.textContent=e.message;loaded=false}
    finally{running=false;add.disabled=list.inert=false}
   }
   group.ontoggle=()=>{if(group.open&&!loaded)submit([{}])};
   pick.onchange=()=>{
    const requests=Array.from(pick.files,file=>{
     const form=new win.FormData();form.append('file',file);if(replace)form.append('replace',replace);
     return {method:'POST',form,progress:p=>{status.textContent=file.name+' · '+Math.round(100*p)+'%'}};
    });
    if(requests.length)submit(requests);pick.value='';
   };
  }
  var guideEditor;
  editor(item?'修改资源与功能':'新增资源',function(){
   var basic=n('div','admin-editor-grid');fields.appendChild(basic);
   field('资源标识','id',item?item.id:'',{required:true,readonly:!!item},basic);field('所属分类','category',item?item.category:initialCategory,{options:categories.map(function(c){return[c.id,c.name]}),readonly:!!(item&&item.builtin)},basic);
   field('资源名称','name',item?item.name:'',{required:true},basic);field('版本','version',item?item.version:'1.0.0',{required:true,readonly:!!(item&&item.builtin),hint:item&&item.builtin?'当前附件版本在下载设置或更新附件中维护。':'填写三段版本号，例如 1.0.1。'},basic);
   field('一句话介绍','summary',item?(item.summary||item.tagline):'',{required:true});field('详细介绍','purpose',item?item.purpose:'',{type:'textarea',required:true});
   var meta=n('div','admin-editor-grid');fields.appendChild(meta);field('提供者','author',item?item.author:'',{},meta);field('许可说明','license',item?item.license:'',{},meta);field('排序','position',item?item.position:10,{type:'number'},meta);field('公开显示','visible',item?item.visible:true,{type:'checkbox',hint:item&&item.builtin?'内置加载项须保留公开。':''},meta);
   var guides=item?item.guides:[{title:'开始使用',summary:'简要说明操作方式。',steps:['下载资源并查看附带说明。'],note:''}];
   guideEditor=createCabinGuideEditor(doc,fields,guides,T,'admin-edit-guide',function(g,box){
    if(item&&g.id)mediaEditor(box,item.id,g.id);
    if(g.tutorial_directory){
     var directory=note(T.tutorial_directory_label);
     directory.append(n('br'),n('code','admin-tutorial-directory',g.tutorial_directory));
     box.append(directory);
    }else box.append(note(T.tutorial_directory_after_save));
   });
  },async function(data){data.guides=guideEditor.read();await api.request('/api/admin/resources/'+(item?item.id+'/':''),{method:item?'PATCH':'POST',data:data});reloadCategory(data.category||item.category)});
 }
 async function navigationSettings(container,categories){
  var endpoint='/api/admin/navigation-pane/',result=await api.request(endpoint),hidden=new Set(result.hidden),
      card=n('section','admin-card'),form=n('form'),fields=n('div','navigation-switches'),
      status=n('p','admin-form-result'),save=b('保存侧栏设置','auth-button');
  var titles={addins:T.nav_addins,skills:T.nav_skills,tools:T.nav_tools};
  function option(key,title){
   var label=n('label','navigation-switch'),check=n('input');
   check.type='checkbox';check.name='visible';check.value=key;check.checked=!hidden.has(key);
   label.append(check,n('span','',title));fields.append(label);
  }
  option('welcome',T.nav_welcome);
  categories.forEach(function(category){
   var builtin=Object.hasOwn(titles,category.id);
   option(builtin?category.id:'category/'+category.id,builtin?titles[category.id]:category.name);
  });
  [['learning',T.nav_learning],['upload',T.nav_upload],['team',T.nav_team],['links',T.nav_links],
   ['feedback',T.nav_feedback]].forEach(function(page){option(page[0],page[1])});
  status.setAttribute('role','status');save.type='submit';
  form.append(fields,save,status);
  card.append(n('h3','','侧栏显示'),note('勾选要在左侧显示的页面和资源分类。'),form);
  container.append(card);
  form.addEventListener('submit',async function(event){
   event.preventDefault();save.disabled=true;
   var selection=[...form.querySelectorAll('input:not(:checked)')].map(function(input){return input.value});
   try{await api.request(endpoint,{method:'PATCH',data:{hidden:selection}});reload()}
   catch(error){status.textContent=error.message;save.disabled=false}
  });
  await webDirectorySettings(container);
 }
 async function webDirectorySettings(container){
  var endpoint='/api/admin/web-directory/', data=await api.request(endpoint), saving=false;
  var card=n('section','admin-card'), toolbar=n('div','admin-toolbar'), list=n('div','admin-directory');
  var open=a('打开网址导航','#links','button'), add=b('新增分组','auth-button',function(){editGroup()});
  toolbar.append(n('h3','','网址导航'),open,add);card.append(toolbar,list);container.append(card);

  async function save(change){
   if(saving)throw new Error('请等待当前保存完成');
   var groups=structuredClone(data.groups);
   change(groups);
   saving=true;
   try{
    data=await api.request(endpoint,{method:'PATCH',data:{groups:groups,revision:data.revision}});
    api.directory.apply(data);render();notify('网址导航已保存');
   }finally{saving=false}
  }
  async function saveAction(change){
   try{await save(change)}catch(error){notify(error.message)}
  }
  function editGroup(index){
   var group=data.groups[index];
   editor(group?'编辑分组':'新增分组',function(){
    field('分组名称','name',group?.name||'',{required:true,maxLength:60});
   },function(values){
    return save(function(groups){
     if(group)groups[index].name=values.name;
     else groups.push({name:values.name,links:[]});
    });
   });
  }
  function editLink(groupIndex,linkIndex){
   var entry=data.groups[groupIndex].links[linkIndex];
   editor(entry?'编辑网址':'新增网址',function(){
    field('网站名称','name',entry?.name||'',{required:true,maxLength:80});
    field('网址','url',entry?.url||'',{required:true,maxLength:2000});
    field('短字徽章（选填，1–2 个字符）','badge',entry?.badge||'',{maxLength:4});
    field('说明','description',entry?.description||'',{required:true,maxLength:160});
    field('所属分组','group',String(groupIndex),{options:data.groups.map(function(group,index){
     return [String(index),group.name];
    })});
   },function(values){
    var target=Number(values.group), details={name:values.name,description:values.description,url:values.url,badge:values.badge};
    return save(function(groups){
     if(entry&&target===groupIndex){groups[groupIndex].links[linkIndex]=details;return}
     if(entry)groups[groupIndex].links.splice(linkIndex,1);
     groups[target].links.push(details);
    });
   });
  }
  function orderButtons(getItems,index,length,label){
   return [-1,1].map(function(direction){
    var destination=index+direction, text=direction<0?'上移':'下移';
    var control=b(direction<0?'↑':'↓','button btn sm',function(){
     saveAction(function(groups){
      var items=getItems(groups);
      [items[index],items[destination]]=[items[destination],items[index]];
     });
    });
    control.title=text+' '+label;control.setAttribute('aria-label',control.title);
    control.disabled=destination<0||destination>=length;
    return control;
   });
  }
  function render(){
   list.replaceChildren();
   if(!data.groups.length)list.append(note('暂无分组，可先新增一个分组。'));
   data.groups.forEach(function(group,groupIndex){
    var panel=n('section','admin-directory-group'), head=n('div','admin-directory-head');
    var controls=n('div','admin-row-actions');
    controls.append(...orderButtons(function(groups){return groups},groupIndex,data.groups.length,group.name),
     b('修改分组','button btn sm',function(){editGroup(groupIndex)}),
     b('新增网址','button btn sm',function(){editLink(groupIndex)}),
     b('删除分组','admin-link-button danger',function(){
      if(win.confirm('删除「'+group.name+'」及其中的 '+group.links.length+' 个网址？'))
       saveAction(function(groups){groups.splice(groupIndex,1)});
     }));
    head.append(n('h4','',group.name),controls);panel.append(head);
    if(!group.links.length)panel.append(note('此分组暂无网址。'));
    group.links.forEach(function(entry,index){
     var row=n('div','admin-directory-link'), details=n('div'), actions=n('div','admin-row-actions');
     var target=a(entry.url,entry.url);target.target='_blank';target.rel='noopener noreferrer';
     details.append(n('strong','',entry.name),target);
     if(entry.description)details.append(n('small','',entry.description));
     actions.append(...orderButtons(function(groups){return groups[groupIndex].links},index,group.links.length,entry.name),
      b('编辑','button btn sm',function(){editLink(groupIndex,index)}),
      b('删除','admin-link-button danger',function(){
       if(win.confirm('删除网址「'+entry.name+'」？'))
        saveAction(function(groups){groups[groupIndex].links.splice(index,1)});
      }));
     row.append(details,actions);panel.append(row);
    });
    list.append(panel);
   });
  }
  render();
 }
 function brandPicker(){
  const section=n('section','admin-card brand-picker'),toolbar=n('div','admin-toolbar'),title=n('h3','','品牌图标样式');
  title.id='brand-picker-title';
  toolbar.append(title,n('span','brand-autosave','选择后自动保存，全站生效'));
  const choices=n('div','brand-choices');
  choices.setAttribute('role','group');
  choices.setAttribute('aria-labelledby',title.id);
  const designs=[['axis','星枢双轴','Celestial Axis Core'],['ribbon','莫比乌斯轴环','Infinity Axis Ribbon'],['prism','棱晶轴心','Faceted Axis Prism']];
  for(const [kind,name,english] of designs){
   const choice=b('','brand-choice',async()=>{
    if(brand.saving||kind===D.site.brand_icon)return;
    brand.saving=true;
    choices.setAttribute('aria-busy','true');
    for(const item of choices.children)item.setAttribute('aria-disabled','true');
    try{
     const saved=await api.request('/api/admin/brand-icon/',{method:'PATCH',data:{brand_icon:kind}});
     brand.apply(saved.brand_icon);
     notify('品牌图标已切换为「'+name+'」');
     brand.publish?.(saved.brand_icon);
    }catch(error){notify('图标保存失败，'+error.message)}
    finally{
     brand.saving=false;
     choices.removeAttribute('aria-busy');
     for(const item of choices.children)item.removeAttribute('aria-disabled');
    }
   });
   choice.dataset.iconChoice=kind;
   choice.setAttribute('aria-pressed',String(D.site.brand_icon===kind));
   const mark=n('span','brand-sample'),copy=n('span','brand-design');
   mark.innerHTML=cabinBrandSVG(kind,'fx-sample-'+kind);
   copy.append(n('strong','',name),n('small','',english));
   const check=n('span','brand-check');
   check.setAttribute('aria-hidden','true');
   choice.append(mark,copy,check);
   choices.append(choice);
  }
  section.append(toolbar,choices);
  return section;
 }
 function projectShortcutSettings(){
  const section=n("section","admin-card"),endpoint="/api/admin/project-shortcuts/";
  const list=n("div","pm-shortcuts"),models=n("div","pm-presets"),fields={},areas={};
  const status=note("正在读取配置…"),modelStatus=note(""),controls=[];
  let editable=false,reserved=[];
  function group(title,box,message,reset,save,label){
   const toolbar=n("div","admin-toolbar"),restore=b("恢复默认","button btn sm",reset),submit=b(label,"button btn primary sm",save);
   controls.push(restore,submit);toolbar.append(n("h3","",title),restore,submit);
   message.setAttribute("role","status");section.append(toolbar,box,message);
  }
  function lock(loading){
   for(const item of controls)item.disabled=loading||!editable;
  }
  async function persist(data,message){
   if(!editable)return;
   lock(true);message.textContent="正在保存…";
   try{
    await api.request(endpoint,{method:"POST",data});
    message.textContent="已保存，下次打开导图时生效。";notify("导图设置已保存");
   }catch(err){message.textContent=err.message}
   finally{lock(false)}
  }
  function record(e,input){
   if(!editable||e.isComposing||e.key==="Escape"||e.key==="Tab"&&(e.shiftKey||!input.dataset.record))return;
   if(["Control","Alt","Shift","Meta"].includes(e.key))return;
   e.preventDefault();e.stopPropagation();
   const base=e.key==="+"?"=":e.key.length===1?e.key.toUpperCase():e.key;
   const key=(e.ctrlKey||e.metaKey?"Ctrl+":"")+(e.altKey?"Alt+":"")+(e.shiftKey&&e.key!=="+"?"Shift+":"")+base;
   if(reserved.includes(key)||!/^(?:[A-Z0-9=-]|F(?:[1-9]|1[0-2])|Tab|Enter|Insert|Delete|Backspace)$/.test(base)){
    status.textContent="请换一个可用按键，空格和浏览器常用快捷键已保留。";return;
   }
   if(Object.values(fields).flat().some(f=>f!==input&&f.value===key)){
    status.textContent=key+" 已占用，请先清空原来的键位。";return;
   }
   input.value=key;delete input.dataset.record;
   status.textContent="已录入 "+key+"，请保存后生效。";
  }
  function fill(data){for(const [key,pair] of Object.entries(fields))pair.forEach((f,i)=>f.value=data[key][i])}
  function presets(data){for(const [key,area] of Object.entries(areas))area.value=data[key].join("\n")}
  async function submitKeys(){
   const data=Object.fromEntries(Object.entries(fields).map(([k,pair])=>[k,pair.map(f=>f.value)]));
   if(Object.values(data).some(pair=>!pair[0])){status.textContent="每个操作都需要主快捷键。";return}
   await persist(data,status);
  }
  function submitModels(){
   const pairs=Object.entries(areas).map(([key,area])=>[key,area.value.split(/[\s,，]+/).filter(Boolean)]);
   persist({presets:Object.fromEntries(pairs)},modelStatus);
  }
  section.append(status);
  api.request(endpoint).then(data=>{
   section.replaceChildren();editable=data.editable;reserved=data.reserved;
   section.append(note(editable?"点击键位后直接按键，先清空可交换键位。Esc 和 Shift + Tab 保留用于导航。":"仅超级管理员可修改，当前为只读。"));
   const limitBox=n("div","pm-presets"),limitLabel=n("label","","单份节点附件上限（MiB）"),
    limit=n("input","pm-key-input"),limitNote=note("");
   limit.type="number";limit.id="pm-attachment-limit";limit.min="1";limit.step="1";limit.required=true;
   limit.max=String(data.attachment_max);limit.value=String(data.attachment_mib);
   limitLabel.append(limit);limitBox.append(limitLabel);controls.push(limit);
   const limitHint="范围 1–"+limit.max+" MiB。每节点最多 5 份，每份正文最多 3 万字。仅影响新上传的原件，产出文件上限仍为 10 MiB。";
   limitNote.textContent=limitHint;
   group("项目集成管理（内测中） · 节点附件",limitBox,limitNote,()=>{
    limit.value=String(data.attachment_default);limitNote.textContent="已载入默认值，请保存后生效。";
   },async()=>{
    if(!limit.reportValidity())return;
    await persist({attachment_mib:limit.valueAsNumber},limitNote);
   },"保存附件上限");
   group("项目集成管理（内测中） · 导图快捷键",list,status,()=>{fill(data.defaults);status.textContent="已载入默认值，请保存后生效。"},submitKeys,"保存快捷键");
   for(const title of ["操作","主快捷键","备用快捷键"])list.append(n("strong","",title));
   for(const [key,label] of Object.entries(data.labels)){
    list.append(n("span","",label));fields[key]=[];
    for(let i=0;i<2;i++){
     const box=n("div","pm-key-box"),input=n("input","pm-key-input");
     input.id="pm-key-"+key+(i?"-alt":"");input.readOnly=true;input.placeholder=i?"可选":"点击后按键";
     input.setAttribute("aria-label",label+(i?"备用快捷键":"主快捷键"));
     input.onpointerdown=()=>{input.dataset.record="1"};
     input.onblur=()=>{delete input.dataset.record};input.onkeydown=e=>record(e,input);
     const clear=b("×","pm-key-clear",()=>{input.value="";input.focus();status.textContent="请保存后生效。"});
     clear.setAttribute("aria-label","清空"+input.getAttribute("aria-label"));clear.hidden=!editable;
     fields[key].push(input);box.append(input,clear);list.append(box);controls.push(input,clear);
    }
   }
   group("常用模型预设",models,modelStatus,()=>{presets(data.model_defaults);modelStatus.textContent="已载入默认值，请保存后生效。"},submitModels,"保存模型预设");
   for(const [id,name] of Object.entries(data.vendors)){
    const label=n("label","",name),area=n("textarea","pm-key-input");
    area.rows=3;area.spellcheck=false;area.id="pm-preset-"+id;
    label.append(area);models.append(label);areas[id]=area;controls.push(area);
   }
   status.textContent="";fill(data.shortcuts);presets(data.presets);lock(false);
   modelStatus.textContent=editable?"每行填写一个模型 ID，首行作为新任务的默认模型。请勿填写 API Key。":"仅超级管理员可修改。";
  }).catch(err=>{status.textContent=err.message});
  return section;
 }
 async function welcomePage(container){
  const version=brand.version;
  var endpoint='/api/admin/welcome-downloads/',
      groups=[['addins','WPS 加载项'],['skills','Skill 文件'],['tools','效率工具']],
      results=await Promise.all([api.request(endpoint),has('resources')?api.request('/api/admin/resources/'):
       {items:D.products.concat(D.catalog||[])}]),
      resources=results[1].items,card=n('section','admin-card'),head=n('div','admin-toolbar'),list=n('div','admin-resource-list');
  if(!brand.saving&&version===brand.version)brand.apply(results[0].brand_icon);
  container.append(brandPicker(),projectShortcutSettings());
  var sources=[['','独立下载项']].concat(resources.map(function(resource){return [resource.id,resource.name]}));
  async function refresh(){
   var result=await api.request(endpoint);
   var publicData=await api.bootstrap();
   if(publicData)D.welcome_downloads=publicData.public.welcome_downloads;
   render(result.items);
   if(motion)motion.enter(list);
  }
  function edit(item){
   editor(item?'编辑首页下载项':'新增首页下载项',function(){
    const choices=item?.resource_slug&&!sources.some(([id])=>id===item.resource_slug)?
     sources.concat([[item.resource_slug,item.resource_slug]]):sources;
    field('关联资源','resource_slug',item?item.resource_slug:'',{options:choices,hint:'关联后，留空的名称、简介和下载地址会沿用该资源。'});
    field('分类','category',item?item.category:'tools',{options:groups});
    field('名称','name',item?item.name:'',{hint:'独立下载项必须填写名称。'});
    field('简介','summary',item?item.summary:'',{type:'textarea',hint:'独立下载项必须填写简介。'});
    field('直接下载地址','download_url',item?item.download_url:'',{hint:'可填写单独的 HTTPS 地址，留空时沿用关联资源。'});
    field('百度网盘地址','baidu_download_url',item?item.baidu_download_url:'',{hint:'留空时沿用关联资源的百度网盘。'});
    field('排序','position',item?item.position:10,{type:'number'});
    field('公开显示','visible',item?item.visible:true,{type:'checkbox'});
   },async function(data){
    await api.request(endpoint+(item?item.id+'/':''),{method:item?'PATCH':'POST',data:data});
    await refresh();
    notify('首页下载项已保存');
   });
  }
  function render(items){
   list.replaceChildren();
   if(!items.length)list.appendChild(note('暂无下载项。'));
   items.forEach(function(item){
    var source=resources.find(function(p){return p.id===item.resource_slug}),
        name=item.name||(source&&source.name)||item.resource_slug,
        group=groups.find(function(entry){return entry[0]===item.category}),
        row=n('article','admin-resource-row'),info=n('div'),actions=n('div','admin-row-actions'),
        heading=n('h4'),badges=cabinPolicyBadges(doc,item);
    heading.append(name,' ',badges);
    info.append(heading,n('p','',item.summary||(source&&(source.summary||source.tagline))||''),
                n('small','',group[1]+' · 排序 '+item.position+' · '+(item.visible?'已启用':'隐藏')));
    if(has('resources')&&item.resource_slug&&!source)info.appendChild(note('关联资源已删除，可重新选择。'));
    actions.append(b('编辑','button',function(){edit(item)}),
    b('下载设置','button',function(event){editPolicy(event.currentTarget,'welcome',item.id,name,false,function(saved){cabinPolicyBadges(doc,saved,badges)})}),
    b('可见度设置','button',function(event){editPolicy(event.currentTarget,'welcome',item.id,name,true,function(saved){cabinPolicyBadges(doc,saved,badges)})}),
    b('删除','admin-link-button danger',async function(){
     if(!win.confirm('确认从欢迎页删除“'+name+'”？'))return;
     try{await api.request(endpoint+item.id+'/',{method:'DELETE'});await refresh();notify('首页下载项已删除')}catch(e){notify(e.message)}
    }));
    row.append(info,actions);list.appendChild(row);
   });
  }
  head.append(n('h3','','下载资源'),b('新增下载项','auth-button',function(){edit(null)}));
  card.append(head,note('这里管理欢迎页展示的条目。关联资源需要在导航窗格中公开。'),list);
  render(results[0].items);
  container.appendChild(card);
 }
 async function reviewPage(container,initialStatus){
  var statuses={pending:'待审核',approved:'已通过',rejected:'未通过'}, endpoint='/api/admin/uploads/',
      card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),filter=n('select'),list=n('div','submission-list'),
      bulkBar=n('div','submission-bulk-bar'),pager=n('div','submission-pages'),counter=n('span'),page=1,sequence=0,
      selected=new Set(),currentItems=[],busy=false;
  filter.setAttribute('aria-label',T.admin_review_filter);
  Object.keys(statuses).forEach(function(key){filter.add(new Option(statuses[key],key))});
  filter.value=Object.hasOwn(statuses,initialStatus)?initialStatus:'pending';
  var selectAllLabel=n('label'),selectAllBox=n('input'),bulkClearBtn=b('批量清除','admin-link-button danger',function(){
   var picked=currentItems.filter(function(item){return selected.has(item.id)});
   if(picked.length)clearItems(picked);
  }),bulkCount=n('span','submission-bulk-count');
  selectAllBox.type='checkbox';selectAllBox.setAttribute('aria-label','全选本页投稿');
  selectAllLabel.append(selectAllBox,' 全选本页');
  bulkBar.append(selectAllLabel,bulkClearBtn,bulkCount);bulkBar.hidden=true;
  function syncBulk(){
   var hit=currentItems.filter(function(item){return selected.has(item.id)}).length;
   bulkBar.hidden=!currentItems.length;
   selectAllBox.checked=!!currentItems.length&&hit===currentItems.length;
   selectAllBox.indeterminate=hit>0&&hit<currentItems.length;
   selectAllBox.disabled=busy;
   bulkClearBtn.disabled=busy||!hit;
   bulkCount.textContent='已选 '+hit+' 项';
  }
  selectAllBox.addEventListener('change',function(){
   currentItems.forEach(function(item){if(selectAllBox.checked)selected.add(item.id);else selected.delete(item.id)});
   list.querySelectorAll('.submission-row-check').forEach(function(cb){cb.checked=selectAllBox.checked});
   syncBulk();
  });
  async function clearItems(items){
   if(busy||!items.length)return;
   var isApproved=filter.value==='approved';
   var prompt=items.length===1
    ?(isApproved?'确认从审核列表清除已通过投稿「'+items[0].title+'」的审核记录？\n\n仅隐藏该审核记录，不影响已发布的公开资源与下载。':'确认彻底删除投稿「'+items[0].title+'」的记录与送审文件？此操作不可撤销。')
    :(isApproved?'确认批量清除选中的 '+items.length+' 条已通过投稿记录？\n\n仅从审核列表隐藏记录，不影响已发布的公开资源与下载。':'确认批量彻底删除选中的 '+items.length+' 条投稿记录及送审文件？此操作不可撤销。');
   if(!win.confirm(prompt))return;
   busy=true;syncBulk();
   try{
    if(items.length===1){
     var single=await api.request(endpoint+items[0].id+'/',{method:'DELETE'});
     notify(single.message||'已清除投稿记录');
    }else{
     var batch=await api.request(endpoint+'clear/',{method:'POST',data:{ids:items.map(function(x){return x.id})}});
     notify('已清除 '+batch.cleared+' 条投稿记录');
    }
    selected.clear();
    await load(page>1&&items.length>=currentItems.length?page-1:page);
   }catch(error){notify(error.message)}
   finally{busy=false;syncBulk()}
  }
  function decide(item,status){
   var rejected=status==='rejected';
   editor((rejected?'拒绝投稿 · ':'通过并发布 · ')+item.title,function(){
    field(rejected?'拒绝原因':'审核说明（可选）','review_note','',{
     type:'textarea',required:rejected,maxLength:400,
     hint:rejected?'投稿者会在「我的投稿」看到原因。':'通过后，文件会公开到投稿所在分类。',
    });
   },async function(values){
    try{
     await api.request(endpoint+item.id+'/',{method:'PATCH',data:{status:status,review_note:values.review_note}});
    }catch(error){
     if(error.status!==409)throw error;
     notify(error.message);
     await load(1);
     return;
    }
    win.history.replaceState(null,'','#admin/uploads/'+status);
    reload();
   });
  }
  function render(data){
   list.replaceChildren();
   currentItems=data.items||[];
   selected.clear();
   currentItems.forEach(function(item){
    var row=n('article','submission-row'),heading=n('div','submission-heading'),
        headingMain=n('div','submission-heading-main'),cb=n('input','submission-row-check'),
        actions=n('div','admin-row-actions'),file=a(T.admin_review_file,item.review_download,'button');
    cb.type='checkbox';cb.setAttribute('aria-label','选择 '+item.title);
    cb.addEventListener('change',function(){if(cb.checked)selected.add(item.id);else selected.delete(item.id);syncBulk()});
    file.target='_blank';file.rel='noopener noreferrer';
    headingMain.append(cb,n('h3','',item.title));
    heading.append(headingMain,n('span','submission-badge '+item.status,item.status_label));
    const byline=n('p','admin-hint');
    byline.append(cabinPerson(item,doc),' · '+item.category+' · '+date(item.created_at));
    row.append(heading,byline,
     n('p','submission-note',item.description),n('p','admin-hint',item.filename+' · '+cabinFileSize(item.size)+(item.version?' · '+item.version:'')));
    actions.appendChild(file);
    if(item.status==='pending'){
     actions.append(b(T.admin_approve,'auth-button',function(){decide(item,'approved')}),
                    b(T.admin_reject,'admin-link-button danger',function(){decide(item,'rejected')}));
    }else{
     if(item.review_note)row.append(n('p','submission-note','审核说明：'+item.review_note));
     if(item.published_slug)actions.append(a('查看公开资源 ↗','#guide/'+item.published_slug+'/overview','button'));
    }
    actions.append(b('清除记录','admin-link-button danger',function(){clearItems([item])}));
    row.appendChild(actions);list.appendChild(row);
   });
   if(!currentItems.length)list.append(note('暂无'+statuses[filter.value]+'的投稿。'));
   page=data.page;
   counter.textContent=page+' / '+data.pages;
   prev.disabled=page<=1;
   next.disabled=page>=data.pages;
   pager.hidden=data.pages===1;
   syncBulk();
  }
  async function load(number){
   var ticket=++sequence;
   try{
    var data=await api.request(endpoint+'?status='+filter.value+'&page='+number);
    if(ticket===sequence)render(data);
   }catch(error){
    if(ticket===sequence){currentItems=[];selected.clear();syncBulk();list.replaceChildren(statusError(error.message));pager.hidden=true}
   }
  }
  var prev=b('上一页','button btn sm',function(){load(page-1)}),
      next=b('下一页','button btn sm',function(){load(page+1)});
  pager.append(prev,counter,next);pager.hidden=true;
  filter.addEventListener('change',function(){load(1)});
  var lead=n('div','admin-toolbar-lead');
  lead.append(n('h3','','用户投稿审核'));
  if(api.getUser().is_superuser||api.getUser().permissions?.includes('invoice_review'))
   lead.append(a('发票投稿审核 ↗','#admin/invoices/approval','button btn sm'));
  toolbar.append(lead,filter);
  card.append(toolbar,bulkBar,list,pager);
  container.append(card);
  await load(1);
 }
 async function reviewSharedFiles(container){
  var endpoint='/api/admin/shared-uploads/', card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),
      bulkBar=n('div','submission-bulk-bar'),list=n('div','submission-list'),filter=n('select'),revision=0,
      selected=new Map(),currentItems=[],busy=false;
  filter.setAttribute('aria-label','资料与演示文件审核状态');
  [['pending','待审核'],['approved','已通过'],['rejected','未通过']].forEach(function(item){
   filter.add(new Option(item[1],item[0]));
  });
  var selectAllLabel=n('label'),selectAllBox=n('input'),bulkClearBtn=b('批量清除','admin-link-button danger',function(){
   var picked=currentItems.filter(function(item){return selected.has(item.kind+':'+item.id)});
   if(picked.length)clearItems(picked);
  }),bulkCount=n('span','submission-bulk-count');
  selectAllBox.type='checkbox';selectAllBox.setAttribute('aria-label','全选本页送审文件');
  selectAllLabel.append(selectAllBox,' 全选本页');
  bulkBar.append(selectAllLabel,bulkClearBtn,bulkCount);bulkBar.hidden=true;
  function syncBulk(){
   var hit=currentItems.filter(function(item){return selected.has(item.kind+':'+item.id)}).length;
   bulkBar.hidden=!currentItems.length;
   selectAllBox.checked=!!currentItems.length&&hit===currentItems.length;
   selectAllBox.indeterminate=hit>0&&hit<currentItems.length;
   selectAllBox.disabled=busy;
   bulkClearBtn.disabled=busy||!hit;
   bulkCount.textContent='已选 '+hit+' 项';
  }
  selectAllBox.addEventListener('change',function(){
   currentItems.forEach(function(item){
    var key=item.kind+':'+item.id;
    if(selectAllBox.checked)selected.set(key,item);else selected.delete(key);
   });
   if(list.querySelectorAll)list.querySelectorAll('.submission-row-check').forEach(function(cb){cb.checked=selectAllBox.checked});
   syncBulk();
  });
  toolbar.append(n('h3','','资料与演示文件审核'),filter);
  card.append(toolbar,bulkBar,list);container.append(card);
  function showMsg(msg){if(typeof notify==='function')notify(msg)}
  function confirmAction(msg){return typeof win==='undefined'||!win.confirm?true:win.confirm(msg)}
  async function decide(item,status){
   if(status==='rejected'&&!confirmAction('拒绝共享文件“'+item.name+'”？'))return;
   try{
    var result=await api.request(endpoint+item.kind+'/'+item.id+'/',{method:'PATCH',data:{status:status}});
    showMsg(result.message);
    await load();
   }catch(error){showMsg(error.message)}
  }
  async function clearItems(items){
   if(busy||!items.length)return;
   var isApproved=filter.value==='approved';
   var prompt=items.length===1
    ?(isApproved?'确认从审核列表清除已通过文件「'+items[0].name+'」的审核记录？仅隐藏记录，不影响已发布文件。':'确认彻底删除「'+items[0].name+'」的记录与送审文件？此操作不可撤销。')
    :(isApproved?'确认批量清除选中的 '+items.length+' 条已通过审核记录？仅隐藏记录，不影响已发布文件。':'确认批量彻底删除选中的 '+items.length+' 条送审记录与文件？此操作不可撤销。');
   if(!confirmAction(prompt))return;
   busy=true;syncBulk();
   try{
    if(items.length===1){
     var single=await api.request(endpoint+items[0].kind+'/'+items[0].id+'/',{method:'DELETE'});
     showMsg(single.message||'已清除记录');
    }else{
     var batch=await api.request(endpoint+'clear/',{method:'POST',data:{items:items.map(function(x){return {kind:x.kind,id:x.id}})}});
     showMsg('已清除 '+batch.cleared+' 条记录');
    }
    selected.clear();
    await load();
   }catch(error){showMsg(error.message)}
   finally{busy=false;syncBulk()}
  }
  async function load(){
   var ticket=++revision;
   list.inert=true;
   try{
    var data=await api.request(endpoint+'?status='+filter.value);
    if(ticket!==revision)return;
    list.replaceChildren();
    currentItems=data.items||[];
    selected.clear();
    currentItems.forEach(function(item){
     var row=n('article','submission-row'),heading=n('div','submission-heading-main'),
         cb=n('input','submission-row-check'),actions=n('div','admin-row-actions');
     cb.type='checkbox';cb.setAttribute('aria-label','选择 '+item.name);
     cb.addEventListener('change',function(){
      var key=item.kind+':'+item.id;
      if(cb.checked)selected.set(key,item);else selected.delete(key);
      syncBulk();
     });
     var file=a('下载送审文件','/downloads/shared-review/'+item.kind+'/'+item.id,'button');
     actions.append(file);
     if(filter.value==='pending'){
      actions.append(b(T.admin_approve,'auth-button',function(){decide(item,'approved')}),
                     b(T.admin_reject,'admin-link-button danger',function(){decide(item,'rejected')}));
     }
     actions.append(b('清除记录','admin-link-button danger',function(){clearItems([item])}));
     heading.append(cb,n('h4','',item.name));
     const byline=n('p','admin-hint');
     if(item.person)byline.append(cabinPerson(item,doc),' · ');
     byline.append(item.location+' · '+date(item.created_at));
     row.append(heading,byline,actions);
     list.append(row);
    });
    if(!currentItems.length)list.append(note('当前没有符合筛选条件的文件。'));
    syncBulk();
   }catch(error){if(ticket===revision){currentItems=[];selected.clear();syncBulk();list.replaceChildren(statusError(error.message))}}
   finally{if(ticket===revision)list.inert=false}
  }
  filter.addEventListener('change',load);
  await load();
 }
 function setupMailHelp(){
  var help=doc.getElementById('mail-help-dialog'),content=doc.getElementById('mail-help-content');
  content.appendChild(n('p','','授权码是供网站通过SMTP发信使用的专用凭据，不是邮箱网页登录密码。请在邮箱官网完成下面的操作，再把授权码填回本页。'));
  var params=n('section','mail-help-section');params.appendChild(n('h3','','常用个人邮箱SMTP参数'));
  var tableWrap=n('div','mail-help-table-wrap'),table=n('table','mail-help-table'),head=n('thead'),row=n('tr'),body=n('tbody');
  var mailRows=[['QQ邮箱','smtp.qq.com','465','SSL/TLS'],['网易163','smtp.163.com','465','SSL/TLS'],['网易126','smtp.126.com','465','SSL/TLS']];
  var mailSort={key:'',direction:'asc'},mailMarks=[];
  function renderMailRows(){
   var ordered=mailRows.slice();
   if(mailSort.key!==''){
    var colIdx=Number(mailSort.key);
    ordered.sort(function(x,y){
     var cmp=x[colIdx].localeCompare(y[colIdx],'zh-CN',{numeric:true,sensitivity:'base'});
     return mailSort.direction==='desc'?-cmp:cmp;
    });
   }
   body.replaceChildren();
   ordered.forEach(function(values){var tr=n('tr');values.forEach(function(value,i){var td=n('td');td.appendChild(n(i===1?'code':'span','',value));tr.appendChild(td)});body.appendChild(tr)});
   syncSortMarks(mailMarks,mailSort);
  }
  ['邮箱','SMTP服务器','端口','连接加密方式'].forEach(function(t,idx){
   var th=n('th');th.scope='col';
   mailMarks.push(makeSortButton(th,t,String(idx),'asc',mailSort,function(key,dir){mailSort.key=key;mailSort.direction=dir;renderMailRows()}));
   row.appendChild(th);
  });
  head.appendChild(row);table.appendChild(head);table.appendChild(body);tableWrap.appendChild(table);renderMailRows();params.append(tableWrap,n('p','admin-hint','上表端口与加密方式配套使用：465选择SSL/TLS。SMTP登录账号填完整邮箱地址，邮箱授权码填客户端授权码；QQ邮箱还可按官网说明使用587与STARTTLS。'));content.appendChild(params);
  var providers=[{title:'QQ邮箱',steps:['登录QQ邮箱网页版，打开“设置”，查找账户或账号与安全中的客户端服务。','找到包含SMTP的服务入口，开启POP3/SMTP或IMAP/SMTP服务。','按照邮箱页面提示完成身份验证，生成授权码并妥善保存。','回到本页填写完整邮箱地址、SMTP服务器和授权码，参数以邮箱官网说明为准。'],url:'https://hiflow.tencent.com/document/applications/qq-mail/',label:'腾讯官方说明'},{title:'网易163 / 126邮箱',steps:['登录对应的网页版邮箱，在“设置”中进入“POP3/SMTP/IMAP”。','开启包含SMTP的客户端服务，或选择“新增授权密码”。','按提示验证身份后获取授权码；授权码可能只展示一次，请及时保存。','将授权码填到本页，服务器地址使用对应邮箱官方提供的SMTP地址。'],url:'https://help.mail.126.com/faqDetail.do?code=d7a5dc8471cd0c0e8b4b8f4f8e49998b374173cfe9171305fa1ce630d7f67ac286624f309a1a7089',label:'网易官方说明'}];
  providers.forEach(function(provider){var section=n('section','mail-help-section'),list=n('ol');section.appendChild(n('h3','',provider.title));provider.steps.forEach(function(step){list.appendChild(n('li','',step))});var link=a(provider.label+' ↗',provider.url);link.target='_blank';link.rel='noopener noreferrer';section.append(list,link);content.appendChild(section)});
  var final=n('section','mail-help-section');final.append(n('h3','','填写与保存'),n('p','admin-hint','SMTP登录账号通常是完整邮箱地址；SSL/TLS与STARTTLS须选择服务商支持的方式。其他邮箱请在官网查找SMTP、客户端授权码或应用专用密码说明。'),n('p','admin-hint','不同版本的邮箱界面名称可能有所变化，以官网当前页面为准。授权码遗失或失效时可重新生成；网页不回显已保存的授权码，留空保存会保留原值。'),n('p','admin-hint','启用注册邮箱验证后，验证码使用这里保存的邮箱发送。保存设置本身不会发送邮件。'));content.appendChild(final);
  ['mail-help-close','mail-help-done'].forEach(function(id){doc.getElementById(id).addEventListener('click',function(){help.close()})});
  help.addEventListener('click',function(e){if(e.target!==help)return;var r=help.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)help.close()});
 }
 setupMailHelp();
 async function musicSettingsPage(container){
  var endpoint='/api/admin/music/',defCard=n('section','admin-card admin-music-defaults'),
      card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),
      bulkBar=n('div','submission-bulk-bar admin-music-bulk'),list=n('div','admin-music-list'),
      selected=new Set(),busy=false;
  toolbar.append(n('h3','',T.audio_title),b('批量上传曲目','ac-btn',batchMusic),b(T.audio_track_add,'auth-button',function(){editTrack()}));
  card.append(toolbar,note('按住曲目左侧 ⋮⋮ 图标可直接上下拖拽调整默认播放顺序，首位启用的曲目将作为默认首播曲目。'),bulkBar,list);
  container.append(defCard,card);
  var result=await api.request(endpoint),items=result.items||[],defs=result.defaults||{background_volume:25,effects_volume:40,factory_background_volume:25,factory_effects_volume:40};
  var defForm=n('form','admin-music-defaults-form'),defGrid=n('div','admin-music-defaults-grid'),
      defStatus=note('');
  defCard.append(n('h3','','全站默认播放设置'),
   note('访客手动选择的播放方式、自动播放和音量会分别保留。浏览器限制自动播放时，首次点击或按键后起播。'),defForm);
  function volumeControl(labelText,key,initVal){
   var box=n('div','admin-music-vol-field'),head=n('div','admin-music-vol-head'),
       ctrl=n('div','admin-music-vol-controls'),range=n('input'),num=n('input'),unit=n('span','admin-music-vol-unit','%'),
       out=n('strong','num',initVal+'%');
   range.type='range';range.min='0';range.max='100';range.step='1';range.value=String(initVal);
   range.setAttribute('aria-label',labelText);range.setAttribute('data-default-range',key);
   num.type='number';num.min='0';num.max='100';num.step='1';num.value=String(initVal);num.className='ac-control';
   num.setAttribute('aria-label',labelText+'数值');num.setAttribute('data-default-num',key);
   function setVal(v){
    var clamped=Math.max(0,Math.min(100,Math.round(Number(v)||0)));
    range.value=String(clamped);num.value=String(clamped);out.textContent=clamped+'%';
   }
   range.oninput=()=>{setVal(range.value);queueSave(false)};
   range.onchange=()=>{setVal(range.value);queueSave(true)};
   num.oninput=()=>{
    if(num.value!==''&&num.validity.valid){setVal(num.value);queueSave(false)}
   };
   function finish(){setVal(num.value===''?range.value:num.value);queueSave(true)}
   num.onblur=finish;
   num.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();finish()}};
   head.append(n('span','',labelText),out);
   ctrl.append(range,num,unit);
   box.append(head,ctrl);
   return {el:box,get:()=>Number(range.value),set:setVal};
  }
  var bgVolCtrl=volumeControl('默认背景音乐音量','background_volume',defs.background_volume??25),
      fxVolCtrl=volumeControl('默认按钮音效大小','effects_volume',defs.effects_volume??40);
  const auto=n('input'),mode=n('select','ac-control'),autoLabel=n('label','admin-music-vol-field'),modeLabel=n('label','admin-music-vol-field','默认播放方式');
  auto.type='checkbox';auto.checked=defs.autoplay??true;
  autoLabel.append(n('span','','进入网站自动播放'),auto);autoLabel.classList.add('auto-play-field');
  for(const [value,text] of Object.entries({list:'列表循环',single:'单曲循环',shuffle:'随机播放',sequence:'顺序播放（播完停止）'})){
   const opt=n('option','',text);opt.value=value;mode.append(opt);
  }
  mode.value=defs.mode||'list';modeLabel.append(mode);
  defGrid.append(bgVolCtrl.el,fxVolCtrl.el,autoLabel,modeLabel);
  defStatus.setAttribute('role','status');defStatus.setAttribute('aria-live','polite');
  defForm.append(defGrid,defStatus);
  const snapshot=()=>({autoplay:auto.checked,mode:mode.value,background_volume:bgVolCtrl.get(),effects_volume:fxVolCtrl.get()});
  let committed=snapshot(),debounceTimer,inFlight=false,pending=false,saveTicket=0;
  function queueSave(immediate){
   ++saveTicket;
   pending=false;win.clearTimeout(debounceTimer);
   defStatus.classList.remove('admin-error');
   defStatus.textContent='正在保存…';
   if(immediate)saveDefaults();
   else debounceTimer=win.setTimeout(saveDefaults,300);
  }
  async function saveDefaults(){
   if(inFlight){pending=true;return}
   const data=snapshot(),ticket=saveTicket;
   if(Object.keys(data).every(key=>data[key]===committed[key])){
    defStatus.textContent='已自动保存（背景 '+data.background_volume+'% · 音效 '+data.effects_volume+'%）';
    return;
   }
   inFlight=true;
   try{
    const result=await api.request(endpoint+'defaults/',{method:'PATCH',data});
    defs=result.defaults;committed=defs;
    if(ticket===saveTicket)defStatus.textContent='已自动保存（背景 '+defs.background_volume+'% · 音效 '+defs.effects_volume+'%）';
    if(onMusicSync)onMusicSync(null,defs);
   }catch(error){
    if(ticket===saveTicket){
     auto.checked=committed.autoplay;mode.value=committed.mode;
     bgVolCtrl.set(committed.background_volume);fxVolCtrl.set(committed.effects_volume);
     defStatus.classList.add('admin-error');
     defStatus.textContent='自动保存失败，已恢复上次保存的设置。'+error.message;
    }
   }finally{
    inFlight=false;
    if(pending){pending=false;saveDefaults()}
   }
  }
  auto.onchange=mode.onchange=()=>queueSave(true);
  defForm.onsubmit=e=>{e.preventDefault();queueSave(true)};
  function trackPath(track){return endpoint+track.id+'/'}
  function applyMusicUpdate(res,message,animate){
   if(res&&Array.isArray(res.items)){
    items=res.items;
    var validIds=new Set(items.map(function(t){return t.id}));
    Array.from(selected).forEach(function(id){if(!validIds.has(id))selected.delete(id)});
   }
   renderTracks();
   if(animate&&motion&&motion.enter)motion.enter(list);
   if(onMusicSync&&res)onMusicSync(Array.isArray(res.public_tracks)?res.public_tracks:null,res.defaults||null);
   if(message)notify(message);
  }
  function batchMusic(){
   const d=n('dialog','admin-editor music-batch'),pick=n('input'),queue=n('div','music-queue'),summary=note(''),rows=[];
   const add=b('选择或拖入音频 · 每首最多 20 MB','ac-btn music-drop',()=>pick.click());
   const start=b('开始上传','auth-button',upload),close=b('关闭','ac-btn',()=>d.close());
   let running=false;
   pick.type='file';pick.multiple=true;pick.hidden=true;pick.accept='.mp3,.ogg,.oga,.m4a,.aac,.wav,.flac';
   pick.onchange=()=>{enqueue(pick.files);pick.value=''};
   d.ondragover=e=>e.preventDefault();
   d.ondrop=e=>{e.preventDefault();if(!running)enqueue(e.dataTransfer.files)};
   d.oncancel=e=>{if(running)e.preventDefault()};
   d.onclose=()=>d.remove();
   summary.setAttribute('aria-live','polite');
   const bar=n('div','admin-row-actions');bar.append(start,close);
   d.append(n('h2','','批量上传曲目'),add,pick,queue,summary,bar);
   doc.body.append(d);draw();d.showModal();
   function enqueue(files){
    for(const file of files){
     const name=n('input','ac-control'),desc=n('input','ac-control'),enabled=n('input'),status=note(file.name);
     name.value=file.name.replace(/\.[^.]*$/,'').slice(0,80);name.maxLength=80;name.setAttribute('aria-label','曲名');
     desc.placeholder='描述（选填）';desc.maxLength=160;desc.setAttribute('aria-label','描述');
     enabled.type='checkbox';enabled.checked=true;
     rows.push({file,name,desc,enabled,status});
    }
    draw();
   }
   function draw(){
    queue.replaceChildren();
    rows.forEach((r,i)=>{
     const line=n('fieldset'),label=n('label');label.append(r.enabled,' 启用');
     function move(step){rows.splice(i,1);rows.splice(i+step,0,r);draw()}
     const up=b('↑','ac-btn',()=>move(-1)),down=b('↓','ac-btn',()=>move(1));
     up.disabled=!i||!!rows[i-1]?.done;down.disabled=i===rows.length-1||!!rows[i+1]?.done;
     up.setAttribute('aria-label','上移曲目');down.setAttribute('aria-label','下移曲目');
     line.append(r.name,r.desc,label,up,down,b('移除','ac-btn',()=>{rows.splice(i,1);draw()}),r.status);
     line.disabled=running||!!r.done;queue.append(line);
    });
    start.disabled=running||!rows.some(r=>!r.done);
    add.disabled=close.disabled=running;
    summary.textContent='共 '+rows.length+' 首 · 已成功 '+rows.filter(r=>r.done).length+' 首';
   }
   async function upload(){
    if(running)return;
    running=true;draw();
    let failed=0,last;
    for(const r of rows){
     if(r.done)continue;
     try{
      if(!/\.(mp3|ogg|oga|m4a|aac|wav|flac)$/i.test(r.file.name)||r.file.size>20*1024*1024)throw Error('格式不支持或超过 20 MB');
      const position=(items.at(-1)?.position??-1)+1;
      if(position>10000)throw Error('排序已达上限，请先重新排列曲目');
      const form=new win.FormData();
      for(const [key,value] of Object.entries({name:r.name.value.trim(),description:r.desc.value,position,enabled:r.enabled.checked,file:r.file}))form.append(key,value);
      r.status.textContent='正在上传…';
      last=await api.request(endpoint,{method:'POST',form,progress:p=>{r.status.textContent='上传进度 '+Math.round(p*100)+'%'}});
      items=last.items;r.done=true;r.status.textContent='已上传 · '+r.file.name;
     }catch(e){failed++;r.status.textContent='失败 · '+e.message}
    }
    running=false;draw();summary.textContent+=' · 失败 '+failed+' 首';
    if(failed)start.textContent='重试未成功的曲目';
    if(last)applyMusicUpdate(last,summary.textContent,true);
   }
  }
  function editTrack(track){
   editor(track?T.audio_track_edit:T.audio_track_add,function(){
    var nameInput=field(T.audio_track_name,'name',track?.name||'',{required:!!track,maxLength:80});
    if(!track)nameInput.placeholder='选择音频文件后自动填入文件名';
    field(T.audio_track_description,'description',track?.description||'',{maxLength:160});
    field(T.audio_track_position,'position',track?.position??Math.min((items.at(-1)?.position||0)+10,10000),{
     type:'number',required:true,hint:T.audio_track_position_hint});
    field(T.audio_track_enable,'enabled',track?.enabled??true,{type:'checkbox'});
    var file=field(track?T.audio_track_replace:T.audio_track_upload,'file','',{type:'file',required:!track,
     hint:track?T.audio_track_replace_hint:T.audio_track_upload_hint});
    file.accept='.mp3,.ogg,.oga,.m4a,.aac,.wav,.flac,audio/*';
    var autoNamed=!track;
    nameInput.addEventListener('input',function(){autoNamed=!nameInput.value.trim()});
    file.addEventListener('change',function(){
     var picked=file.files&&file.files[0];
     if(!picked)return;
     var base=picked.name.replace(/\.(?:mp3|ogg|oga|m4a|aac|wav|flac)$/i,'').trim().slice(0,80);
     if(base&&(autoNamed||!nameInput.value.trim())){nameInput.value=base;autoNamed=true}
    });
   },async function(data){
    var payload=new win.FormData();
    ['name','description','position','enabled'].forEach(function(key){payload.append(key,data[key])});
    if(data.file)payload.append('file',data.file);
    var task=data.file?transfers.start(T.audio_title,[data.file]):null;
    var res;
    try{
     res=await api.request(track?trackPath(track):endpoint,{method:'POST',form:payload,progress:task?.file(data.file,0)});
     task?.finish(T.audio_track_saved);
    }catch(error){task?.finish(error.message,true);throw error}
    applyMusicUpdate(res,T.audio_track_saved,true);
   });
  }
  async function removeTrack(track){
   if(!win.confirm(T.audio_track_delete_confirm.replace('{name}',()=>track.name)))return;
   try{
    var res=await api.request(trackPath(track),{method:'DELETE'});
    applyMusicUpdate(res,'曲目已删除',true);
   }catch(error){notify(error.message)}
  }
  var selectAllLabel=n('label'),selectAllBox=n('input'),bulkCount=n('span','submission-bulk-count'),
      bulkEnableBtn=b('批量启用','ac-btn',function(){runBatch('enable','启用')}),
      bulkDisableBtn=b('批量停用','ac-btn',function(){runBatch('disable','停用')}),
      bulkDeleteBtn=b('批量删除','ac-btn danger',function(){runBatch('delete','删除')});
  selectAllBox.type='checkbox';selectAllBox.setAttribute('aria-label','全选曲目');
  selectAllLabel.append(selectAllBox,' 全选');
  bulkBar.append(selectAllLabel,bulkEnableBtn,bulkDisableBtn);
  if(has('music_delete'))bulkBar.append(bulkDeleteBtn);
  bulkBar.append(bulkCount);
  function syncBulk(){
   var hit=items.filter(function(t){return selected.has(t.id)}).length;
   bulkBar.hidden=!items.length;
   selectAllBox.checked=!!items.length&&hit===items.length;
   selectAllBox.indeterminate=hit>0&&hit<items.length;
   selectAllBox.disabled=busy;
   bulkEnableBtn.disabled=busy||!hit;
   bulkDisableBtn.disabled=busy||!hit;
   bulkDeleteBtn.disabled=busy||!hit;
   bulkCount.textContent='已选 '+hit+' 首';
  }
  selectAllBox.addEventListener('change',function(){
   items.forEach(function(t){if(selectAllBox.checked)selected.add(t.id);else selected.delete(t.id)});
   list.querySelectorAll('input[data-music-check]').forEach(function(cb){cb.checked=selectAllBox.checked});
   syncBulk();
  });
  async function runBatch(action,label){
   var ids=items.filter(function(t){return selected.has(t.id)}).map(function(t){return t.id});
   if(!ids.length||busy)return;
   var tip=action==='delete'
    ?'确认批量删除选中的 '+ids.length+' 首曲目？删除后将从前台音乐盒与列表中移除。'
    :'确认批量'+label+'选中的 '+ids.length+' 首曲目？';
   if(!win.confirm(tip))return;
   busy=true;syncBulk();
   try{
    var res=await api.request(endpoint+'batch/',{method:'POST',data:{action:action,ids:ids}});
    selected.clear();
    busy=false;
    applyMusicUpdate(res,'批量'+label+'已完成',true);
   }catch(error){busy=false;syncBulk();notify(error.message)}
  }
  var dragId=null;
  function clearDropMarks(){
   list.querySelectorAll('.admin-music-row').forEach(function(el){
    el.classList.remove('is-drag-over-top','is-drag-over-bottom','is-dragging');
   });
  }
  async function persistOrder(orderedIds,snapshot){
   busy=true;syncBulk();
   try{
    var res=await api.request(endpoint+'batch/',{method:'POST',data:{action:'reorder',ids:orderedIds}});
    items=res.items||items;
    renderTracks();
    if(onMusicSync&&Array.isArray(res.public_tracks))onMusicSync(res.public_tracks,null);
    notify('播放顺序已保存');
   }catch(error){
    items=snapshot;
    renderTracks();
    notify(error.message);
   }finally{busy=false;syncBulk()}
  }
  function renderTracks(){
   list.replaceChildren();
   items.forEach(function(track){
    var row=n('div','admin-category-row admin-music-row'),main=n('div','admin-music-row-main'),info=n('div'),actions=n('div','admin-row-actions');
    row.draggable=true;row.dataset.trackId=track.id;
    var handle=n('span','admin-music-drag','⋮⋮');
    handle.title='拖动调整播放顺序';handle.setAttribute('aria-hidden','true');
    var cb=n('input');cb.type='checkbox';cb.setAttribute('data-music-check',track.id);
    cb.setAttribute('aria-label','选择曲目 '+track.name);
    cb.checked=selected.has(track.id);
    cb.addEventListener('change',function(){if(cb.checked)selected.add(track.id);else selected.delete(track.id);syncBulk()});
    const order=T.audio_track_order.replace('{position}',track.position);
    info.append(n('strong','',track.name),n('small','',[track.description,track.filename||T.audio_track_builtin,order].filter(Boolean).join(' · ')));
    main.append(handle,cb,info);
    actions.append(pill(track.enabled?T.audio_track_enabled:T.audio_track_disabled,track.enabled),
     b(T.audio_track_edit_action,'auth-button',function(){editTrack(track)}));
    if(has('music_delete'))actions.append(b(T.audio_track_delete_action,'auth-button danger',function(){removeTrack(track)}));
    row.addEventListener('dragstart',function(e){
     if(busy||(e.target&&e.target.closest('button,input,a'))){e.preventDefault();return}
     dragId=track.id;row.classList.add('is-dragging');
     if(e.dataTransfer){e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',track.id)}
    });
    row.addEventListener('dragover',function(e){
     if(!dragId||dragId===track.id||busy)return;
     e.preventDefault();
     if(e.dataTransfer)e.dataTransfer.dropEffect='move';
     var rect=row.getBoundingClientRect(),before=e.clientY<rect.top+rect.height/2;
     row.classList.toggle('is-drag-over-top',before);
     row.classList.toggle('is-drag-over-bottom',!before);
    });
    row.addEventListener('dragleave',function(){
     row.classList.remove('is-drag-over-top','is-drag-over-bottom');
    });
    row.addEventListener('drop',function(e){
     if(!dragId||dragId===track.id||busy)return;
     e.preventDefault();
     var rect=row.getBoundingClientRect(),before=e.clientY<rect.top+rect.height/2;
     var fromIdx=items.findIndex(function(x){return x.id===dragId}),toIdx=items.findIndex(function(x){return x.id===track.id});
     dragId=null;clearDropMarks();
     if(fromIdx<0||toIdx<0||fromIdx===toIdx)return;
     var snapshot=items.slice(),moved=items.splice(fromIdx,1)[0];
     var insertAt=items.findIndex(function(x){return x.id===track.id});
     if(!before)insertAt+=1;
     items.splice(insertAt,0,moved);
     items.forEach(function(x,idx){x.position=(idx+1)*10});
     renderTracks();
     persistOrder(items.map(function(x){return x.id}),snapshot);
    });
    row.addEventListener('dragend',function(){dragId=null;clearDropMarks()});
    row.append(main,actions);list.append(row);
   });
   if(!items.length)list.append(note('当前暂无曲目，可点击右上角「新增曲目」上传 MP3。'));
   syncBulk();
  }
  renderTracks();
 }
 async function configBackupsPage(container,invalidate){
  const url='/api/admin/config-backups/',status=n('section','admin-card ac-card'),list=n('div','backup-sections');
  const report=n('div','backup-report');
  report.setAttribute('role','status');
  container.classList.add('backup-page');
  container.replaceChildren(status,report,list);
  const current=()=>status.parentNode===container&&!container.hidden&&container.isConnected;
  let revision=0;
  function warnings(parent,items){
   if(!items.length)return;
   const details=n('details','backup-warnings');
   details.append(n('summary','','跳过或保留 '+items.length+' 项，点击查看'));
   for(const message of items)details.append(note(message));
   parent.append(details);
  }
  function fail(error){report.replaceChildren(statusError(error.message));report.scrollIntoView({block:'nearest'})}
  function manual(){
   editor('立即手动备份',()=>{
    field('备注（选填）','note','',{maxLength:120,hint:'最多 120 字。备注也会随脱敏文件导出，请勿填写密码。'});
    saveButton.textContent='创建备份';
   },async data=>{
    await api.request(url,{method:'POST',data});
    report.replaceChildren(pill('手动备份已创建',true));await load();
   });
  }
  async function preview(source){
   function send(action,data={}){
    if(!source.file)return api.request(url+action+'/',{method:'POST',data:{...source,...data}});
    const form=new win.FormData();form.append('file',source.file);
    if(data.confirm){
     form.append('confirm',data.confirm);form.append('preview_token',data.preview_token);
     for(const key of data.modules)form.append('modules',key);
    }
    return api.request(url+action+'/',{method:'POST',form});
   }
   try{
    if(source.file?.size>2097152)throw new Error('备份文件不能超过 2 MiB。');
    const diff=await send('preview');
    if(!current())return;
    const checks=new Map(),selected=()=>Array.from(checks.keys()).filter(key=>checks.get(key).checked);
    editor('差异与恢复',()=>{
     const grid=n('div','backup-diff'),tools=n('div','ac-tools');
     fields.append(note(date(diff.created_at)+' · 将先保存当前配置，覆盖上次应急快照。恢复后会刷新系统设置，请先保存其他草稿。'));
     if(diff.secrets_redacted)fields.append(n('p','backup-warnings','脱敏备份将保留服务器现有邮箱授权码、OCR 凭证和下载密码。'));
     if(diff.removed_welcome)fields.append(n('p','backup-warnings','如勾选主页推荐下载，将移除备份以外的 '+diff.removed_welcome+' 个推荐项，保留资源文件。'));
     warnings(fields,diff.skipped);
     const labels={site_title:'网站名称',site_intro:'简介',brand_icon:'品牌图标样式',registration_enabled:'开放注册',email_verification_enabled:'邮箱验证',
      session_hours:'登录有效期',from_email:'发信地址',from_name:'发信人',smtp_host:'服务器',smtp_port:'端口',smtp_security:'加密方式',
      smtp_username:'登录账号',auth_code_encrypted:'授权码',skills:'Skill 仓库',tools:'效率工具',hidden:'隐藏标签',
      categories:'分类',groups:'分组',resources:'资源',rules:'命名规则',folders:'文件夹',defaults:'播放设置',tracks:'曲目',
      removed:'停用曲目',accounts:'账号',budget:'调用预算',ocr:'OCR 凭证或设置'};
     for(const item of diff.modules){
      const row=n('label'),box=n('input'),copy=n('span');
      box.type='checkbox';box.checked=true;box.value=item.key;
      checks.set(item.key,box);row.classList.toggle('changed',item.changed);
      const summary=['grant_templates','welcome'].includes(item.key)?item.fields.length+' 项有变化':
       item.fields.map(key=>labels[key]||key).join('、');
      copy.append(n('strong','',item.label),n('small','',item.changed?summary:'无变化'));
      row.append(box,copy);grid.append(row);
     }
     function choose(all){checks.forEach(box=>box.checked=all);sync()}
     tools.append(b('全选','ac-btn',()=>choose(true)),b('清空选择','ac-btn',()=>choose(false)));
     fields.append(tools,grid);
     const word=field('输入“恢复配置”确认','confirm','',{required:true,maxLength:4},fields);
     word.autocomplete='off';
     function sync(){
      saveButton.disabled=word.value!=='恢复配置'||!selected().length;
      saveButton.textContent='恢复所选配置（'+selected().length+'）';
     }
     word.oninput=grid.onchange=sync;sync();
    },async data=>{
     const modules=selected();
     if(data.confirm!=='恢复配置'||!modules.length)throw new Error('请勾选配置并输入确认词。');
     let result;
     fields.inert=true;
     try{result=await send('restore',{confirm:data.confirm,modules,preview_token:diff.preview_token})}
     finally{fields.inert=false}
     report.replaceChildren(n('strong','','已恢复 '+result.restored.length+' 项配置'),
      note(diff.modules.filter(item=>result.restored.includes(item.key)).map(item=>item.label).join('、')));
     warnings(report,result.skipped);
     report.append(b('重新加载网站','ac-btn',reload));
     invalidate();await load();
    });
   }catch(error){fail(error)}
  }
  function section(title,area,rows,hint){
   const card=n('section','admin-card ac-card backup-area');
   card.dataset.area=area;
   card.append(n('h3','',title+'（'+rows.length+'）'),note(hint));
   if(!rows.length)card.append(note('暂无备份'));
   for(const row of rows){
    const item=n('div','backup-entry'),info=n('div'),actions=n('div','ac-tools');
    const source={category:area,filename:row.filename},path=url+area+'/'+row.filename+'/';
    if(row.invalid)info.append(statusError('文件校验失败 · '+row.filename));
    else{
     info.append(n('strong','',row.note||row.label||date(row.created_at)),
      note((row.note||row.label?date(row.created_at)+' · ':'')+(row.size/1024).toFixed(1)+' KiB'));
     actions.append(b('差异与恢复','ac-btn',()=>preview(source)));
     for(const [mode,label] of [['redacted','脱敏下载'],['full','完整下载']]){
      const link=a(label,path+'download/?mode='+mode,'ac-btn');link.download='';
      if(mode==='full')link.onclick=e=>{
       if(!win.confirm('完整文件含同机凭证密文和密码哈希，其他配置可读。请妥善保管，确认下载？'))e.preventDefault();
      };
      actions.append(link);
     }
    }
    if(area==='manual')actions.append(b('删除','ac-btn danger',async()=>{
     if(!win.confirm('永久删除这份手动备份？'))return;
     try{await api.request(path,{method:'DELETE'});report.replaceChildren();await load()}catch(error){fail(error)}
    }));
    item.append(info,actions);card.append(item);
   }
   list.append(card);
  }
  async function load(){
   const ticket=++revision;
   status.replaceChildren(note('正在检查备份目录…'));list.replaceChildren();
   try{
    const result=await api.request(url);
    if(ticket!==revision)return;
    status.replaceChildren(n('h3','','配置备份'),note(result.path));
    if(result.status!=='ready'){status.append(statusError(result.message),b('重新检查','ac-btn',load));return}
    const upload=n('input'),tools=n('div','ac-tools');
    upload.type='file';upload.accept='.json,application/json';upload.hidden=true;
    upload.onchange=()=>{const file=upload.files[0];upload.value='';if(file)preview({file})};
    tools.append(b('立即手动备份','ac-btn primary',manual),b('上传本地备份恢复','ac-btn',()=>upload.click()),upload);
    status.append(note('自动备份 '+result.auto.length+' / 9 · 最近一次 '+date(result.auto[0]?.created_at)),tools,
     note('仅恢复本站签名的 JSON（上传上限 2 MiB）。不包含账号、业务记录或音频等文件。'));
    section('自动备份','auto',result.auto,'每天北京时间 00:05 执行。保留近 7 天，以及更早的每月 1 日、15 日中最近两份。');
    section('手动备份','manual',result.manual,'独立存放，保留至手动删除。');
    section('还原前应急快照','pre-restore',result.pre_restore,'保留最近一次恢复前的完整配置。');
   }catch(error){status.replaceChildren(statusError(error.message),b('重试','ac-btn',load))}
  }
  await load();
 }
 function serverFilesPage(host){
  const url='/api/admin/server-files/',labels=['浏览目录','网站业务数据','网站源码与环境','发布与配置备份','缓存与日志','专用整理区','大文件与重复候选','隔离区与未展开'];
  const colors=['#8796a9','#4279d0','#7959ba','#cc9147','#d26975','#29998e','#46b896'];
  const panel=n('section','sf-panel'),head=n('div','sf-top'),title=n('div'),summary=n('div','sf-overview'),
    status=note('正在连接本机文件服务…'),nav=n('div','sf-nav'),paths=n('div','sf-line'),crumbs=n('div','sf-line sf-crumbs'),
    filters=n('div','sf-line'),tools=n('div','sf-line'),queue=n('div','sf-queue'),table=n('div','sf-table'),
    message=note(''),foot=n('div','sf-line'),body=n('div','sf-body'),drop=n('div','sf-drop'),selection=pill('已选 0 项');
  let info,tab=0,path='/',mode='list',offset=0,ticket=0,token='',until=0,timer,scanTimer,working=false;
  const selected=new Map(),apply=(op,data={},binary=false)=>api.request(url,{method:'POST',data:{...data,op,token},binary});
  function tell(text,error=false){message.className=error?'admin-error':'admin-hint';message.textContent=text}
  function action(text,fn,cls=''){
   return b(text,'ac-btn '+cls,async e=>{
    const btn=e.currentTarget;btn.disabled=true;
    try{await fn()}catch(err){tell(err.message,true)}finally{btn.disabled=false}
   });
  }
  function fileMenu(row,cell,choices){
   let openFolder;
   const entries=choices.map(choice=>{
    if(!choice||choice==='-')return choice;
    const [label,run,kind]=choice;
    if(kind==='quick'){
     const button=action(label,run);cell.append(button);
     return {label,run:()=>button.click()};
    }
    const entry={label,rename:kind==='rename',danger:kind==='danger',run:async()=>{
     try{await run()}catch(err){tell(err.message,true)}
    }};
    if(kind==='folder')openFolder=entry.run;
    return entry;
   });
   cell.append(cabinRowMenu(doc,win).bind(row,entries,{openFolder,checked:()=>row.querySelector('input[type=checkbox]')?.checked}));
  }
  function select(label,pairs){
   const input=n('select','ac-control');input.setAttribute('aria-label',label);
   pairs.forEach(([k,v])=>{const option=n('option','',v);option.value=k;input.append(option)});return input;
  }
  function bytes(size){
   if(!Number.isFinite(size))return '—';
   const i=Math.min(4,Math.floor(Math.log2(Math.max(1,size))/10));
   return (size/1024**i).toLocaleString('zh-CN',{maximumFractionDigits:2})+' '+['B','KiB','MiB','GiB','TiB'][i];
  }
  function modal(label){
   const d=n('dialog','sf-modal'),bar=n('div','sf-line');
   bar.append(n('h3','',label),action('关闭',()=>d.close()));
   d.append(bar);doc.body.append(d);d.onclose=()=>d.remove();d.showModal();return d;
  }
  function ask(label,detail,hint,value='',secret=false){
   return new Promise(resolve=>{
    const d=modal(label),form=n('form'),input=n('input','ac-control');
    input.type=secret?'password':'text';input.required=true;input.autocomplete='off';input.value=value;
    input.setAttribute('aria-label',hint);
    const ok=b('确认','ac-btn primary');ok.type='submit';
    form.append(n('pre','',detail),note(hint),input,ok);d.append(form);
    form.onsubmit=e=>{e.preventDefault();resolve(input.value);d.close()};
    d.addEventListener('close',()=>resolve(null));input.select();
   });
  }
  const unlock=action('解锁高危区写入',async()=>{
   if(token){await apply('lock');lock();return}
   const word='解锁高危区写入';
   if(await ask('解锁高危区','系统、运行源码和数据库变更可能导致网站中断。授权仅限本会话，有效期 5 分钟。','请输入「'+word+'」')!==word)return;
   const code=await ask('实例授权','在上海实例管理员控制台运行\nsudo /usr/bin/python3 -I -B /usr/local/sbin/auditcabin-desk unlock','输入一次性授权码','',true);
   if(!code)return;
   const reply=await apply('unlock',{code,confirm:word});
   token=reply.token;until=Date.now()+reply.seconds*1000;
   unlock.textContent='立即锁定 · '+date(until)+' 到期';win.setTimeout(()=>{if(Date.now()>=until)lock()},reply.seconds*1000);
   await load();
  });
  function lock(){token='';until=0;unlock.textContent='解锁高危区写入';if(host.isConnected)load()}
  title.append(n('small','','FINAXIS  /  上海实例'),n('h3','','服务器文件'),status);
  let advanced=false,simple='index',catalog,fetchId=0,scanId=0,category=null,page=0;
  const expanded=new Set();
  const switchView=action('高级运维视图',()=>changeMode(!advanced)),tabs=n('div','sf-nav sf-simple-tabs'),
   compact=n('div','sf-overview'),index=n('div','sf-body sf-index'),
   catTabs=n('div','sf-cat-tabs'),indexTools=n('div','sf-line'),indexScope=n('div','sf-line sf-scope'),
   indexQuery=n('input','ac-control'),gridHost=n('div','sf-table'),
   indexPager=n('div','sf-line'),picked=new Set(),
   expandAllBtn=action('展开全部',()=>toggleAllFolders()),
   bulk=action('打包下载',async()=>{
    if(!picked.size)throw Error('请先勾选要下载的文件');
    save(await apply('index_zip',{ids:[...picked]},true),'站内资源.zip');
   },'primary'),
   legacyPickedBtn=action('删除已选旧包',()=>confirmLegacyCleanup(pickedOrphanRows(),'批量删除未上架旧包'),'sf-danger-ghost'),
   legacyAllBtn=action('一键清理未上架旧包',()=>confirmLegacyCleanup(orphanRowsInScope(),'一键清理未上架旧包'),'sf-danger-ghost'),
   clearPicked=action('清空选择',()=>{picked.clear();renderIndex()});
  switchView.setAttribute('role','switch');
  switchView.setAttribute('aria-checked','false');
  catTabs.setAttribute('role','tablist');
  catTabs.setAttribute('aria-label','站内资源分类');
  catTabs.addEventListener('keydown',e=>{
   if(!['ArrowLeft','ArrowRight','Home','End'].includes(e.key))return;
   const buttons=Array.from(catTabs.querySelectorAll('[role=tab]'));
   if(!buttons.length)return;
   e.preventDefault();
   let idx=buttons.indexOf(e.target);
   if(e.key==='Home')idx=0;
   else if(e.key==='End')idx=buttons.length-1;
   else idx=(idx+(e.key==='ArrowLeft'?-1:1)+buttons.length)%buttons.length;
   buttons[idx].click();
  });
  head.append(title,switchView,unlock,action('刷新盘点',()=>advanced?overview(true):refreshIndex(),'primary'));
  indexQuery.type='search';indexQuery.placeholder='搜索文件名、版本、上传人或路径';
  indexQuery.setAttribute('aria-label',indexQuery.placeholder);
  indexQuery.oninput=()=>{page=0;renderIndex()};
  expandAllBtn.hidden=true;
  indexTools.append(indexQuery,expandAllBtn,bulk,legacyPickedBtn,legacyAllBtn,clearPicked);
  index.append(catTabs,indexTools,indexScope,gridHost,indexPager);
  tabs.append(action('站内资源索引',()=>simpleTab('index')),action('专用整理区',()=>simpleTab('area')));
  body.append(nav,paths,crumbs,filters,tools,drop,queue,table,foot);
  message.setAttribute('role','status');body.hidden=true;unlock.hidden=true;
  panel.append(head,compact,summary,tabs,message,index,body);host.append(panel);
  function simpleTab(next){
   if(working||advanced)return;
   simple=next;tell('');ticket++;win.clearTimeout(timer);
   const isIndex=next==='index';
   tabs.firstChild.setAttribute('aria-pressed',String(isIndex));tabs.lastChild.setAttribute('aria-pressed',String(!isIndex));
   index.hidden=!isIndex;body.hidden=isIndex;
   nav.hidden=paths.hidden=true;
   if(!isIndex)return go('/data/auditcabin-files');
  }
  async function changeMode(on){
   if(working)return;
   if(token){await apply('lock');token='';until=0;unlock.textContent='解锁高危区写入'}
   advanced=on;fetchId++;scanId++;ticket++;info=null;
   win.clearTimeout(timer);win.clearTimeout(scanTimer);tell('');
   switchView.setAttribute('aria-checked',String(on));
   tabs.hidden=compact.hidden=on;summary.hidden=!on;
   nav.hidden=paths.hidden=!on;
   body.hidden=index.hidden=unlock.hidden=true;
   if(on){
    status.textContent='正在连接本机文件服务…';summary.replaceChildren();
    await overview();
   }else{simpleTab('index');await refreshIndex()}
  }
  async function refreshIndex(keepPicked=false){
   const id=++fetchId;
   status.textContent='正在读取站内资源…';
   try{
    const result=await apply('index');
    if(id!==fetchId||advanced)return;
    catalog=result;
    const validIds=new Set(result.items.map(r=>r.id));
    if(keepPicked){for(const key of Array.from(picked))if(!validIds.has(key))picked.delete(key)}
    else picked.clear();
    for(const key of Array.from(expanded))if(!validIds.has(key))expanded.delete(key);
    const catKeys=Object.keys(result.categories);
    if(category===null||(category!==''&&!Object.hasOwn(result.categories,category)))category=catKeys[0]||'';
    if(!keepPicked)page=0;
    status.textContent='根盘已用 '+bytes(result.used)+' / '+bytes(result.total)+' · 可用 '+bytes(result.total-result.used);
    const bar=n('div','sf-bar'),legend=n('div','sf-line sf-legend');
    compact.replaceChildren(bar,legend);
    let i=1;
    for(const [key,label] of Object.entries(result.categories)){
     const size=result.sizes[key],seg=n('span'),color=colors[i++];
     const choose=action(label+' '+bytes(size),()=>{simpleTab('index');selectCategory(key)});
     choose.dataset.group=key;choose.style.setProperty('--swatch',color);
     seg.style.flex=String(size);seg.style.background=color;seg.title=choose.textContent;
     bar.append(seg);legend.append(choose);
    }
    renderIndex();
    if(simple==='area')await load(0);
   }catch(e){if(id===fetchId)status.textContent=e.message}
  }
  function selectCategory(group=''){
   category=group;page=0;renderIndex();
  }
  function toggleFolder(id,refocus=false){
   if(indexQuery.value.trim()){
    indexQuery.value='';
    const parents=new Map(catalog.items.filter(r=>r.kind==='dir').map(r=>[r.id,r.parent])),seen=new Set();
    for(let current=id;current&&parents.has(current)&&!seen.has(current);current=parents.get(current)){
     expanded.add(current);seen.add(current);
    }
   }else if(expanded.has(id))expanded.delete(id);
   else expanded.add(id);
   renderIndex(id);
   if(refocus){
    const btn=gridHost.querySelector('button[data-folder-id="'+id.replace(/"/g,'\\"')+'"]');
    if(btn)btn.focus();
   }
  }
  function toggleAllFolders(){
   if(!catalog)return;
   const dirs=catalog.items.filter(r=>r.kind==='dir'&&(!category||r.category===category));
   if(!dirs.length)return;
   const allOpen=dirs.every(d=>expanded.has(d.id));
   for(const d of dirs){if(allOpen)expanded.delete(d.id);else expanded.add(d.id)}
   renderIndex();
  }
  function orphanRowsInScope(){
   if(!catalog)return[];
   return catalog.items.filter(r=>r.kind==='file'&&r.status==='未上架旧包'&&r.deletable&&(!category||r.category===category));
  }
  function pickedOrphanRows(){
   if(!catalog)return[];
   return catalog.items.filter(r=>r.kind==='file'&&r.status==='未上架旧包'&&r.deletable&&picked.has(r.id));
  }
  function confirmLegacyCleanup(rows,titleText,scopeText){
   if(!rows.length){tell('当前范围内没有可清理的未上架旧包');return}
   const sorted=rows.slice().sort((a,b)=>a.slug===b.slug?a.name.localeCompare(b.name):String(a.title).localeCompare(String(b.title)));
   const total=sorted.reduce((sum,r)=>sum+r.size,0);
   const d=modal(titleText||'删除未上架旧包');
   d.classList.add('sf-legacy-confirm');
   const scope=scopeText||('当前范围：'+(category?(catalog.categories[category]||category):'全部分类'));
   const summary=n('p','sf-legacy-summary','范围：'+scope+'　|　共 '+sorted.length+' 个文件　|　预计释放 '+bytes(total));
   const warn=note('以下未上架旧包未被当前上架版本或历史版本记录引用。删除后不可恢复，不影响前台在架下载与已有历史版本。确认前请核对清单：');
   const lines=sorted.map((r,i)=>(i+1)+'. ['+(catalog.categories[r.category]||r.category)+'] '+r.name+'（'+(r.title||'—')+'，'+bytes(r.size)+'）\n    '+r.path);
   const list=n('pre','sf-legacy-list',lines.join('\n'));
   const errBox=note('');errBox.className='admin-error';errBox.hidden=true;
   const bar=n('div','sf-line sf-modal-actions');
   const cancel=action('取消',()=>d.close());
   const confirmBtn=b('确认删除 '+sorted.length+' 个旧包','ac-btn sf-danger-solid',async e=>{
    const btn=e.currentTarget;btn.disabled=true;cancel.disabled=true;errBox.hidden=true;
    let done=0,freed=0,failed='';
    try{
     for(let i=0;i<sorted.length;i+=500){
      const chunk=sorted.slice(i,i+500).map(r=>r.id);
      const res=await apply('index_delete',{ids:chunk});
      done+=res.deleted_count||chunk.length;freed+=res.freed_bytes||0;
     }
    }catch(err){failed=err.message||String(err)}
    if(failed){
     try{await refreshIndex(true)}catch(_){}
     if(done>0){d.close();tell('已删除 '+done+' 个旧包（释放 '+bytes(freed)+'），后续操作中断：'+failed,true)}
     else{errBox.textContent=failed;errBox.hidden=false;btn.disabled=false;cancel.disabled=false}
     return;
    }
    for(const r of sorted)picked.delete(r.id);
    d.close();
    tell('已删除 '+done+' 个未上架旧包，释放 '+bytes(freed)+(done>0?'（不影响在架及历史版本）':''));
    await refreshIndex(true);
   });
   bar.append(cancel,confirmBtn);
   d.append(summary,warn,list,errBox,bar);
  }
  function confirmDeleteLegacy(row){
   confirmLegacyCleanup([row],'删除未上架旧包');
  }
  function confirmDeleteHistory(row){
   const d=modal('删除历史版本');
   d.classList.add('sf-history-confirm');
   const detail='文件名称：'+row.name+'\n版本号：'+row.version+'\n所属资源：'+(row.title||'—')+'\n文件大小：'+bytes(row.size)+'\n物理路径：'+row.path;
   const warn=note('删除后将同步从前台「历史版本回退」列表移除该版本，并删除服务器磁盘上的安装包文件（不可恢复）。当前在架最新版本不受影响。');
   const errBox=note('');errBox.className='admin-error';errBox.hidden=true;
   const bar=n('div','sf-line sf-modal-actions');
   const cancel=action('取消',()=>d.close());
   const confirmBtn=b('确认删除此历史版本','ac-btn sf-danger-solid',async e=>{
    const btn=e.currentTarget;btn.disabled=true;cancel.disabled=true;errBox.hidden=true;
    try{
     const res=await apply('index_delete_release',{ids:[row.id]});
     picked.delete(row.id);
     d.close();
     tell('已删除历史版本 '+res.version+'（释放 '+bytes(res.size)+'），已同步从前台回退列表移除。');
     await refreshIndex(true);
    }catch(err){errBox.textContent=err.message;errBox.hidden=false}
    finally{btn.disabled=false;cancel.disabled=false}
   });
   bar.append(cancel,confirmBtn);
   d.append(n('pre','',detail),warn,errBox,bar);
  }
  function selectionLabel(){
   bulk.textContent='打包下载'+(picked.size?'（'+picked.size+'）':'');
   bulk.disabled=!picked.size;clearPicked.hidden=!picked.size;
   const selLegacy=pickedOrphanRows(),scopeLegacy=orphanRowsInScope();
   const selBytes=selLegacy.reduce((s,r)=>s+r.size,0),scopeBytes=scopeLegacy.reduce((s,r)=>s+r.size,0);
   legacyPickedBtn.textContent='删除已选旧包'+(selLegacy.length?'（'+selLegacy.length+'）':'');
   legacyPickedBtn.disabled=!selLegacy.length;
   legacyPickedBtn.title=selLegacy.length?'删除已勾选的 '+selLegacy.length+' 个未上架旧包（可释放 '+bytes(selBytes)+'）':'请先勾选未上架旧包状态的文件';
   legacyAllBtn.textContent='一键清理未上架旧包'+(category?'（'+(catalog?.categories[category]||category)+'）':'（全部）');
   legacyAllBtn.disabled=!scopeLegacy.length;
   legacyAllBtn.title=scopeLegacy.length?'清理当前范围内全部 '+scopeLegacy.length+' 个未上架旧包（可释放 '+bytes(scopeBytes)+'）':'当前范围内没有未上架旧包';
  }
  function statusRank(r){
   if(r.status==='已发布'||r.status==='已启用')return 0;
   if(r.status==='待审核')return 1;
   if(r.status==='历史版本')return 2;
   if(r.status==='未公开'||r.status==='已停用')return 3;
   if(r.status==='未上架旧包')return 4;
   return 2;
  }
  function renderIndex(focusFolder){
   if(!catalog)return;
   selectionLabel();
   const catEntries=Object.entries(catalog.categories),catOrder=catEntries.map(([k])=>k);
   const fileCounts=Object.fromEntries(catOrder.map(k=>[k,0]));
   let totalFiles=0;
   for(const r of catalog.items){
    if(r.kind==='file'){totalFiles++;if(Object.hasOwn(fileCounts,r.category))fileCounts[r.category]++}
   }
   catTabs.replaceChildren();
   for(const [key,label,count] of [...catEntries.map(([k,v])=>[k,v,fileCounts[k]||0]),['','全部',totalFiles]]){
    const btn=n('button','sf-cat-tab');btn.type='button';btn.setAttribute('role','tab');
    btn.tabIndex=category===key?0:-1;
    btn.dataset.group=key;btn.setAttribute('aria-selected',String(category===key));
    btn.append(n('span','',label),n('span','sf-tab-count',String(count)));
    btn.onclick=()=>{selectCategory(key);catTabs.querySelector('[aria-selected=true]')?.focus({preventScroll:true})};
    catTabs.append(btn);
   }
   for(const btn of compact.querySelectorAll('button'))btn.setAttribute('aria-pressed',String(btn.dataset.group===category));
   const q=indexQuery.value.trim().toLocaleLowerCase();
   const scopeItems=catalog.items.filter(r=>!category||r.category===category);
   const scopeIds=new Set(scopeItems.map(r=>r.id));
   const childrenMap=new Map();
   for(const r of scopeItems){
    const pid=r.parent&&scopeIds.has(r.parent)?r.parent:'';
    if(!childrenMap.has(pid))childrenMap.set(pid,[]);
    childrenMap.get(pid).push(r);
   }
   function sortRows(list,byCategory=false){
    return list.slice().sort((a,b)=>{
     if(byCategory&&a.category!==b.category){
      const rank=r=>catOrder.includes(r.category)?catOrder.indexOf(r.category):catOrder.length;
      return rank(a)-rank(b)||a.category.localeCompare(b.category,'zh-CN');
     }
     if(a.kind!==b.kind)return a.kind==='dir'?-1:1;
     const rank=statusRank(a)-statusRank(b);
     if(rank)return rank;
     return a.name.localeCompare(b.name,'zh-CN',{numeric:true})||b.time-a.time;
    });
   }
   function folderStats(id,seen=new Set()){
    const kids=childrenMap.get(id)||[];
    let files=0,dirs=0;
    for(const k of kids){
     if(k.kind==='file')files++;
     else if(!seen.has(k.id)){
      dirs++;const next=new Set(seen);next.add(k.id);
      const sub=folderStats(k.id,next);files+=sub.files;dirs+=sub.dirs;
     }
    }
    return {direct:kids.length,files,dirs};
   }
   const scopeDirs=scopeItems.filter(r=>r.kind==='dir');
   expandAllBtn.hidden=!!q||!scopeDirs.length;
   if(!expandAllBtn.hidden){
    const allOpen=scopeDirs.every(d=>expanded.has(d.id));
    expandAllBtn.textContent=allOpen?'收起全部':'展开全部';
   }
   indexScope.replaceChildren();
   if(q){
    indexScope.append(note('搜索范围 · '+(catalog.categories[category]||'全部分类')));
    if(category)indexScope.append(action('在「全部」中搜索',()=>selectCategory('')));
   }
   const display=[];
   if(q){
    const matched=sortRows(scopeItems.filter(r=>[r.name,r.title,r.version,r.owner,r.path,r.status,...r.trail].join(' ').toLocaleLowerCase().includes(q)),!category);
    for(const item of matched)display.push({item,depth:0});
   }else{
    function walk(parentId,depth,seen=new Set()){
     for(const r of sortRows(childrenMap.get(parentId)||[],parentId===''&&!category)){
      display.push({item:r,depth});
      if(r.kind==='dir'&&expanded.has(r.id)&&!seen.has(r.id)){
       const next=new Set(seen);next.add(r.id);
       const kids=childrenMap.get(r.id)||[];
       if(kids.length)walk(r.id,depth+1,next);
       else display.push({emptyFor:r,depth:depth+1});
      }
     }
    }
    walk('',0);
   }
   const maxPage=Math.max(0,Math.ceil(display.length/80)-1);
   if(focusFolder){
    const at=display.findIndex(entry=>entry.item?.id===focusFolder);
    if(at>=0)page=Math.floor(at/80);
   }
   if(page>maxPage)page=maxPage;
   const grid=n('table','ac-table'),thead=n('thead'),tr=n('tr'),tbody=n('tbody'),th=n('th'),all=n('input');
   all.type='checkbox';all.setAttribute('aria-label','选择本页文件');th.append(all);tr.append(th);
   for(const col of ['名称 / 物理路径','状态','大小','修改时间','上传人','操作'])tr.append(n('th','',col));
   thead.append(tr);grid.append(thead,tbody);
   const checks=[];
   function syncPage(){
    const count=checks.filter(c=>c.checked).length;all.checked=!!count&&count===checks.length;
    all.indeterminate=!!count&&count<checks.length;all.disabled=!checks.length;selectionLabel();
   }
   all.onchange=()=>{const on=all.checked;checks.forEach(c=>{c.checked=on;c.onchange()})};
   const showTrail=!!q||!category;
   for(const entry of display.slice(page*80,page*80+80)){
    if(entry.emptyFor){
     const line=n('tr','sf-row-empty'),cell=n('td');cell.colSpan=7;
     const hint=n('span','sf-empty-folder','此文件夹暂无文件');
     hint.style.setProperty('--depth',String(entry.depth));
     cell.append(hint);line.append(cell);tbody.append(line);
     continue;
    }
    const r=entry.item,depth=entry.depth,dir=r.kind==='dir';
    const line=n('tr',(dir?'sf-row-dir ':'')+(depth?'sf-row-child':''));
    const sel=n('td'),name=n('td','sf-name-cell'),buttons=n('td'),state=n('td');
    name.style.setProperty('--depth',String(depth));
    if(!dir){
     const c=n('input');c.type='checkbox';c.checked=picked.has(r.id);c.setAttribute('aria-label','选择 '+r.name);
     c.onchange=()=>{if(c.checked)picked.add(r.id);else picked.delete(r.id);syncPage()};
     checks.push(c);sel.append(c);
     name.append(n('strong','',r.name));
     if(r.title||r.version)name.append(n('small','',[r.title,r.version].filter(Boolean).join(' · ')));
     if(showTrail)name.append(n('small','',r.trail.join(' / ')));
     const details=n('details'),pathText=n('small','',r.path);
     details.append(n('summary','','物理路径'),pathText);name.append(details);
     const gotoManage=['前往管理',()=>{win.location.hash=r.manage+(r.manage.startsWith('#admin/resources/')&&r.parent?'/'+r.parent:'')}];
     fileMenu(line,buttons,[
      r.size<=8*1024**2&&['预览',()=>preview(r,true),'quick'],
      ['下载',async()=>save(await apply('index_download',{ids:[r.id]},true),r.name),'quick'],'-',
      ...(r.deletable?[['删除未上架旧包',()=>confirmDeleteLegacy(r),'danger']]
         :r.status==='历史版本'?[['删除此历史版本',()=>confirmDeleteHistory(r),'danger'],gotoManage]:[gotoManage])
     ]);
    }else{
     const isOpen=!q&&expanded.has(r.id),stats=folderStats(r.id);
     const toggle=n('button','ac-btn sf-link sf-tree-toggle');toggle.type='button';
     toggle.dataset.folderId=r.id;toggle.setAttribute('aria-expanded',String(isOpen));
     toggle.append(n('span','sf-caret',isOpen?'▾':'▸'),n('strong','',r.name));
     toggle.onclick=()=>toggleFolder(r.id,true);
     name.append(toggle);
     const countNote=stats.files?stats.files+' 个文件'+(stats.dirs?' · '+stats.dirs+' 个子文件夹':''):(stats.dirs?stats.dirs+' 个子文件夹':'空文件夹');
     name.append(n('small','',showTrail?r.trail.join(' / ')+' · '+countNote:countNote));
     fileMenu(line,buttons,[
      [isOpen?'收起文件夹':'展开文件夹',()=>toggle.click(),'folder'],
      ['前往管理',()=>{win.location.hash=r.manage+(r.manage.startsWith('#admin/resources/')?'/'+r.id:'')}]
     ]);
    }
    const badge=pill(r.status,['已发布','已启用'].includes(r.status));
    if(r.status==='未上架旧包')badge.classList.add('sf-pill-legacy');
    state.append(badge);
    line.append(sel,name,state,n('td','',bytes(r.size)),n('td','',date(r.time*1000)),n('td','',r.owner||'—'),buttons);
    tbody.append(line);
   }
   syncPage();gridHost.replaceChildren(grid);
   if(!display.length)gridHost.append(note('暂无符合条件的资源。'));
   const scopeFileCount=scopeItems.filter(r=>r.kind==='file').length,scopeDirCount=scopeDirs.length;
   indexPager.replaceChildren(note('当前分组共 '+scopeFileCount+' 个文件'+(scopeDirCount?'、'+scopeDirCount+' 个文件夹':'')+' · 仅未上架旧包支持直接删除 · 预览上限 8 MiB，打包上限 512 MiB'));
   if(page)indexPager.append(action('上一页',()=>{page--;renderIndex()}));
   if((page+1)*80<display.length)indexPager.append(action('下一页',()=>{page++;renderIndex()}));
  }
  async function overview(refresh=false){
   if(!advanced)return;
   const id=++scanId;
   win.clearTimeout(scanTimer);
   try{
    const first=!info,result=await apply('summary',{refresh});
    if(!advanced||id!==scanId)return;
    info=result;
    status.textContent=info.scanning?'正在后台盘点，目录可继续浏览':(info.partial?'部分盘点 · ':'最近盘点 · ')+date(info.time*1000)+' · 未展开 '+(info.omitted||0)+' 项';
    body.hidden=unlock.hidden=false;
    const metrics=n('div','sf-metrics'),bar=n('div','sf-bar'),legend=n('div','sf-line sf-legend');
    for(const [name,value,sub] of [['根盘容量',bytes(info.total),'挂载点 /'],['已用空间',bytes(info.used),(100*info.used/info.total).toFixed(1)+'% 已使用'],['可用空间',bytes(info.free),'可用容量'],['已盘点文件',info.files?.toLocaleString()||'—',(info.dirs?.toLocaleString()||'—')+' 个目录']]){
     const metric=n('div');metric.append(n('small','',name),n('strong','',value),n('small','',sub));metrics.append(metric);
    }
    const totals=info.totals||{},other=Math.max(0,info.total-info.free-[1,2,3,4,5].reduce((s,k)=>s+(totals[k]||0),0));
    for(const i of [1,2,3,4,5,0,6]){
     const size=i===0?other:i===6?info.free:totals[i]||0;
     const label=(i===0?'其他与保留':i===6?'可用':labels[i])+' '+bytes(size);
     const seg=n('span'),key=b(label,'',()=>openTab(i===6?0:i));
     seg.style.flex=String(size);seg.style.background=colors[i];seg.title=label;
     key.style.setProperty('--swatch',colors[i]);bar.append(seg);legend.append(key);
    }
    summary.replaceChildren(metrics,bar,legend);
    if(first)await openTab(0);
    else if(tab>=6&&!info.scanning)await load();
    if(info.scanning||!info.time)scanTimer=win.setTimeout(()=>{if(host.isConnected)overview()},2500);
   }catch(e){if(!advanced||id!==scanId)return;status.textContent=e.message;if(!info){body.hidden=unlock.hidden=true;summary.replaceChildren(note('完成初始化后点击「刷新盘点」。此处不会切换到网站进程直接读写。'))}}
  }
  const search=n('input','ac-control'),kind=select('文件类型',[['','全部类型'],['dir','目录'],['file','普通文件'],['blocked','未展开'],['copies','重复候选']]),
    sort=select('排序',[['name','名称 ↑'],['-size','大小 ↓'],['size','大小 ↑'],['-time','修改时间 ↓'],['time','修改时间 ↑']]),
    conflict=select('同名文件',[['skip','同名跳过'],['rename','自动改名'],['replace','覆盖并隔离']]);
  search.type='search';search.placeholder='搜索当前列表中的名称或路径';search.setAttribute('aria-label',search.placeholder);
  filters.append(search,kind,sort,action('刷新列表',()=>load()),selection);
  search.oninput=()=>{win.clearTimeout(timer);timer=win.setTimeout(()=>load(0),260)};
  kind.onchange=sort.onchange=()=>load(0);
  labels.forEach((label,i)=>nav.append(action(label,()=>openTab(i))));
  function branch(directory,label){
   const node=n('details','sf-branch'),caption=n('summary','',label),children=n('div');
   node.append(caption,children);
   node.ontoggle=async()=>{
    if(!node.open||children.childElementCount)return;
    children.append(action('打开此目录',()=>go(directory),'sf-link'));
    async function more(start){
     const result=await apply('list',{path:directory,kind:'dir',offset:start});
     for(const row of result.items)children.append(branch(row.path,row.name));
     const next=start+result.items.length;
     if(next<result.count){
      const link=action('更多子目录',async()=>{await more(next);link.remove()});
      children.append(link);
     }
    }
    try{await more(0)}catch(err){children.append(statusError(err.message))}
   };
   return node;
  }
  function openTab(i){
   tab=i;paths.replaceChildren();
   Array.from(nav.children).forEach((x,k)=>x.setAttribute('aria-pressed',String(i===k)));
   const roots=info.roots[i-1]||['/'];
   if(i===0)paths.append(branch('/','展开目录树'));
   if(i>0&&i<6)roots.forEach(r=>paths.append(action(r,()=>go(r))));
   if(i===6)paths.append(note('≥ 1 MiB 同名同大小候选（最多 1,000 项）及其他前 100 个大文件。核对摘要、引用和镜像后再决定是否整理。'));
   if(i===7)paths.append(action('隔离区',()=>go('/','held')),action('未展开',()=>go('/','skipped')),note('未展开仅列前 500 项。隔离区不自动清空。'));
   return go(roots[0],i===6?'large':i===7?'held':'list');
  }
  function go(target,next='list'){
   path=target;mode=next;if(!working)queue.replaceChildren();search.value=kind.value='';sort.value=mode==='large'?'-size':'name';tell('');return load(0);
  }
  function ref(row){return {path:row.path,version:row.version,id:row.id}}
  function save(blob,name){
   const link=n('a');link.href=win.URL.createObjectURL(blob);link.download=name;link.click();
   win.setTimeout(()=>win.URL.revokeObjectURL(link.href),30000);
  }
  async function inspect(row){
   const result=await apply('digest',ref(row)),d=modal('摘要与引用核查');
   d.append(n('pre','',row.path+'\nSHA-256\n'+result.sha256),note('Resource 命中 '+result.references.Resource+' 条 · SiteSettings 命中 '+result.references.SiteSettings+' 条'),
    note('按完整路径、业务相对路径或摘要匹配，包含回收站。零命中仍须核对发布镜像、脚本和历史下载链接。'));
  }
  async function preview(row,indexed=false){
   const blob=indexed?await apply('index_preview',{ids:[row.id]},true):await apply('preview',ref(row),true),d=modal(row.name);
   if(blob.type.startsWith('audio/')){
    const track=n('audio');track.controls=true;track.src=win.URL.createObjectURL(blob);
    d.addEventListener('close',()=>{track.pause();win.URL.revokeObjectURL(track.src)});d.append(track);return;
   }
   if(blob.type==='image/png'){
    const image=n('img');image.src=win.URL.createObjectURL(blob);image.alt=row.name;
    d.addEventListener('close',()=>win.URL.revokeObjectURL(image.src));d.append(image);
   }else d.append(n('pre','',await blob.text()));
  }
  function join(base,name){return base.replace(/\/$/,'')+'/'+name}
  async function batch(op,rows){
   if(working)return;
   if(!rows.length)throw Error('请先勾选要操作的项目');
   if(rows.some(r=>r.protected)&&!token)throw Error('请先解锁高危区写入');
   let confirm='',dest='';
   if(op==='trash'||op==='purge'){
    confirm=op==='trash'?'移入隔离区':'永久清除 '+rows[0].id.slice(-6);
    const entered=await ask(op==='trash'?'确认移入隔离区':'永久清除后无法还原',rows.map(r=>r.path).join('\n'),'输入「'+confirm+'」确认 '+rows.length+' 项');
    if(entered!==confirm)return;
   }
   if(op==='move'){
    dest=await ask('移动或重命名',rows.map(r=>r.path).join('\n'),rows.length===1?'新绝对路径（包含名称）':'目标目录的绝对路径',rows.length===1?rows[0].path:path);
    if(!dest)return;
   }
   working=true;let done=0;
   try{
    for(const r of rows){
     await apply(op,{...ref(r),confirm,dest:rows.length>1?join(dest,r.name):dest});
     done++;
    }
    tell('已完成 '+done+' 项操作。');
   }catch(e){tell('已完成 '+done+' 项，停止于 '+rows[done].path+' · '+e.message,true)}
   finally{working=false;await load(0)}
  }
  async function load(start=offset){
   if(!advanced&&simple!=='area')return;
   const id=++ticket;
   offset=start;selected.clear();selection.textContent='已选 0 项';
   table.replaceChildren(note('正在读取…'));foot.replaceChildren();tools.replaceChildren();drop.hidden=true;
   try{
    const result=await apply(mode,{path,q:search.value.trim(),kind:kind.value,sort:sort.value.replace(/^-/,''),
     desc:sort.value.startsWith('-'),offset});
    if(id!==ticket)return;
    crumbs.replaceChildren();
    const listing=mode==='list',held=mode==='held',writable=listing&&(!result.protected||token);
    if(listing){
     const base=advanced?'':'/data/auditcabin-files';
     crumbs.append(action(advanced?'根目录':'整理区',()=>go(base||'/')));
     let parent=base;
     for(const name of path.slice(base.length).split('/').filter(Boolean)){
      parent+='/'+name;const target=parent;
      crumbs.append(n('span','','/'),action(name,()=>go(target)));
     }
     crumbs.append(pill(result.protected?(token?'高危区 · 已解锁':'高危区 · 只读'):'整理区 · 可写',!!writable));
    }else crumbs.append(n('strong','',held?'隔离区':mode==='large'?'大文件与重复候选':'未展开'));
    if(writable){
     tools.append(action('新建文件夹',async()=>{
      const name=await ask('新建文件夹',path,'文件夹名称');
      if(!name)return;
      if(name.includes('/'))throw Error('请填写单层目录名');
      await apply('mkdir',{path:join(path,name)});await load(0);
     }),action('上传文件',()=>files.click(),'primary'),action('上传文件夹',()=>folders.click()),conflict);
     drop.hidden=false;
    }
    const pick=()=>Array.from(selected.values());
    if(listing||mode==='large')tools.append(action('打包下载',async()=>{
     const rows=pick();if(!rows.length||rows.some(r=>r.kind!=='file'))throw Error('请选择普通文件，合计不超过 512 MiB');
     save(await apply('zip',{items:rows.map(ref)},true),'FinAxis.zip');
    }),action('移动 / 重命名',()=>batch('move',pick())),action('批量隔离',()=>batch('trash',pick()),'sf-warn'));
    if(held)tools.append(action('还原所选',()=>batch('restore',pick())));
    const grid=n('table','ac-table'),thead=n('thead'),tr=n('tr'),tbody=n('tbody'),th=n('th'),all=n('input');
    all.type='checkbox';all.setAttribute('aria-label','全选本页');th.append(all);tr.append(th);
    for(const label of ['名称 / 路径','大小',held?'隔离时间':'修改时间','属主 / 权限','操作'])tr.append(n('th','',label));
    thead.append(tr);grid.append(thead,tbody);
    const checks=[];
    all.onchange=()=>{const value=all.checked;checks.forEach(box=>{box.checked=value;box.onchange()})};
    for(const row of result.items){
     const line=n('tr'),sel=n('td'),name=n('td'),buttons=n('td'),blocked=row.kind==='blocked',dir=row.kind==='dir';
     if(!blocked){
      const check=n('input');check.type='checkbox';check.setAttribute('aria-label','选择 '+row.name);
      check.onchange=()=>{
       if(check.checked)selected.set(row.id||row.path,row);else selected.delete(row.id||row.path);
       all.indeterminate=!!selected.size&&selected.size<checks.length;
       if(!all.indeterminate)all.checked=selected.size===checks.length;
       selection.textContent='已选 '+selected.size+' 项';
      };
      sel.append(check);checks.push(check);
     }
     const label=(dir?'▸  ':'')+row.name;
     name.append(dir&&!held?action(label,()=>go(row.path),'sf-link'):n('strong','',label));
     if(!listing)name.append(n('small','',row.path));
     if(blocked||row.protected||row.copies>1)name.append(n('small','',blocked?'未展开 · 禁止操作':(row.protected?'高危区 ':'')+(row.copies>1?'同名同大小 × '+row.copies:'')));
     const canWrite=!row.protected||!!token;
     if(held)fileMenu(line,buttons,[
      ['还原',()=>batch('restore',[row]),'quick'],
      canWrite&&['永久清除',()=>batch('purge',[row]),'danger']
     ]);
     else if(!blocked)fileMenu(line,buttons,[
      dir&&['打开文件夹',()=>go(row.path),'folder'],
      !dir&&['预览',()=>preview(row),'quick'],
      !dir&&['下载',async()=>save(await apply('download',ref(row),true),row.name),'quick'],
      !dir&&['核查',()=>inspect(row)],'-',
      canWrite&&['移动 / 重命名',()=>batch('move',[row]),'rename'],
      canWrite&&['隔离',()=>batch('trash',[row]),'danger']
     ]);
     const stamp=held?row.removed:row.time;
     line.append(sel,name,n('td','',dir||blocked?'—':bytes(row.size)),n('td','',stamp?date(stamp*1000):'—'),
      n('td','',blocked?'—':row.uid+':'+row.gid+' / '+row.mode),buttons);
     tbody.append(line);
    }
    if(!checks.length)all.disabled=true;
    table.replaceChildren(grid);
    if(!result.items.length)table.append(note(result.count?'当前页已空，请返回上一页。':'暂无符合条件的项目。'));
    if(start>0)foot.append(action('上一页',()=>load(start-100)));
    foot.append(note('共 '+result.count+' 项 · 第 '+(1+start/100)+' 页'));
    if(result.count>start+100)foot.append(action('下一页',()=>load(start+100)));
   }catch(e){if(ticket===id)table.replaceChildren(statusError(e.message))}
  }
  async function upload(entries,base){
   if(working||!entries.length)return;
   const policy=conflict.value,confirm='覆盖并隔离';
   if(policy==='replace'&&await ask('覆盖前先隔离原件',entries.map(x=>join(base,x.name)).join('\n'),'请输入「'+confirm+'」')!==confirm)return;
   working=true;queue.replaceChildren();let failed=0,skipped=0;
   try{
    for(const {file,name} of entries){
     const line=n('div','sf-line'),progress=n('progress'),state=n('small','','等待');
     line.append(n('span','',name),progress,state);queue.append(line);progress.max=1;progress.value=0;
     try{
      if(file.size>200*1024**2)throw Error('超过 200 MiB');
      const form=new win.FormData();
      for(const [k,v] of Object.entries({path:join(base,name),conflict:policy,confirm,token,file}))form.append(k,v);
      const reply=await api.request(url,{method:'POST',form,progress:v=>{progress.value=v;state.textContent=Math.round(v*100)+'%'}});
      if(reply.skipped)skipped++;
      state.textContent=reply.skipped?'已跳过':'已上传 · '+reply.path;
     }catch(e){failed++;state.textContent=e.message;state.className='admin-error'}
    }
   }finally{
    working=false;tell('上传 '+(entries.length-failed-skipped)+' 项，跳过 '+skipped+' 项，失败 '+failed+' 项。',!!failed);await load(0);
   }
  }
  function picker(folder){
   const input=n('input');input.type='file';input.multiple=true;input.hidden=true;
   if(folder)input.setAttribute('webkitdirectory','');
   input.onchange=()=>{
    const entries=Array.from(input.files,file=>({file,name:file.webkitRelativePath||file.name}));
    input.value='';upload(entries,path).catch(e=>tell(e.message,true));
   };
   body.append(input);return input;
  }
  const files=picker(false),folders=picker(true);
  drop.textContent='拖拽文件或文件夹至此 · 保留层级 · 单文件上限 200 MiB';
  drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};
  drop.ondragleave=()=>drop.classList.remove('over');
  drop.ondrop=async e=>{
   e.preventDefault();drop.classList.remove('over');
   const base=path,entries=[],items=Array.from(e.dataTransfer.items,i=>i.webkitGetAsEntry?.());
   async function visit(entry){
    if(entry.isFile){
     const file=await new Promise((ok,no)=>entry.file(ok,no));entries.push({file,name:entry.fullPath.slice(1)});
    }else if(entry.isDirectory){
     const reader=entry.createReader();
     while(true){
      const batch=await new Promise((ok,no)=>reader.readEntries(ok,no));
      if(!batch.length)break;
      for(const child of batch)await visit(child);
     }
    }
   }
   try{
    if(items.length&&items.every(Boolean)){for(const item of items)await visit(item)}
    else for(const file of e.dataTransfer.files)entries.push({file,name:file.name});
    await upload(entries,base);
   }catch(err){tell(err.message,true)}
  };
  changeMode(false);
 }

 async function settingsPage(container,initial){
  let stale=false;
  var tabs=n('div','ac-switch'),layout=n('div','ac-settings'),summary=n('aside','admin-card ac-summary'),
      parts={},buttons={},saved={},data={},db='',keys=['site','login','mail','formats'].filter(has);
  var labels={overview:'总览',site:'网站资料',login:'注册与登录',mail:'发信邮箱',formats:'投稿与附件'};
  if(api.getUser()?.is_superuser){keys.push('backups','files');labels.backups='配置备份';labels.files='服务器文件'}
  if(has('site')||has('login')){
   var res=await api.request('/api/admin/settings/');data=res.item;db=res.database
  }
  function summarize(){
   summary.replaceChildren(n('h3','','已保存的设置'));
   var rows=[['网站名称',data.site_title],['数据库',db],['允许注册',data.registration_enabled],['邮箱验证',data.email_verification_enabled],['登录有效期',data.session_hours?data.session_hours+' 小时':''],['发信邮箱',saved.mail],[labels.formats,saved.formats]];
   rows.forEach(function(row){
    if(row[1]===undefined||row[1]==='')return;
    var item=n('div');item.append(n('span','',row[0]),n('strong','',typeof row[1]==='boolean'?(row[1]?'开启':'关闭'):row[1]));summary.append(item)
   });
   if(!summary.querySelector('div'))summary.append(note('当前仅显示已授权的设置分类。'))
  }
  function group(key,fields,hint){
   var form=n('form','admin-card ac-config'),inputs={},msg=note(''),actions=n('div','ac-tools');
   form.append(n('h3','',labels[key]),note(hint));
   fields.forEach(function(item){
    var id=item[0],kind=item[2],label=n('label',kind==='checkbox'?'ac-toggle':'admin-field'),
        input=n(kind==='textarea'?'textarea':'input','ac-control');
    if(kind==='textarea')input.rows=4;else input.type=kind||'text';
    input.id='settings-'+id;input.required=kind!=='checkbox';
    if(kind==='number'){input.min=1;input.max=720}
    input.maxLength=kind==='textarea'?1000:60;inputs[id]=input;label.append(n('span','',item[1]),input);form.append(label)
   });
   var save=b('保存'+labels[key],'ac-btn primary');save.type='submit';
   function reset(){
    Object.keys(inputs).forEach(k=>{var x=inputs[k];if(x.type==='checkbox')x.checked=data[k];else x.value=data[k]});
    msg.textContent='';save.disabled=true
   }
   actions.append(save,b('撤销','ac-btn',reset),msg);form.append(actions);reset();
   form.oninput=function(){save.disabled=false;msg.textContent='尚未保存'};
   form.onsubmit=async function(e){
    e.preventDefault();var patch={previous:{}};
    Object.keys(inputs).forEach(function(k){var x=inputs[k];patch.previous[k]=data[k];patch[k]=x.type==='checkbox'?x.checked:x.type==='number'?Number(x.value):x.value});
    save.disabled=true;Array.from(form.elements).forEach(x=>x.disabled=true);
    var ok=false;
    try{
     var result=await api.request('/api/admin/settings/',{method:'PATCH',data:patch});
     Object.keys(inputs).forEach(k=>data[k]=result.item[k]);summarize();reset();msg.textContent='已保存';ok=true
    }catch(err){msg.textContent=err.message}
    finally{Array.from(form.elements).forEach(x=>x.disabled=false);save.disabled=ok}
   };parts[key].append(form)
  }
  async function switchTo(key){
   if(stale&&key!=='backups'){
    try{await settingsPage(container,key)}
    catch(error){container.append(statusError(error.message))}
    return;
   }
   Object.keys(buttons).forEach(k=>buttons[k].setAttribute('aria-pressed',String(k===key)));
   var overview=key==='overview';
   const wide=key==='backups'||key==='files';
   layout.classList.toggle('detail',!overview&&!wide);summary.hidden=overview||wide;
   for(var k of keys)parts[k].hidden=overview?!['site','login'].includes(k):k!==key;
   if(key==='files'&&api.getUser()?.is_superuser){
    if(!parts.files.childElementCount)serverFilesPage(parts.files);
    return;
   }
   if(key==='backups')return configBackupsPage(parts[key],()=>{stale=true});
   if(!overview&&!parts[key].childElementCount){
    var load=key==='mail'?mailSettingsPage:submissionFormatsPage;
    await load(parts[key],function(text){saved[key]=text;summarize()})
   }
  }
  if(keys.some(k=>['site','login'].includes(k)))keys.unshift('overview');
  keys.forEach(function(k){
   buttons[k]=b(labels[k],'ac-btn',()=>switchTo(k));tabs.append(buttons[k]);
   if(k!=='overview'){parts[k]=n('div','ac-section');layout.append(parts[k])}
  });
  keys=keys.filter(k=>k!=='overview');
  if(has('site'))group('site',[['site_title','网站名称'],['site_intro','网站简介','textarea']],'用于站点标题和 Hub 首页介绍。');
  if(has('login'))group('login',[['registration_enabled','允许新用户注册','checkbox'],['email_verification_enabled','注册时验证邮箱','checkbox'],['session_hours','登录有效期（小时）','number']],'登录时长在下次登录后生效。首次激活始终需要邮箱验证。');
  summarize();layout.append(summary);container.replaceChildren(tabs,layout);await switchTo(initial||(buttons.overview?'overview':keys[0]))
 }
 async function visitsPage(container){
  var card=n('section','admin-card ac-card'),title=n('div','ac-tools'),tools=n('form','ac-tools'),
      advanced=n('div','ac-tools'),listing=n('div'),pager=n('div','ac-pages'),message=note(''),
      period=choice('日期',[['','全部日期'],['day','今天'],['week','本周'],['month','本月'],['year','今年'],['custom','自定义日期']]),
      fields={},dates=n('div','ac-inline'),query=new URLSearchParams(),revision=0,person=null,prior=1,page=1,sortKey='entered_at',sortDir='desc';
  const sources=n('div','ac-switch ac-visit-sources'),buttons=new Map(),
        client=choice('客户端',[['','全部客户端'],['web','网页'],['word','WordUpdater'],['excel','Excel-Iterate']]);
  let source='all';
  card.id='ac-visit-log';
  card.addEventListener('cabin-browser-renamed',()=>load(page));
  sources.setAttribute('role','group');sources.setAttribute('aria-label','访问来源');
  for(const [id,label] of [['all','全部'],['web','网站访问'],['addin','加载项使用']]){
   const tab=b(label,'ac-btn',function(){
    if(source===id)return;
    source=id;prior=1;
    buttons.forEach((button,key)=>button.setAttribute('aria-pressed',String(key===source)));
    client.hidden=source==='web';
    client.options[1].hidden=source==='addin';
    if(source==='web'||(source==='addin'&&client.value==='web'))client.value='';
    if(source==='web'||(source==='addin'&&query.get('client')==='web'))query.delete('client');
    fields.browser.hidden=source==='addin';
    if(fields.browser.hidden){fields.browser.value='';query.delete('browser')}
    load(1);
   });
   tab.setAttribute('aria-pressed',String(source===id));buttons.set(id,tab);sources.append(tab);
  }
  function add(target,key,label,type){
   var x=n('input','ac-control');x.type=type||'search';x.placeholder=label;x.setAttribute('aria-label',label);x.maxLength=150;
   fields[key]=x;target.append(x)
  }
  function range(){dates.hidden=period.value!=='custom';fields.start.required=fields.end.required=!dates.hidden}
  tools.append(period,dates);add(dates,'start','开始日期','date');add(dates,'end','结束日期','date');range();period.onchange=range;
  fields.client=client;tools.append(client);
  add(tools,'account','账号');add(tools,'device_name','设备名或浏览器别名');fields.device_name.maxLength=128;
  add(advanced,'ip','IP 地址');add(advanced,'system','系统');add(advanced,'browser','浏览器');
  var roleFilter=choice('角色',[['','全部角色'],...(api.getUser()?.is_superuser?[['superadmin','超级管理员']]:[]),['admin','管理员'],['user','普通用户'],['guest','游客'],['removed','已移除']]),
      multiFilter=choice('多端状态',[['','全部访问记录'],['1','仅看多端账号'],['0','仅看非多端账号']]);
  fields.role=roleFilter;fields.multi_device=multiFilter;
  advanced.append(roleFilter,multiFilter);
  var search=b('查询','ac-btn primary');search.type='submit';
  var more=b('高级查询','ac-btn',function(){advanced.hidden=!advanced.hidden;more.setAttribute('aria-expanded',String(!advanced.hidden))});
  advanced.hidden=true;more.setAttribute('aria-expanded','false');
  tools.append(search,more,b('重置','ac-btn',function(){tools.reset();range();person=null;query=new URLSearchParams();load(1)}),advanced);
  tools.onsubmit=function(e){
   e.preventDefault();query=new URLSearchParams();
   if(period.value)query.set('period',period.value);
   Object.keys(fields).forEach(k=>{if(!fields[k].hidden&&fields[k].value.trim()&&(!dates.hidden||!['start','end'].includes(k)))query.set(k,fields[k].value.trim())});
   load(1)
  };
  message.setAttribute('role','status');
  card.append(title,sources,tools,message,listing,pager);container.append(card);
  async function load(index){
   var request=++revision,params=new URLSearchParams(query);params.set('page',index);
   params.set('source',source);
   if(sortKey){params.set('sort',sortKey);params.set('direction',sortDir)}
   if(person){params.set('person',person.account_id||'legacy');params.set('exact',person.username)}
   listing.inert=pager.inert=true;
   listing.setAttribute('aria-busy','true');
   try{
    var result=await api.request('/api/admin/visits/?'+params);if(request!==revision)return;
    page=result.page;listing.replaceChildren();pager.replaceChildren();
    title.replaceChildren(n('strong','',person?'个人轨迹 · '+person.username:'全站访问明细'));
    if(person)title.append(b('← 返回全站明细','ac-btn',function(){person=null;load(prior)}));
    const cadence={all:'网站按半小时统计，加载项逐次记录登录与启动',web:'同一会话每个固定半小时计一次',addin:'每次登录和启动鉴权成功计一次'};
    title.append(pill('最近 15,000 条',true),note('北京时间 · '+cadence[source]));
    tools.hidden=!!person;
    message.textContent=person?(person.account_id?'当前筛选范围内的账号轨迹':'历史记录仅按当时的用户名匹配'):
     '点击账号查看个人轨迹，展开设备查看详情。'+(source==='all'?'同一账号有多个浏览器或多台加载项电脑时标为多端。':'');
    var body=ledger(listing,[
     {key:'entered_at',label:'访问时间',defaultDir:'desc'},
     {key:'username',label:'账号',defaultDir:'asc'},
     {key:'role',label:'账号角色',defaultDir:'desc'},
     {key:'ip',label:'IP 地址',defaultDir:'asc'},
     {key:'device',label:'设备与浏览器',defaultDir:'asc'},
     {key:'client',label:'来源 / 客户端',defaultDir:'asc'},
     {key:'activity',label:'活跃度 / 多端',defaultDir:'desc'}
    ],{state:{key:sortKey,direction:sortDir},onSort:function(key,dir){sortKey=key;sortDir=dir;load(1)}});
    result.items.forEach(function(item){
     const row=n('tr'),roleCell=n('td'),device=n('td'),details=n('details','visit-agent'),who=n('td'),actCell=n('td','num'),
           label=cabinClientName(item.client,item.version),clientCell=n('td','ac-visit-client',label);
     details.append(n('summary','',item.device),n('small','',item.user_agent));
     if(item.client==='word'||item.client==='excel'){
      const event=item.event==='login'?'手动登录':'启动复核';
      details.append(n('small','',label+' · '+event),n('small','visit-agent-ids','设备编号 '+item.browser));
      clientCell.classList.add('is-addin');
     }else{
      details.append(n('small','visit-agent-ids','浏览器编号 '+(item.browser||'—')+' · 会话编号 '+(item.session||'—')));
     }
     device.append(details);
     if(person)who.textContent=item.username;
     else who.append(b(item.username,'ac-link',function(){prior=page;person=item;load(1)}));
     roleCell.append(pill(item.role_label||'已移除',item.role==='superadmin'||item.role==='admin'));
     const metrics=[];
     if(source!=='addin')metrics.push('浏览器 '+item.browser_count);
     if(source!=='web')metrics.push('加载项电脑 '+item.computer_count);
     actCell.append(n('span',item.multi_device?'ac-visit-multi':'ac-visit-single',item.visit_count+' 次'+(item.multi_device?' · 多端':'')),
                    n('small','',metrics.join(' · ')));
     row.append(n('td','num',siteDate(item.entered_at)),who,roleCell,n('td','num',item.ip||'—'),device,clientCell,actCell);
     body.append(row)
    });
    if(!result.total)listing.append(note('没有符合条件的访问记录。'));
    pages(pager,result,load)
   }catch(e){if(request===revision){message.textContent=e.message;person=null;title.replaceChildren();tools.hidden=false;listing.replaceChildren();pager.replaceChildren()}}
   finally{if(request===revision){listing.inert=pager.inert=false;listing.removeAttribute('aria-busy')}}
  }
  await load(1)
 }
 function buildNavigationPreview(){
  var section=n('section','admin-card admin-navigation-preview'),tree=doc.getElementById('resource-tree').cloneNode(true);
  section.id='navigation-inline-preview';section.hidden=true;
  tree.removeAttribute('id');tree.classList.add('navigation-preview-tree');
  tree.querySelectorAll('a').forEach(function(link){
   link.target='_blank';link.rel='noopener';link.removeAttribute('aria-current');
  });
  section.append(n('h2','','导航窗格预览'),tree);
  return section;
 }
 function editDownloads(item,category){
  editor('下载设置 · '+item.name,function(){
   field('直接下载地址','direct_download_url',item.direct_download_url||'',{hint:item.uploaded?'留空时使用通过审核的投稿文件。':'可填 HTTPS 链接或与文件名对应的站内地址。留空时使用已启用的附件。'});
   field('百度网盘地址','baidu_download_url',item.baidu_download_url||'',{hint:'填写百度网盘 HTTPS 分享链接。'});
   field('下载文件名','filename',item.filename||'',{readonly:item.uploaded});
   if(item.builtin)field('直链安装包版本','direct_download_version',item.direct_download_version||'',{hint:'填写三段版本号，例如 1.0.1。'});
   else field('文件版本','version',item.version==='待补充'?'':item.version||'',{maxLength:40,hint:'填写三段版本号，例如 1.0.1。'});
  },async function(data){
   await api.request('/api/admin/resources/'+item.id+'/download-settings/',{method:'PATCH',data:data});
   reloadCategory(category);
  });
 }
 function chooseAttachment(item,category,attachment){
  const endpoint='/api/admin/release-downloads/'+item.id+'/',versions=attachment.versions||[];
  let target=null,file,version,notes,heading,reset;
  function edit(v){
   if(saveButton.disabled)return;
   target=v;file.value='';file.required=!v;
   version.value=v?.version||'';version.readOnly=!!v;
   notes.value=v?.notes||'';
   heading.textContent=v?'编辑 v'+v.version:'上传新版本';
   reset.hidden=!v;saveButton.textContent=v?'保存修改':'上传并发布';
   if(v)notes.focus();
  }
  async function remove(v){
   if(saveButton.disabled||!win.confirm('删除 '+item.name+' v'+v.version+' 的下载附件？版本历程文字会保留。'))return;
   saveButton.disabled=true;
   try{
    await api.request(endpoint,{method:'DELETE',data:{target:v.id}});
    closeEditor();reloadCategory(category);
   }catch(e){saveButton.disabled=false;notify(e.message)}
  }
  editor('更新附件 · '+item.name,function(){
   const list=n('div','ac-versions'),top=n('div','ac-version-top');
   top.append(n('strong','','已上架版本'),pill(versions.length+' / 3'));
   list.append(top);
   versions.forEach((v,i)=>{
    const row=n('div','ac-version'),meta=n('div'),actions=n('div','ac-inline');
    meta.append(n('strong','','v'+v.version+' '));
    if(!v.available)meta.append(pill('文件缺失'));
    else if(!i)meta.append(pill('最新',true));
    const size=v.size?cabinFileSize(v.size):'';
    meta.append(n('span','',v.filename),n('small','',[size,date(v.published_at)].filter(Boolean).join(' · ')));
    if(v.notes){const excerpt=n('small','ac-version-note',v.notes);excerpt.title=v.notes;meta.append(excerpt)}
    actions.append(b('编辑 / 替换','ac-btn',()=>edit(v)),b('删除','ac-btn danger',()=>remove(v)));
    row.append(meta,actions);list.append(row);
   });
   if(!versions.length)list.append(note('还没有上架附件。'));
   list.append(note('按版本号从高到低保留 3 份。同版本上传会替换原件，超出上限时移除最旧版本的附件。'));
   heading=n('strong');reset=b('返回新增','ac-btn',()=>edit(null));
   const bar=n('div','ac-version-top');bar.append(heading,reset);fields.append(list,bar);
   file=field('本地文件','file','',{type:'file',hint:'单份上限 250 MiB。编辑时留空可仅修改说明。'});
   version=field('文件版本','version','',{required:true,maxLength:40,hint:'填写三段版本号，例如 1.0.1。'});
   notes=field(item.builtin?'更新说明':'更新说明（选填）','release_notes','',{type:'textarea',rows:4,maxLength:4000,required:item.builtin,
    hint:item.builtin?'同步至插件版本历程。':''});
   edit(null);
  },async function(data){
   const tag=data.version.trim(),release_notes=data.release_notes||'';
   if(!data.file){
    if(!target)throw Error('请选择要上传的文件。');
    await api.request(endpoint,{method:'PATCH',data:{target:target.id,release_notes}});
   }else{
    if(!target&&versions.some(v=>v.version===tag.replace(/^v/,''))&&!win.confirm('该版本已有附件，确定替换吗？'))throw Error('已取消替换。');
    const payload=new win.FormData();
    payload.append('file',data.file);payload.append('version',tag);
    payload.append('release_notes',release_notes);
    if(target)payload.append('target',target.id);
    const task=transfers.start(item.name,[data.file]);
    try{
     await api.request(endpoint,{method:'POST',form:payload,progress:task.file(data.file,0)});
     task.finish('已上传更新');
    }catch(error){
     task.finish(error.message,true);
     throw error;
    }
   }
   reloadCategory(category);
  });
 }
 async function editPolicy(source,kind,id,name,visibility,onSave){
  var endpoint='/api/admin/download-policy/'+kind+'/'+id+'/',request=++editorRequest,route=win.location.hash;
  function ownsEditor(){return request===editorRequest&&source.isConnected&&route===win.location.hash}
  try{
   var current=await api.request(endpoint);
   if(!ownsEditor())return;
   editor((visibility?'可见度设置':'下载密码')+' · '+name,function(){
    if(visibility){
     var audience=field('可见范围','audience',current.audience,{options:[
      ['all','全部登录用户'],['admin','仅管理员'],['selected','指定用户及管理员']
     ],hint:'上级文件夹的可见范围也适用于其中的内容。'});
     var users=field('授权账号','users',current.users.join('\n'),{type:'textarea',hint:'每行填写一个用户名，也可用逗号分隔。'});
     function toggle(){users.closest('.admin-field').hidden=audience.value!=='selected'}
     audience.addEventListener('change',toggle);toggle();
    }else{
     var description=current.password_set?'已设置独立密码。':current.inherited_password?'当前继承密码。':'当前无需下载密码。';
     fields.append(note(description));
     field('新密码','password','',{type:'password',maxLength:128,hint:'输入新密码可替换现有密码。'});
     if(current.password_set)field('清除独立密码','clear_password',false,{type:'checkbox',
      hint:'清除后，如上级有密码则继续继承。'});
    }
   },async function(data){
    if(visibility)data.users=data.users.split(/[\n,，]+/).map(function(value){return value.trim()}).filter(Boolean);
    else{
     if(!data.password&&!data.clear_password)throw new Error('请输入新密码或选择清除独立密码');
     data={password:data.clear_password?'':data.password};
    }
    var result=await api.request(endpoint,{method:'PATCH',data:data});
    if(onSave)onSave(result);
    notify(visibility?'可见度已保存':'下载密码已保存');
   });
  }catch(error){if(ownsEditor())notify(error.message)}
 }
 var visibilityLabels={all:'全部登录用户',admin:'仅管理员',selected:'指定用户'};
 function libraryVisibility(item){
  return item.visibility_status==='inherited'?'继承上级':visibilityLabels[item.audience]||visibilityLabels.all;
 }
 function openAdminOwner(items,refresh){
  if(!items||!items.length)return;
  cabinOwnerEditor(doc,win,api,{
   targets:items.map(function(item){
    return {
     type:item.resource?'resource':'learning',
     id:item.resource||item.id,
     name:item.name,
     kind:item.kind,
     owner:item.owner,
     person:item.person,
     has_invoice_doc:!!item.has_invoice_doc,
     invoice_kind:item.invoice_kind||'',
     in_invoice_folder:!!item.can_edit_invoice
    };
   }),
   access:api.downloadAccess,
   onSaved:async function(res){
    var parts=['已修改 '+res.updated+' 项上传人为 '+(res.owner||'目标账号')];
    if(res.synced_attachments)parts.push('同步关联附件 '+res.synced_attachments+' 份');
    if(res.synced_children)parts.push('同步子项 '+res.synced_children+' 个');
    if(res.failed)parts.push('失败 '+res.failed+' 项');
    notify(parts.join('，'));
    if(refresh)await refresh();
   }
  });
 }
 function openAdminInvoice(item,refresh){
  if(!item||item.kind==='folder')return;
  cabinInvoiceCorrector(doc,win,api,{
   target_type:item.resource?'resource':'learning',
   target_id:item.resource||item.id,
   record_id:item.invoice_record_id||undefined,
   access:api.downloadAccess,
   lockKind:item.resource?'resource':'learning',
   lockId:item.resource||item.id,
   lockName:item.name,
   onSaved:async function(res){
    var parts=['发票信息已保存'];
    if(res.filename&&res.filename!==item.name)parts.push('文件名已更新为 '+res.filename);
    if(res.synced_attachments&&res.synced_attachments.length)parts.push('同步更新 '+res.synced_attachments.length+' 份关联附件');
    if(res.verify_warning)parts.push('重新验真提示：'+res.verify_warning);
    notify(parts.join('；'));
    if(refresh)await refresh();
   }
  });
 }
 function libraryTable(target,sortable,sortState,batchOpts){
  var batch=null;
  if(has('invoice_correct')&&batchOpts&&batchOpts.onOwner){
   batch=createCabinBatchSelection(doc,'',null,{
    extraActions:[{
     label:'批量修改上传人',
     className:'batch-owner-btn',
     visible:function(){return true},
     enabled:function(items){return items.length>0},
     run:function(items){batchOpts.onOwner(items)}
    }]
   });
   target.append(batch.element);
  }
  var wrap=n('div','learning-listing'),table=n('table','learning-table admin-library-table'),
      head=n('thead'),header=n('tr'),body=n('tbody'),marks=[],state=sortState||{key:'index',direction:'asc'};
  if(batch){
   var selTh=n('th','learning-select-col');selTh.scope='col';selTh.setAttribute('aria-label','选择');
   header.append(selTh);
   body.batchSelection=batch;
  }
  [['index','索引号','asc'],['name','名称','asc'],['modified','修改时间','desc'],['type','文件类型','asc'],
   ['size','文件大小','desc'],['owner','上传人','asc'],['visibility','可见度','desc'],['','操作','']].forEach(function(column){
   var th=n('th',column[0]?'learning-col-'+column[0]:'');th.scope='col';
   if(sortable&&column[0]){
    marks.push(makeSortButton(th,column[1],column[0],column[2],state,function(key,dir){
     state.key=key;state.direction=dir;syncSortMarks(marks,state);sortable(key,th,dir);
    }));
   }else th.textContent=column[1];
   header.append(th);
  });
  head.append(header);table.append(head,body);wrap.append(table);target.append(wrap);
  return body;
 }
 function putLibraryRow(body,item,title,visibility,category,refresh,choices){
  const row=n('tr'),actions=n('div','admin-row-actions'),folder=item.kind==='folder';
  // Preserve the expanded branch across a sort, page refresh, upload or rename.
  const expanded=body.expandedAttachments||(body.expandedAttachments=new Set());
  const selectable=!!body.batchSelection;
  const extra=cabinFileAttachments(doc,win,api,{item,title,refresh,admin:true,selectable,expanded,access:api.downloadAccess,library:category.id,transfers,notify});
  const menu=[];
  if(folder){
   menu.push({label:'打开文件夹',run:choices.open},{label:'下载文件夹',run:extra.archive});
   actions.append(b('下载文件夹','text-link button-quiet',event=>extra.archive(event.currentTarget)));
  }else{
   if(item.preview){
    menu.push({label:'预览',run:extra.preview});
    actions.append(b('预览','text-link button-quiet',event=>extra.preview(event.currentTarget)));
   }
   const download=item.resource?api.downloadCatalogResource(item.resource,item.name):
    a(T.learning_download,'/downloads/learning/'+item.id,'text-link button-quiet');
   if(download){
    download.dataset.downloadName=item.name;actions.append(download);
    menu.push({label:T.learning_download,run:()=>download.click()});
   }
   menu.push(...extra.actions);
  }
  const policy=visibility=>source=>editPolicy(source,item.resource?'resource':'learning',item.resource||item.id,item.name,visibility,choices.policy);
  const canCorrect=has('invoice_correct');
  if(canCorrect){
   menu.push('-',{label:'修改上传人',run:()=>openAdminOwner([item],refresh)});
   if(!folder&&(item.can_edit_invoice||item.has_invoice_doc)){
    menu.push({label:'修改发票信息',run:()=>openAdminInvoice(item,refresh)});
   }
  }
  menu.push('-',{label:'编辑与重命名',rename:true,run:choices.edit},
   has('rules')&&choices.rule&&{label:'文件夹规则',run:choices.rule},
   has('publish')&&choices.downloads&&{label:'下载设置',run:choices.downloads},
   has('publish')&&choices.release&&{label:'更新附件',run:choices.release},
   has('access')&&{label:'下载密码',run:policy(false)},
   has('access')&&{label:'可见度设置',run:policy(true)},
   '-',{label:'移入回收站',danger:true,run:choices.remove});
  let checkEl=null;
  if(selectable){
   const selTd=n('td','learning-select-col');
   checkEl=body.batchSelection.add(item,true);
   selTd.append(checkEl);
   row.append(selTd);
  }
  actions.append(cabinRowMenu(doc,win).bind(row,menu,{checked:checkEl?()=>checkEl.checked:undefined,openFolder:folder&&choices.open}));
  row.append(n('td','num learning-col-index',item.index_number||'—'));
  var name=n('td','admin-library-name');name.append(title);
  const author=n('td');
  if(canCorrect)author.append(cabinOwnerButton(doc,item,()=>openAdminOwner([item],refresh)));
  else author.append(cabinPerson(item,doc));
  row.append(name,n('td','',date(item.updated_at)),n('td','',item.file_type||'—'),
   n('td','num',item.size==null&&item.resource?'未记录':cabinFolderSizeLabel(item)),author,visibility);
  var controls=n('td');controls.append(actions);row.append(controls);body.append(row,...extra.rows);
 }
 async function resourcesPage(container,subview){
  if(has('music')){
   var links=n('div','ac-switch'),music=subview==='music'||(!has('resources')&&!has('rules'));
   if(has('resources')||has('rules'))links.append(a('资源目录','#admin/resources','ac-btn'+(music?'':' primary')));
   links.append(a('音乐盒','#admin/resources/music','ac-btn'+(music?' primary':'')));container.append(links);
   if(music)return musicSettingsPage(container)
  }
  var data=await Promise.all([
   has('resources')?api.request('/api/admin/categories/'):{items:[]},has('resources')?api.request('/api/admin/resources/'):{items:[],learning_root_count:0},has('resources')?api.request('/update/manifest.json'):{files:[]},
   has('publish')?api.request('/api/admin/release-downloads/'):{items:[]},has('rules')?api.request('/api/admin/folder-rules/'):{items:[]}
  ]);
  var categories=data[0].items,resources=data[1].items,metadata=data[2].files,
      folderRules=data[4].items||[],
      resourceIndex=new Map(resources.map(function(item){return [item.id,item]})),
      attachments=new Map(data[3].items.map(function(item){return [item.id,item]})),
      tabTitles={addins:T.nav_addins,skills:T.nav_skills,tools:T.nav_tools,learning:T.nav_learning},
      tabOrder=Object.keys(tabTitles), buttons=new Map(),lastCategory=subview;
  try{lastCategory=lastCategory||win.sessionStorage.getItem('auditcabin-open-admin-category');win.sessionStorage.removeItem('auditcabin-open-admin-category')}catch(error){}
  var sections=categories.map(function(category){return {
   category:category,title:tabTitles[category.id]||category.name,
   items:resources.filter(function(item){return item.category===category.id})
  }});
  var learningCount=n('small','num',data[1].learning_root_count+' 项'),
      rulesCount=n('small','num',folderRules.length+' 套'),
      rulesNames=n('span','admin-group-names');
  function syncRulesCard(){
   rulesCount.textContent=folderRules.length+' 套';
   rulesNames.replaceChildren();
   if(folderRules.length){
    folderRules.slice(0,3).forEach(function(item){rulesNames.append(n('span','',item.name))});
    if(folderRules.length>3)rulesNames.append(n('span','','等 '+folderRules.length+' 套'));
   }else rulesNames.append(n('span','','设置文件命名字段与接收类型'));
  }
  syncRulesCard();
  sections.push({category:{id:'learning',icon:'guide'},title:T.nav_learning,items:[]});
  sections.sort(function(first,second){
   function rank(item){return Object.hasOwn(tabTitles,item.category.id)?tabOrder.indexOf(item.category.id):tabOrder.length}
   return rank(first)-rank(second);
  });
  var head=n('div','admin-toolbar'),card=n('section','admin-card admin-resource-overview'),
      chooser=n('div','admin-resource-groups'),detail=n('section','admin-card admin-resource-detail'),sectionSequence=0;
  chooser.setAttribute('role','group');chooser.setAttribute('aria-label','资源分类');
  detail.id='admin-selected-group';
  head.append(n('h3','','分类与资源'),b('新增分类','auth-button',function(){categoryEditor(null)}));
  card.append(head,chooser);container.append(card,detail);
  sections.forEach(function(section){
   var category=section.category,choice=b('','admin-resource-group',function(){showGroup(section)}),
       top=n('span','admin-group-card-heading'),names=n('span','admin-group-names');
   choice.setAttribute('aria-controls',detail.id);
   top.append(icon(category.icon,'•',true),n('strong','',section.title));
   top.append(category.id==='learning'?learningCount:n('small','num',section.items.length+' 项'));
   if(section.items.length){
    section.items.slice(0,3).forEach(function(item){names.append(n('span','',item.name))});
    if(section.items.length>3)names.append(n('span','','等 '+section.items.length+' 项'));
   }else names.append(n('span','',category.id==='learning'?'管理文件、文件夹和下载权限':'暂无资源'));
   choice.append(top,names);buttons.set(category.id,choice);chooser.append(choice);
  });
  var rulesChoice=b('','admin-resource-group',function(){showFolderRules()}),
      rulesTop=n('span','admin-group-card-heading');
  rulesChoice.setAttribute('aria-controls',detail.id);
  rulesTop.append(icon('tools','•',true),n('strong','','规则文件夹'),rulesCount);
  rulesChoice.append(rulesTop,rulesNames);
  if(has('rules')){buttons.set('folder-rules',rulesChoice);chooser.append(rulesChoice)}
  if(!has('resources'))chooser.replaceChildren(rulesChoice);
  async function reloadFolderRules(){
   var res=await api.request('/api/admin/folder-rules/');
   folderRules=res.items||[];
   syncRulesCard();
   return folderRules;
  }
  function editFolderRule(rule,asCopy){
   var editingExisting=!!(rule&&!asCopy);
   var draftFields=rule&&rule.fields&&rule.fields.length
    ?rule.fields.map(function(f){return {key:asCopy?'':f.key,label:f.label,field_type:f.field_type||'text',required:!!f.required,placeholder:f.placeholder||''}})
    :[{key:'',label:'',field_type:'text',required:true,placeholder:''}];
   var sepInput=null,limitToggle=null,extInput=null,extWrap=null,fieldList=null,previewBox=null,sepButtons=[],extChips=[];
   var commonExts=['pdf','xlsx','xls','docx','png','jpg','zip','md'];
   function parseExtInput(){
    return (extInput?.value||'').split(/[,，;\s；]+/).map(function(x){return x.trim().toLowerCase().replace(/^\.+/,'')}).filter(function(x,i,arr){return x&&arr.indexOf(x)===i});
   }
   function syncChips(){
    var selected=parseExtInput();
    extChips.forEach(function(entry){entry.btn.setAttribute('aria-pressed',String(selected.indexOf(entry.ext)>=0))});
    var sep=sepInput?sepInput.value:'—';
    sepButtons.forEach(function(entry){entry.btn.setAttribute('aria-pressed',String(sep===entry.value))});
   }
   function updatePreview(){
    if(!previewBox)return;
    var sep=sepInput.value||'—';
    var valid=draftFields.filter(function(f){return f.label.trim()});
    var types=limitToggle.checked?parseExtInput():[];
    var ext=types.length?'.'+types[0]:'.pdf';
    var fmt=valid.map(function(f){return f.label.trim()+(f.required?'':'（选填）')}).join(sep);
    function sampleFor(f){return f.field_type==='date'?'20261222':f.field_type==='number'?'1280.50':f.label.trim()}
    var fullSample=valid.length?valid.map(sampleFor).join(sep)+ext:'请至少填写 1 个字段名称';
    var reqOnly=valid.filter(function(f){return f.required});
    var reqSample=reqOnly.length&&reqOnly.length<valid.length?reqOnly.map(sampleFor).join(sep)+ext:'';
    previewBox.replaceChildren();
    var line1=n('div','','命名格式：');line1.append(n('strong','',fmt||'—'));
    var line2=n('div','','完整示例：');line2.append(n('strong','',fullSample));
    previewBox.append(line1,line2);
    if(reqSample){var line3=n('div','','选填留空示例：');line3.append(n('strong','',reqSample));previewBox.append(line3)}
    previewBox.append(n('div','','接收类型：'+(limitToggle.checked?(types.length?types.map(function(e){return '.'+e}).join('、'):'请至少填写或勾选 1 个文件后缀'):'不限文件类型')));
    syncChips();
   }
   function renderFieldRows(){
    fieldList.replaceChildren();
    draftFields.forEach(function(entry,idx){
     var row=n('div','admin-rule-field-row');
     var idxSpan=n('span','admin-rule-idx','#'+(idx+1));
     var labelInput=n('input');labelInput.type='text';labelInput.maxLength=30;labelInput.required=true;
     labelInput.placeholder='字段名（如 姓名）';labelInput.value=entry.label;
     labelInput.setAttribute('aria-label','第 '+(idx+1)+' 个字段名称');
     labelInput.addEventListener('input',function(){entry.label=labelInput.value;updatePreview()});
     var typeSelect=n('select');typeSelect.setAttribute('aria-label','第 '+(idx+1)+' 个字段格式类型');
     [['text','普通文本'],['date','日期'],['number','数字/金额']].forEach(function(pair){
      var o=n('option','',pair[1]);o.value=pair[0];typeSelect.append(o);
     });
     typeSelect.value=entry.field_type||'text';
     typeSelect.addEventListener('change',function(){entry.field_type=typeSelect.value;updatePreview()});
     var reqLabel=n('label','admin-rule-field-req'),reqCheck=n('input');
     reqCheck.type='checkbox';reqCheck.checked=!!entry.required;
     reqCheck.addEventListener('change',function(){entry.required=reqCheck.checked;updatePreview()});
     reqLabel.append(reqCheck,n('span','','必填'));
     var hintInput=n('input');hintInput.type='text';hintInput.maxLength=60;
     hintInput.placeholder='填写提示（选填）';hintInput.value=entry.placeholder||'';
     hintInput.setAttribute('aria-label','第 '+(idx+1)+' 个字段填写提示');
     hintInput.addEventListener('input',function(){entry.placeholder=hintInput.value});
     var ops=n('div','admin-rule-field-ops');
     var up=b('↑','button btn sm',function(){
      if(idx===0)return;var t=draftFields[idx-1];draftFields[idx-1]=draftFields[idx];draftFields[idx]=t;renderFieldRows();
     });up.disabled=idx===0;up.title='上移';up.setAttribute('aria-label','上移字段');
     var down=b('↓','button btn sm',function(){
      if(idx===draftFields.length-1)return;var t=draftFields[idx+1];draftFields[idx+1]=draftFields[idx];draftFields[idx]=t;renderFieldRows();
     });down.disabled=idx===draftFields.length-1;down.title='下移';down.setAttribute('aria-label','下移字段');
     var del=b('×','button btn sm',function(){
      if(draftFields.length<=1)return;draftFields.splice(idx,1);renderFieldRows();
     });del.disabled=draftFields.length<=1;del.title='删除字段';del.setAttribute('aria-label','删除字段');
     ops.append(up,down,del);
     row.append(idxSpan,labelInput,typeSelect,reqLabel,hintInput,ops);
     fieldList.append(row);
    });
    updatePreview();
   }
   editor(editingExisting?'编辑规则文件夹 · '+rule.name:'新建规则文件夹',function(){
    field('规则名称','name',rule?(asCopy?rule.name+' 副本':rule.name):'',{required:true,maxLength:80,hint:'例如：PDF 发票命名规则、合同归档规则。'});
    field('规则说明（选填）','description',rule?rule.description:'',{maxLength:240,hint:'展示在对应文件夹顶部，方便上传者理解填写要求。'});
    var sepWrap=n('div','admin-field'),sepLabel=n('label','','字段连接符');
    sepInput=n('input');sepInput.type='text';sepInput.maxLength=4;sepInput.required=true;sepInput.value=rule?rule.separator:'—';
    sepInput.id='admin-rule-separator';sepLabel.htmlFor=sepInput.id;
    sepInput.addEventListener('input',updatePreview);
    var sepBar=n('div','admin-rule-sep-bar');
    [['—','— 全角破折号'],['-','- 短横线'],['_','_ 下划线'],['·','· 间隔号']].forEach(function(pair){
     var chip=b(pair[1],'admin-rule-chip',function(){sepInput.value=pair[0];updatePreview()});
     sepButtons.push({value:pair[0],btn:chip});sepBar.append(chip);
    });
    sepWrap.append(sepLabel,sepInput,sepBar,note('默认使用“—”连接各字段；选填字段留空时自动跳过，不产生多余连接符。'));
    fields.append(sepWrap);
    var hasExts=!!(rule&&rule.allowed_extensions&&rule.allowed_extensions.length);
    limitToggle=field('限制可上传的文件类型','limit_extensions',hasExts,{type:'checkbox',hint:'勾选后仅接收下方指定后缀的文件，未勾选则不限制文件类型。'});
    extWrap=n('div','admin-field');
    var extLabel=n('label','','允许接收的文件后缀');
    extInput=n('input');extInput.type='text';extInput.id='admin-rule-extensions';extLabel.htmlFor=extInput.id;
    extInput.placeholder='例如：pdf, xlsx（用逗号或空格分隔）';
    extInput.value=hasExts?rule.allowed_extensions.join(', '):'';
    extInput.addEventListener('input',updatePreview);
    var chipBar=n('div','admin-rule-ext-chips');
    commonExts.forEach(function(ext){
     var chip=b(ext.toUpperCase(),'admin-rule-chip',function(){
      var current=parseExtInput(),pos=current.indexOf(ext);
      if(pos>=0)current.splice(pos,1);else current.push(ext);
      extInput.value=current.join(', ');updatePreview();
     });
     extChips.push({ext:ext,btn:chip});chipBar.append(chip);
    });
    extWrap.append(extLabel,extInput,chipBar);
    function toggleExt(){extWrap.hidden=!limitToggle.checked;updatePreview()}
    limitToggle.addEventListener('change',toggleExt);
    fields.append(extWrap);
    var fieldsSection=n('div','admin-field'),fieldsHead=n('div','admin-rule-fields-head');
    fieldsHead.append(n('label','','命名字段（按顺序拼接，至少 1 个必填）'),b('+ 添加字段','button btn sm',function(){
     if(draftFields.length>=12){notify('最多设置 12 个命名字段');return}
     draftFields.push({key:'',label:'',field_type:'text',required:true,placeholder:''});
     renderFieldRows();
     var last=fieldList.querySelector('.admin-rule-field-row:last-child input[type="text"]');if(last)last.focus();
    }));
    fieldList=n('div','admin-rule-fields-list');
    fieldsSection.append(fieldsHead,fieldList);
    fields.append(fieldsSection);
    previewBox=n('div','admin-rule-preview-box');
    fields.append(previewBox);
    toggleExt();
    renderFieldRows();
   },async function(data){
    var exts=limitToggle.checked?parseExtInput():[];
    if(limitToggle.checked&&!exts.length)throw new Error('勾选限制文件类型后，请至少填写或选择一个允许的文件后缀');
    if(!draftFields.some(function(f){return f.required}))throw new Error('至少需要将一个命名字段设为必填');
    var payload={
     name:data.name,description:data.description,separator:sepInput.value,
     allowed_extensions:exts,
     fields:draftFields.map(function(f){return {key:f.key||'',label:f.label,field_type:f.field_type,required:!!f.required,placeholder:f.placeholder||''}})
    };
    await api.request('/api/admin/folder-rules/'+(editingExisting?rule.id+'/':''),{method:editingExisting?'PATCH':'POST',data:payload});
    await reloadFolderRules();
    showFolderRules();
    notify(editingExisting?'规则文件夹已更新':'规则文件夹已创建');
   });
  }
  function showFolderRules(){
   ++sectionSequence;
   buttons.forEach(function(choice,id){choice.setAttribute('aria-pressed',String(id==='folder-rules'))});
   var headBar=n('div','admin-toolbar'),heading=n('div'),controls=n('div','admin-row-actions'),listWrap=n('div','admin-resource-list');
   heading.append(n('h3','','规则文件夹'),n('small','admin-group-detail-meta',folderRules.length+' 套规则 · 嵌套目录中层级越深（子文件夹）规则优先级越高'));
   controls.append(b('新建规则文件夹','auth-button',function(){editFolderRule(null,false)}));
   headBar.append(heading,controls);
   detail.replaceChildren(headBar,listWrap);
   if(!folderRules.length){
    listWrap.append(note('尚未设置任何规则文件夹。点击右上角「新建规则文件夹」配置命名字段与允许上传的文件类型，随后即可在新建或编辑文件夹时应用。'));
    return;
   }
   var wrap=n('div','admin-table-wrap'),table=n('table','admin-table admin-folder-rules-table'),thead=n('thead'),tr=n('tr'),tbody=n('tbody');
   var ruleSort={key:'',direction:'asc'},ruleMarks=[];
   function ruleTypesText(rule){
    return rule.allowed_extensions&&rule.allowed_extensions.length
     ?rule.allowed_extensions.map(function(e){return e.toUpperCase()}).join('、'):'不限类型';
   }
   function renderRuleRows(){
    var ordered=folderRules.slice();
    if(ruleSort.key){
     ordered.sort(function(x,y){
      var cmp=0;
      if(ruleSort.key==='count')cmp=(x.folder_count||0)-(y.folder_count||0);
      else{
       var xv=ruleSort.key==='name'?x.name:ruleSort.key==='format'?(x.format_summary||''):ruleTypesText(x);
       var yv=ruleSort.key==='name'?y.name:ruleSort.key==='format'?(y.format_summary||''):ruleTypesText(y);
       cmp=String(xv).localeCompare(String(yv),'zh-CN',{numeric:true,sensitivity:'base'});
      }
      return ruleSort.direction==='desc'?-cmp:cmp;
     });
    }
    tbody.replaceChildren();
    ordered.forEach(function(rule){
     var row=n('tr');
     var nameTd=n('td'),nameMeta=n('div','admin-rule-table-meta');
     nameMeta.append(n('strong','',rule.name));
     if(rule.description)nameMeta.append(n('small','',rule.description));
     nameTd.append(nameMeta);
     var fmtTd=n('td'),fmtMeta=n('div','admin-rule-table-meta');
     fmtMeta.append(n('span','',rule.format_summary),n('small','','连接符「'+rule.separator+'」 · 示例：'+rule.example));
     fmtTd.append(fmtMeta);
     var opsTd=n('td','admin-row-actions');
     opsTd.append(
      b('编辑','button btn sm',function(){editFolderRule(rule,false)}),
      b('管理','button btn sm',function(event){manageFolderRuleFolders(event.currentTarget,rule)}),
      b('删除','admin-link-button danger',async function(){
       if(!win.confirm('确认删除规则文件夹「'+rule.name+'」？'))return;
       try{
        await api.request('/api/admin/folder-rules/'+rule.id+'/',{method:'DELETE'});
        await reloadFolderRules();showFolderRules();notify('规则已删除');
       }catch(error){notify(error.message)}
      })
     );
     row.append(nameTd,fmtTd,n('td','',ruleTypesText(rule)),n('td','num',(rule.folder_count||0)+' 个'),opsTd);
     tbody.append(row);
    });
    syncSortMarks(ruleMarks,ruleSort);
   }
   [['name','规则名称','asc'],['format','命名格式与示例','asc'],['types','接收文件类型','asc'],['count','已应用文件夹','desc']].forEach(function(col){
    var th=n('th');th.scope='col';
    ruleMarks.push(makeSortButton(th,col[1],col[0],col[2],ruleSort,function(key,dir){ruleSort.key=key;ruleSort.direction=dir;renderRuleRows()}));
    tr.append(th);
   });
   var opsTh=n('th','','操作');opsTh.scope='col';tr.append(opsTh);
   thead.append(tr);table.append(thead,tbody);wrap.append(table);listWrap.append(wrap);
   renderRuleRows();
  }
  async function manageFolderRuleFolders(source,rule){
   var endpoint='/api/admin/folder-rules/'+rule.id+'/folders/',req=++editorRequest,route=win.location.hash;
   function owns(){return req===editorRequest&&source.isConnected&&route===win.location.hash}
   try{
    var payload=await api.request(endpoint);
    if(!owns())return;
    var ruleInfo=payload.rule||rule,ruleId=ruleInfo.id,folders=payload.folders||[],libraries=payload.libraries||[];
    var folderById=new Map(),childrenByParent=new Map();
    folders.forEach(function(f){folderById.set(f.id,f)});
    folders.forEach(function(f){
     if(f.parent_id&&folderById.has(f.parent_id)){
      var kids=childrenByParent.get(f.parent_id);
      if(!kids){kids=[];childrenByParent.set(f.parent_id,kids)}
      kids.push(f.id);
     }
    });
    var hasNested=childrenByParent.size>0,expanded=new Set();
    var draft=new Map();
    function resetDraft(){
     draft.clear();
     folders.forEach(function(f){draft.set(f.id,{mode:f.rule_mode,ruleId:f.folder_rule_id||'',ruleName:f.folder_rule_name||''})});
    }
    resetDraft();
    var activeLib='',statusFilter='all',searchText='';
    var summaryStats=null,pendingBadge=null,copyStatus=null,clearAllBtn=null,resetBtn=null,libBar=null,treeOps=null,expandAllBtn=null,collapseAllBtn=null,treeBox=null;
    function computePreview(){
     var result=new Map(),directCount=0,inheritedCount=0;
     folders.forEach(function(f){
      var parentState=f.parent_id?result.get(f.parent_id):null;
      var parentEff=parentState&&parentState.eff&&parentState.eff.ruleId?parentState.eff:null;
      var d=draft.get(f.id);
      var eff;
      if(d.mode==='custom'&&d.ruleId){
       eff={ruleId:d.ruleId,ruleName:d.ruleName,status:'direct',sourceId:f.id,sourceName:f.name,level:f.depth};
      }else if(d.mode==='none'){
       eff={ruleId:'',ruleName:'',status:parentEff?'disabled':'',sourceId:f.id,sourceName:f.name,level:f.depth};
      }else if(parentEff){
       eff={ruleId:parentEff.ruleId,ruleName:parentEff.ruleName,status:'inherited',sourceId:parentEff.sourceId,sourceName:parentEff.sourceName,level:parentEff.level};
      }else{
       eff={ruleId:'',ruleName:'',status:'',sourceId:'',sourceName:'',level:0};
      }
      if(eff.ruleId===ruleId){
       if(eff.status==='direct')directCount++;
       else if(eff.status==='inherited')inheritedCount++;
      }
      var changed=d.mode!==f.rule_mode||d.ruleId!==(f.folder_rule_id||'');
      var rowChanged=changed||((f.effective_rule_id===ruleId)!==(eff.ruleId===ruleId));
      result.set(f.id,{eff:eff,parentEff:parentEff,checked:eff.ruleId===ruleId,changed:changed,rowChanged:rowChanged,draft:d});
     });
     var desc=new Map();
     for(var idx=folders.length-1;idx>=0;idx--){
      var node=folders[idx],kids=childrenByParent.get(node.id)||[];
      var total=0,active=0,chCount=0;
      kids.forEach(function(cid){
       var cs=result.get(cid),cd=desc.get(cid);
       total+=1+cd.total;
       active+=(cs.checked?1:0)+cd.active;
       chCount+=(cs.rowChanged?1:0)+cd.changed;
      });
      desc.set(node.id,{total:total,active:active,changed:chCount});
     }
     return {map:result,desc:desc,directCount:directCount,inheritedCount:inheritedCount};
    }
    function collectChanges(previewMap){
     var applyIds=[],removeIds=[],restoreIds=[];
     folders.forEach(function(f){
      var d=draft.get(f.id);
      if(d.mode===f.rule_mode&&d.ruleId===(f.folder_rule_id||''))return;
      if(d.mode==='custom'&&d.ruleId===ruleId){
       applyIds.push(f.id);
      }else if(d.mode==='inherit'&&f.rule_mode==='none'&&previewMap.get(f.id).eff.ruleId===ruleId){
       restoreIds.push(f.id);
      }else{
       removeIds.push(f.id);
      }
     });
     return {apply_ids:applyIds,remove_ids:removeIds,restore_inherit_ids:restoreIds};
    }
    function toggleFolder(f,wantChecked,previewMap){
     var state=previewMap.get(f.id),parentEff=state.parentEff;
     var parentUsesThis=!!(parentEff&&parentEff.ruleId===ruleId);
     if(wantChecked){
      if(parentUsesThis){
       if(f.rule_mode==='custom'&&f.folder_rule_id===ruleId)draft.set(f.id,{mode:'custom',ruleId:ruleId,ruleName:ruleInfo.name});
       else draft.set(f.id,{mode:'inherit',ruleId:'',ruleName:''});
      }else{
       draft.set(f.id,{mode:'custom',ruleId:ruleId,ruleName:ruleInfo.name});
      }
     }else{
      if(parentUsesThis){
       draft.set(f.id,{mode:'none',ruleId:'',ruleName:''});
      }else if(f.rule_mode==='custom'&&f.folder_rule_id&&f.folder_rule_id!==ruleId){
       draft.set(f.id,{mode:f.rule_mode,ruleId:f.folder_rule_id,ruleName:f.folder_rule_name||''});
      }else if(f.rule_mode==='none'){
       draft.set(f.id,{mode:'none',ruleId:'',ruleName:''});
      }else{
       draft.set(f.id,{mode:'inherit',ruleId:'',ruleName:''});
      }
     }
    }
    function describeRow(f,state){
     var eff=state.eff,d=state.draft,origActive=f.effective_rule_id===ruleId;
     if(state.changed){
      if(d.mode==='custom'&&d.ruleId===ruleId){
       if(f.rule_mode==='custom'&&f.folder_rule_id&&f.folder_rule_id!==ruleId){
        return {text:'将从「'+f.folder_rule_name+'」切换为本规则',cls:'is-switch'};
       }
       return {text:'将应用本规则',cls:'is-apply'};
      }
      if(d.mode==='inherit'&&f.rule_mode==='none'&&eff.ruleId===ruleId){
       return {text:'将恢复继承本规则',cls:'is-apply'};
      }
      if(d.mode==='none'&&state.parentEff&&state.parentEff.ruleId===ruleId){
       return {text:'将排除本规则（禁用继承）',cls:'is-remove'};
      }
      return {text:'将移除本规则',cls:'is-remove'};
     }
     if(origActive&&!state.checked)return {text:'随上级解除本规则',cls:'is-remove'};
     if(!origActive&&state.checked&&eff.status==='inherited')return {text:'将继承自「'+eff.sourceName+'」',cls:'is-apply'};
     if(eff.ruleId===ruleId){
      if(eff.status==='direct')return {text:'直接应用',cls:'is-direct'};
      return {text:'继承自「'+eff.sourceName+'」',cls:'is-inherited'};
     }
     if(eff.ruleId){
      return {text:(eff.status==='direct'?'其他规则 · ':'继承其他规则 · ')+eff.ruleName,cls:'is-other'};
     }
     if(eff.status==='disabled')return {text:'已禁用规则',cls:'is-disabled'};
     return {text:'未应用',cls:'is-none'};
    }
    function renderTree(focusKey){
     var preview=computePreview(),pmap=preview.map,dmap=preview.desc,diff=collectChanges(pmap);
     var pendingTotal=diff.apply_ids.length+diff.remove_ids.length+diff.restore_inherit_ids.length;
     summaryStats.textContent='当前生效 '+(preview.directCount+preview.inheritedCount)+' 个文件夹（直接应用 '+preview.directCount+' 个，继承 '+preview.inheritedCount+' 个 / 共 '+folders.length+' 个）';
     if(pendingTotal){
      var parts=[];
      var addN=diff.apply_ids.length+diff.restore_inherit_ids.length;
      if(addN)parts.push('+'+addN+' 应用');
      if(diff.remove_ids.length)parts.push('-'+diff.remove_ids.length+' 移除');
      pendingBadge.textContent='待保存：'+parts.join(' · ');
      pendingBadge.hidden=false;
     }else{
      pendingBadge.hidden=true;
     }
     if(clearAllBtn)clearAllBtn.disabled=preview.directCount===0;
     if(resetBtn)resetBtn.disabled=pendingTotal===0;
     if(libBar){
      libBar.replaceChildren();
      var allBtn=b('全部栏目 ('+folders.length+')','admin-rule-chip',function(){activeLib='';renderTree()});
      allBtn.setAttribute('aria-pressed',String(activeLib===''));
      libBar.append(allBtn);
      libraries.forEach(function(lib){
       var libActive=folders.filter(function(f){return f.library===lib.id&&pmap.get(f.id).checked}).length;
       var label=lib.name+' ('+(libActive?libActive+'/':'')+lib.folder_count+')';
       var chip=b(label,'admin-rule-chip',function(){activeLib=lib.id;renderTree()});
       chip.setAttribute('aria-pressed',String(activeLib===lib.id));
       libBar.append(chip);
      });
     }
     var kw=searchText.trim().toLowerCase(),isFlat=!!(kw||statusFilter!=='all');
     if(treeOps){
      treeOps.hidden=!hasNested;
      if(hasNested){
       var scopeParents=folders.filter(function(f){return (!activeLib||f.library===activeLib)&&childrenByParent.has(f.id)});
       expandAllBtn.disabled=isFlat||!scopeParents.length||scopeParents.every(function(f){return expanded.has(f.id)});
       collapseAllBtn.disabled=isFlat||!scopeParents.some(function(f){return expanded.has(f.id)});
      }
     }
     treeBox.replaceChildren();
     if(!folders.length){
      treeBox.append(note('全站尚未创建任何文件夹。可在「启学指南」「Skill仓库」「效率工具」或自定义分类中先新建文件夹。'));
      return;
     }
     var visible;
     if(isFlat){
      visible=folders.filter(function(f){
       if(activeLib&&f.library!==activeLib)return false;
       var st=pmap.get(f.id);
       if(statusFilter==='active'&&!st.checked)return false;
       if(statusFilter==='inactive'&&st.checked)return false;
       if(kw&&f.name.toLowerCase().indexOf(kw)<0&&f.path.toLowerCase().indexOf(kw)<0&&f.library_name.toLowerCase().indexOf(kw)<0)return false;
       return true;
      });
     }else{
      var shownIds=new Set();
      visible=folders.filter(function(f){
       if(activeLib&&f.library!==activeLib)return false;
       var isRoot=!f.parent_id||!folderById.has(f.parent_id);
       var showRow=isRoot||(shownIds.has(f.parent_id)&&expanded.has(f.parent_id));
       if(showRow)shownIds.add(f.id);
       return showRow;
      });
     }
     if(!visible.length){
      treeBox.append(note('当前筛选条件下没有匹配的文件夹。'));
      return;
     }
     var lastLib='',focusTarget=null,showToggleCol=!isFlat&&hasNested;
     visible.forEach(function(f){
      if(f.library!==lastLib){
       lastLib=f.library;
       treeBox.append(n('div','admin-rule-manage-group',f.library_name));
      }
      var st=pmap.get(f.id),dInfo=dmap.get(f.id),badge=describeRow(f,st);
      var kids=childrenByParent.get(f.id)||[],hasKids=kids.length>0,isOpen=hasKids&&expanded.has(f.id);
      var row=n('div','admin-rule-manage-row'+(st.rowChanged?' is-changed':'')+(showToggleCol?'':' is-flat')+(isOpen?' is-expanded':''));
      row.style.setProperty('--depth',String(isFlat?0:Math.max(0,f.depth-1)));
      if(showToggleCol){
       if(hasKids){
        var toggleBtn=b('▸','admin-rule-manage-toggle'+(isOpen?' is-open':''),function(){
         if(expanded.has(f.id))expanded.delete(f.id);else expanded.add(f.id);
         renderTree('toggle:'+f.id);
        });
        toggleBtn.setAttribute('aria-expanded',String(isOpen));
        toggleBtn.setAttribute('aria-label',(isOpen?'收起子文件夹：':'展开子文件夹：')+f.path);
        if(focusKey==='toggle:'+f.id)focusTarget=toggleBtn;
        row.append(toggleBtn);
       }else{
        var spacer=n('span','admin-rule-manage-toggle-spacer');
        spacer.setAttribute('aria-hidden','true');
        row.append(spacer);
       }
      }
      var checkWrap=n('label','admin-rule-manage-check');
      var cb=n('input');cb.type='checkbox';cb.checked=st.checked;
      cb.setAttribute('aria-label',(st.checked?'移除规则：':'应用规则：')+f.library_name+' / '+f.path);
      cb.addEventListener('change',function(){toggleFolder(f,cb.checked,pmap);renderTree('check:'+f.id)});
      if(focusKey==='check:'+f.id)focusTarget=cb;
      var info=n('span','admin-rule-manage-info'),titleLine=n('span','admin-rule-manage-name');
      titleLine.append(n('strong','',f.name));
      info.append(titleLine);
      var metaParts=[];
      if(f.parent_path)metaParts.push(f.parent_path);
      if(hasKids&&!isOpen&&!isFlat){
       if(dInfo.total>kids.length)metaParts.push(kids.length+' 个直接子夹 / 共 '+dInfo.total+' 个下级');
       else metaParts.push(kids.length+' 个子夹');
       if(st.checked&&dInfo.active<dInfo.total)metaParts.push('下级已排除 '+(dInfo.total-dInfo.active)+' 个');
       else if(!st.checked&&dInfo.active>0)metaParts.push('含 '+dInfo.active+' 个下级生效');
       if(dInfo.changed>0)metaParts.push('含 '+dInfo.changed+' 处下级待保存');
      }else if(f.child_folder_count){
       metaParts.push(f.child_folder_count+' 个子夹');
      }
      metaParts.push(f.file_count+' 个文件');
      info.append(n('small','',metaParts.join(' · ')));
      checkWrap.append(cb,info);
      var pillEl=n('span','admin-rule-manage-pill '+badge.cls,badge.text);
      row.append(checkWrap,pillEl);
      treeBox.append(row);
     });
     if(focusTarget)focusTarget.focus({preventScroll:true});
    }
    editor('管理规则 · '+ruleInfo.name,function(){
     dialog.classList.add('admin-editor-rule-manage');
     dialog.addEventListener('close',function(){dialog.classList.remove('admin-editor-rule-manage')},{once:true});
     var summary=n('div','admin-rule-manage-summary');
     var summaryMain=n('div','admin-rule-manage-summary-main');
     summaryMain.append(n('strong','',ruleInfo.summary||ruleInfo.format_summary));
     summaryStats=n('small','');
     pendingBadge=n('span','admin-rule-manage-pending');pendingBadge.hidden=true;
     copyStatus=n('small','admin-rule-manage-copy-note');copyStatus.hidden=true;
     summaryMain.append(summaryStats,pendingBadge,copyStatus);
     var summaryOps=n('div','admin-rule-manage-summary-ops');
     var dupBtn=b('复制规则','button btn sm',async function(){
      if(dupBtn.disabled)return;
      dupBtn.disabled=true;dupBtn.textContent='复制中…';
      try{
       var created=await api.request('/api/admin/folder-rules/'+ruleId+'/duplicate/',{method:'POST',data:{}});
       await reloadFolderRules();showFolderRules();
       var copyName=created.item?created.item.name:'新规则副本';
       copyStatus.textContent='已直接创建副本「'+copyName+'」';copyStatus.hidden=false;
       notify('已新建规则副本「'+copyName+'」');
      }catch(error){notify(error.message)}
      finally{if(dupBtn.isConnected){dupBtn.disabled=false;dupBtn.textContent='复制规则'}}
     });
     clearAllBtn=b('移除全部应用','button btn sm',function(){
      folders.forEach(function(f){
       if(f.rule_mode==='custom'&&f.folder_rule_id===ruleId){
        draft.set(f.id,{mode:'inherit',ruleId:'',ruleName:''});
       }else{
        draft.set(f.id,{mode:f.rule_mode,ruleId:f.folder_rule_id||'',ruleName:f.folder_rule_name||''});
       }
      });
      renderTree();
     });
     resetBtn=b('重置修改','button btn sm',function(){resetDraft();renderTree()});
     summaryOps.append(dupBtn,clearAllBtn,resetBtn);
     summary.append(summaryMain,summaryOps);
     fields.append(summary);

     var filters=n('div','admin-rule-manage-filters');
     libBar=n('div','admin-rule-manage-libs');
     var filterRow=n('div','admin-rule-manage-filter-row');
     var searchInput=n('input');searchInput.type='search';searchInput.placeholder='搜索文件夹名称或路径';
     searchInput.setAttribute('aria-label','搜索文件夹');
     searchInput.addEventListener('input',function(){searchText=searchInput.value;renderTree()});
     var scopeSelect=n('select');scopeSelect.setAttribute('aria-label','按规则状态筛选');
     [['all','全部文件夹'],['active','已生效本规则'],['inactive','未生效本规则']].forEach(function(pair){
      var o=n('option','',pair[1]);o.value=pair[0];scopeSelect.append(o);
     });
     scopeSelect.addEventListener('change',function(){statusFilter=scopeSelect.value;renderTree()});
     treeOps=n('div','admin-rule-manage-tree-ops');
     expandAllBtn=b('全部展开','button btn sm',function(){
      folders.forEach(function(f){if((!activeLib||f.library===activeLib)&&childrenByParent.has(f.id))expanded.add(f.id)});
      renderTree();
     });
     collapseAllBtn=b('全部收起','button btn sm',function(){
      folders.forEach(function(f){if(!activeLib||f.library===activeLib)expanded.delete(f.id)});
      renderTree();
     });
     treeOps.append(expandAllBtn,collapseAllBtn);
     filterRow.append(searchInput,scopeSelect,treeOps);
     filters.append(libBar,filterRow);
     fields.append(filters);

     treeBox=n('div','admin-rule-manage-tree');
     fields.append(treeBox);
     fields.append(note('勾选即为现有文件夹应用本规则，取消勾选即移除本规则限制（若上级目录仍使用本规则，将对该子文件夹设为禁用继承）。规则仅作用于后续上传、重命名与移入的文件，不影响原有文件。'));
     renderTree();
    },async function(){
     var preview=computePreview(),diff=collectChanges(preview.map);
     var total=diff.apply_ids.length+diff.remove_ids.length+diff.restore_inherit_ids.length;
     if(!total){notify('未作变更');return}
     var res=await api.request(endpoint,{method:'PATCH',data:diff});
     await reloadFolderRules();
     showFolderRules();
     var ch=res.changes||{};
     var msgs=[];
     if(ch.applied)msgs.push('新应用 '+ch.applied+' 个');
     if(ch.restored)msgs.push('恢复继承 '+ch.restored+' 个');
     if(ch.removed)msgs.push('移除 '+ch.removed+' 个');
     notify(msgs.length?'文件夹规则已更新：'+msgs.join('，'):'文件夹规则已保存');
    });
   }catch(error){if(owns())notify(error.message)}
  }
  async function editFolderRuleAssignment(source,item,onSave){
   var endpoint='/api/admin/folder-rule-assignment/'+item.id+'/',req=++editorRequest,route=win.location.hash;
   function owns(){return req===editorRequest&&source.isConnected&&route===win.location.hash}
   try{
    var current=await api.request(endpoint);
    if(!owns())return;
    var selectEl=null;
    editor('文件夹规则 · '+item.name,function(){
     var levelInfo='当前位于第 '+current.level+' 层（目录嵌套时，子文件夹层级更深、优先级更高）。';
     var parentInfo=current.inherited_rule
      ?'上级继承规则：「'+current.inherited_rule.name+'」（来自第 '+current.inherited_rule.level+' 层「'+current.inherited_rule.source_folder_name+'」 · '+current.inherited_rule.summary+'）。'
      :'当前上级目录未设置规则。';
     fields.append(note(levelInfo),note(parentInfo));
     var wrap=n('div','admin-field'),lbl=n('label','','应用规则方式');
     selectEl=n('select');selectEl.id='admin-folder-rule-select';lbl.htmlFor=selectEl.id;
     cabinRuleHelpers.populateSelect(doc,selectEl,current.available_rules,current.inherited_rule,current.rule_mode,current.folder_rule_id);
     wrap.append(lbl,selectEl);
     if(!current.available_rules.length)wrap.append(note('尚无可用规则模板，可先在「资源与管理 → 规则文件夹」中创建。'));
     fields.append(wrap);
    },async function(){
     var payload=cabinRuleHelpers.parseSelect(selectEl.value);
     await api.request(endpoint,{method:'PATCH',data:payload});
     await reloadFolderRules();
     if(onSave)await onSave();
     notify('文件夹规则已保存');
    });
   }catch(error){if(owns())notify(error.message)}
  }
  if((lastCategory==='folder-rules'||!has('resources'))&&has('rules'))showFolderRules();
  else showGroup(sections.find(function(section){return section.category.id===lastCategory})||sections[0]);
  function showGroup(section){
   var category=section.category, head=n('div','admin-toolbar'),heading=n('div'),
       controls=n('div','admin-row-actions'),list=n('div','admin-resource-list'), ticket=++sectionSequence;
   buttons.forEach(function(choice,id){choice.setAttribute('aria-pressed',String(id===category.id))});
   heading.append(n('h3','',section.title));
   head.append(heading,controls);detail.replaceChildren(head,list);
   if(category.id==='learning'){
    mountLibrary(category,list,controls,ticket);
    return;
   }
   heading.append(n('small','admin-group-detail-meta',section.items.length+' 项 · '+(category.visible?'启用':'隐藏')));
   controls.append(b('修改分类','admin-link-button',function(){categoryEditor(category)}),
    b('新增资源','auth-button',function(){resourceEditor(null,categories,category.id)}));
   controls.append(b('删除分类','admin-link-button danger',async function(){
    if(!win.confirm('确认删除分类“'+section.title+'”？删除前须清空分类，并等待关联的回收站资源清理。'))return;
    try{await api.request('/api/admin/categories/'+category.id+'/',{method:'DELETE'});reload()}catch(error){notify(error.message)}
   }));
   if(category.id!=='addins'){
    mountLibrary(category,list,controls,ticket);
    return;
   }
   if(!section.items.length){list.append(note('此分类暂无资源。'));return}
   var addinRows=section.items.map(function(item){
    var file=metadata['resource:'+item.id],filename=file?.filename||item.filename||'';
    return {item:item,rowData:Object.assign({},item,{file_type:filename.split('.').length>1?filename.split('.').pop().toUpperCase():'',filename:filename})};
   });
   var addinSort={key:'',direction:'asc'};
   var body=libraryTable(list,function(key,th,dir){
    addinSort.key=key;addinSort.direction=dir;renderAddins();
   },addinSort,{onOwner:function(items){openAdminOwner(items,function(){reloadCategory(category.id)})}});
   function renderAddins(){
    var ordered=addinRows.slice();
    if(addinSort.key){
     var visRank=function(x){return !x.visible?0:x.audience==='admin'?3:x.audience==='selected'?2:1};
     ordered.sort(function(a,b){
      var x=a.rowData,y=b.rowData,cmp=0;
      if(addinSort.key==='size')cmp=(x.size??-1)-(y.size??-1);
      else if(addinSort.key==='modified')cmp=new Date(x.updated_at||0)-new Date(y.updated_at||0);
      else if(addinSort.key==='visibility')cmp=visRank(a.item)-visRank(b.item);
      else{
       var field=addinSort.key==='index'?'index_number':addinSort.key==='type'?'file_type':addinSort.key;
       cmp=String(x[field]||'').localeCompare(String(y[field]||''),'zh-CN',{numeric:true,sensitivity:'base'});
      }
      return addinSort.direction==='desc'?-cmp:cmp;
     });
    }
    body.batchSelection?.reset(true);
    body.replaceChildren();
    ordered.forEach(function(entry){resourceRow(body,entry.item,category,entry.rowData)});
    body.batchSelection?.sync();
   }
   renderAddins();
  }
  function resourceRow(body,item,category,rowData,refresh){
   var title=n('div'), nameLine=n('span','file-name-line'), badges=cabinPolicyBadges(doc,item),
       file=metadata['resource:'+item.id],
       attachment=attachments.get(item.id),version=file?.version||item.version,
       visibility=n('td','',item.visible?libraryVisibility(item):'草稿');
   nameLine.append(n('strong','',item.name),badges);title.append(nameLine);
   function updatePolicy(saved){
    Object.assign(item,{audience:saved.audience,download_status:saved.download_status,visibility_status:saved.visibility_status});
    if(item.visible)visibility.textContent=libraryVisibility(item);
    cabinPolicyBadges(doc,item,badges);
   }
   var extra=[rowData.filename,version&&version!=='待补充'?'v'+version:''].filter(Boolean);
   if(extra.length)title.append(n('small','admin-hint',extra.join(' · ')));
   async function remove(){
    if(!win.confirm('将资源“'+item.name+'”移入回收站？'))return;
    try{
     await api.request('/api/admin/resources/'+item.id+'/',{method:'DELETE'});
     resourceIndex.delete(item.id);
     if(refresh)refresh();else reloadCategory(category.id);
    }catch(error){notify(error.message)}
   }
   const data={...rowData,resource:item.id,id:'resource-'+item.id,kind:'file',size:rowData.size??item.size,
    owner:item.owner||rowData.owner,person:item.person||rowData.person};
   putLibraryRow(body,data,title,visibility,category,refresh||(()=>reloadCategory(category.id)),{
    policy:updatePolicy,remove,downloads:()=>editDownloads(item,category.id),
    release:attachment&&(()=>chooseAttachment(item,category.id,attachment)),
    edit:()=>{resourceEditor(item,categories,category.id);controls.name.focus();controls.name.select()}
   });
  }
  function mountLibrary(category,list,controls,sectionTicket){
   var isLearning=category.id==='learning', endpoint=isLearning?'/api/learning/':'/api/catalog/'+category.id+'/',
       toolbar=n('div','admin-library-toolbar'),path=n('nav','breadcrumb admin-library-path'),
       ruleBanner=n('div','learning-rule-banner'),activeRule=null,
       search=n('input'),status=n('p','admin-hint admin-library-status'),pager=n('div','submission-pages'),
       previous=b('上一页','button btn sm',function(){load(page-1)}),next=b('下一页','button btn sm',function(){load(page+1)}),
       count=n('span','num'), folder='', page=1,sort='name',direction='asc',request=0,lastTimer=0;
   const routeParts=win.location.hash.split('/');
   if(routeParts[2]===category.id&&/^[a-f0-9-]{36}$/.test(routeParts[3]))folder=routeParts[3];
   ruleBanner.hidden=true;
   search.type='search';search.placeholder='搜索当前文件夹';search.setAttribute('aria-label',search.placeholder);
   search.addEventListener('input',function(){win.clearTimeout(lastTimer);lastTimer=win.setTimeout(function(){load(1)},180)});
   toolbar.append(path,search);
   controls.append(b('新建文件夹','button',function(){
    var ruleSelect=null;
    editor('新建文件夹',function(){
     field('名称','name','',{required:true,maxLength:160});
     field('索引号（选填）','index_number','',{maxLength:64});
     var wrap=n('div','admin-field'),lbl=n('label','','文件夹规则');
     ruleSelect=n('select');ruleSelect.id='admin-new-folder-rule';lbl.htmlFor=ruleSelect.id;
     cabinRuleHelpers.populateSelect(doc,ruleSelect,folderRules,activeRule,'inherit','');
     wrap.append(lbl,ruleSelect);
     if(!folderRules.length)wrap.append(note('可在「资源与管理 → 规则文件夹」中先创建命名规则模板。'));
     fields.append(wrap);
    },async function(data){
     var url=isLearning?endpoint:endpoint+'?manage=1';
     var ruleChoice=cabinRuleHelpers.parseSelect(ruleSelect.value);
     await api.request(url,{method:'POST',data:Object.assign({name:data.name,index_number:data.index_number||'',parent:folder},ruleChoice)});
     await reloadFolderRules();
     await load(1);
    });
   }));
   if(isLearning){
    var uploadLink=a('打开文件夹上传','#learning','button btn');
    controls.append(uploadLink);
   }
   status.setAttribute('role','status');list.append(toolbar,ruleBanner,status);
   var libSortState={key:sort,direction:direction};
   var body=libraryTable(list,function(key,th,dir){
    sort=key;direction=dir;load(1);
   },libSortState,{onOwner:function(items){openAdminOwner(items,function(){return load(page)})}});
   pager.append(previous,count,next);list.append(pager);pager.hidden=true;
   function go(id){
    folder=id;search.value='';load(1);
   }
   async function load(number){
    var ticket=++request, params=new win.URLSearchParams({page:number,sort:sort,direction:direction,q:search.value.trim()});
    if(folder)params.set('parent',folder);
    if(!isLearning)params.set('manage','1');
    body.setAttribute('aria-busy','true');status.textContent='正在读取文件…';
    try{
     var result=await api.request(endpoint+'?'+params);
     if(ticket!==request||sectionTicket!==sectionSequence)return;
     if(isLearning&&!folder&&!params.get('q'))learningCount.textContent=result.total+' 项';
     page=result.page;body.batchSelection?.reset(true);body.replaceChildren();
     activeRule=result.active_rule||null;
     cabinRuleHelpers.renderBanner(doc,ruleBanner,activeRule);
     path.replaceChildren(b('根目录','button btn sm',function(){go('')}));
     result.trail.forEach(function(item){path.append(n('span','','/'),b(item.name,'button btn sm',function(){go(item.id)}))});
     if(uploadLink)cabinLink(uploadLink,'#learning'+(folder?'/'+folder:''));
     result.items.forEach(function(item){
      if(item.resource){var resource=resourceIndex.get(item.resource);if(resource)resourceRow(body,resource,category,item,()=>load(page));return}
      var visibility=n('td','',libraryVisibility(item)),title=n('div'),
          nameLine=n('span','file-name-line'),badges=cabinPolicyBadges(doc,item),
          name=item.kind==='folder'?b('打开 '+item.name,'button btn sm',function(){go(item.id)}):n('strong','',item.name);
      nameLine.append(name,badges);title.append(nameLine);
      function updatePolicy(saved){
       Object.assign(item,{audience:saved.audience,download_status:saved.download_status,visibility_status:saved.visibility_status});
       visibility.textContent=libraryVisibility(item);
       cabinPolicyBadges(doc,item,badges);
      }
      function editEntry(){
       var ruleEditor=null;
       var useRule=item.kind!=='folder'&&!!activeRule;
       editor('编辑 · '+item.name,function(){
        if(useRule){
         ruleEditor=cabinRuleHelpers.buildFieldEditor(doc,activeRule,item.name,null,null);
         fields.append(ruleEditor.element);
        }else{
         field('名称','name',item.name,{required:true,maxLength:160});
        }
        field('索引号','index_number',item.index_number,{maxLength:64});
       },async function(data){
        var payload={index_number:data.index_number};
        if(useRule){
         var err=ruleEditor.validate();
         if(err)throw new Error(err);
         payload.rule_values=ruleEditor.getValues();
        }else payload.name=data.name;
        await api.request(endpoint+item.id+'/',{method:'PATCH',data:payload});await load(page);
       });
      }
      async function remove(){
       if(!win.confirm('将“'+item.name+'”移入回收站？'))return;
       try{await api.request(endpoint+item.id+'/',{method:'DELETE'});await load(page)}catch(error){notify(error.message)}
      }
      putLibraryRow(body,item,title,visibility,category,()=>load(page),{
       open:()=>go(item.id),edit:editEntry,remove,policy:updatePolicy,
       rule:item.kind==='folder'&&(source=>editFolderRuleAssignment(source,item,()=>load(page)))
      });
     });
     body.batchSelection?.sync();
     status.textContent=result.items.length?'':'当前文件夹没有符合条件的项目。';
     count.textContent=result.page+' / '+result.pages;pager.hidden=result.pages<=1;
     previous.disabled=result.page<=1;next.disabled=result.page>=result.pages;
    }catch(error){
     if(ticket===request&&sectionTicket===sectionSequence)status.textContent=error.message;
    }finally{if(ticket===request)body.setAttribute('aria-busy','false')}
   }
   load(1);
  }
 }

 function adminPagedTable(container,columns,request,renderRow,emptyText,onLoad,initialSort){
  var wrapper=n('div','admin-table-wrap'),table=n('table','admin-table'),head=n('thead'),
      header=n('tr'),body=n('tbody'),status=n('div'),pager=n('div','submission-pages'),counter=n('span'),
      page=1,ticket=0,sortState=initialSort?{key:initialSort.key||'',direction:initialSort.direction||'desc'}:{key:'',direction:'asc'},marks=[];
  columns.forEach(function(col){
   var cell=n('th');cell.scope='col';
   if(col&&typeof col==='object'&&col.key){
    marks.push(makeSortButton(cell,col.label,col.key,col.defaultDir,sortState,function(key,dir){
     sortState.key=key;sortState.direction=dir;syncSortMarks(marks,sortState);load(1);
    }));
   }else cell.textContent=col;
   header.append(cell);
  });
  head.append(header);table.append(head,body);wrapper.append(table);
  var prev=b('上一页','button',function(){load(page-1)}),next=b('下一页','button',function(){load(page+1)});
  pager.append(prev,counter,next);pager.hidden=true;container.append(status,wrapper,pager);
  async function load(number=1){
   var version=++ticket;
   if(onLoad)onLoad();
   prev.disabled=next.disabled=true;
   try{
    var data=await request(number,sortState);
    if(version!==ticket)return;
    body.replaceChildren();
    data.items.forEach(function(item){body.append(renderRow(item,function(){return load(data.page)}))});
    if(!data.items.length){
     var row=n('tr'),cell=n('td','admin-empty',emptyText);
     cell.colSpan=columns.length;row.append(cell);body.append(row);
    }
    page=data.page;
    counter.textContent=page+' / '+data.page_count+' · '+data.total+' 条';
    pager.hidden=data.page_count===1;
    prev.disabled=page<=1;next.disabled=page>=data.page_count;
    status.replaceChildren();
   }catch(error){if(version===ticket){status.replaceChildren(statusError(error.message));pager.hidden=true;body.replaceChildren()}}
  }
  return load;
 }
 function siteDate(value){
  return new Date(value).toLocaleString('zh-CN',{hour12:false,timeZone:'Asia/Hong_Kong'});
 }
 async function recyclePage(container){
  var endpoint='/api/admin/recycle/',card=n('section','admin-card'),settingsForm=n('form','visit-filter recycle-policy'),
      label=n('label'),days=n('input'),status=n('p','admin-form-result'),save=b('保存期限','auth-button');
  days.type='number';days.min='1';days.max='365';days.required=true;
  label.append(n('span','','保留天数'),days);save.type='submit';status.setAttribute('role','status');
  save.disabled=true;
  settingsForm.append(label,save);
  card.append(settingsForm,note('期限适用于之后移入的资源和启学指南项目。到期后网站会清理资源及独占的站内附件。'),status);
  var activePage=1,bulkBusy=false,batchStatus=n('p','admin-batch-result'),selected=createCabinBatchSelection(doc,'批量恢复',async function(items){
   if(!items.length||bulkBusy||!win.confirm('恢复选中的 '+items.length+' 项到原位置？'))return;
   bulkBusy=true;selected.busy(true);batchStatus.textContent='';
   try{
    var result=await api.request(endpoint+'batch-restore/',{method:'POST',data:{items:items.map(function(item){
     return {id:item.id,type:item.type};
    })}});
    var feedback=cabinBatchResult(items,result.items,'已恢复');
    batchStatus.textContent=feedback.message;batchStatus.classList.toggle('admin-error',feedback.failed);
    await load(activePage);
   }catch(error){batchStatus.textContent=error.message;batchStatus.classList.add('admin-error')}
   finally{bulkBusy=false;selected.busy(false)}
  });
  batchStatus.setAttribute('role','status');card.append(selected.element,batchStatus);
  container.append(card);
  settingsForm.addEventListener('submit',async function(event){
   event.preventDefault();save.disabled=true;status.textContent='';
   try{
    var result=await api.request(endpoint,{method:'PATCH',data:{days:days.valueAsNumber}});
    days.value=result.days;status.textContent='已保存。';status.classList.add('success');
   }catch(error){status.textContent=error.message;status.classList.remove('success')}
   finally{save.disabled=false}
  });
  var load=adminPagedTable(card,[
   '选择',
   {key:'name',label:'名称',defaultDir:'asc'},
   {key:'type',label:'类型',defaultDir:'asc'},
   {key:'location',label:'原位置',defaultDir:'asc'},
   {key:'deleted_by',label:'删除人',defaultDir:'asc'},
   {key:'trashed_at',label:'移入时间',defaultDir:'desc'},
   {key:'purge_at',label:'到期时间',defaultDir:'desc'},
   '操作'
  ],async function(page,sortState){
   var params=new win.URLSearchParams({page:page});
   if(sortState&&sortState.key){params.set('sort',sortState.key);params.set('direction',sortState.direction)}
   var data=await api.request(endpoint+'?'+params);
   activePage=data.page;
   if(save.disabled&&!days.value){days.value=data.days;save.disabled=false}
   return data;
  },function(item,refresh){
   var learning=item.type==='file'||item.type==='folder',location=item.category,
       kind=item.type==='folder'?'学习文件夹':item.type==='file'?'学习文件':'资源';
   var row=n('tr'),choice=n('td'),actions=n('td'),restore=b(item.can_restore?'恢复':'待清理','button',async function(){
    if(bulkBusy||!win.confirm('确认恢复“'+item.name+'”？将返回「'+location+'」。'))return;
    restore.disabled=true;
    try{
     await api.request(endpoint+(learning?'learning/':'')+item.id+'/restore/',{method:'POST'});
     notify('已恢复');await refresh();
    }catch(error){notify(error.message);restore.disabled=false}
   });
   restore.disabled=!item.can_restore;actions.append(restore);
   if(item.can_restore)choice.append(selected.add(item));
   row.append(choice,n('td','',item.name),n('td','',kind),n('td','',location),n('td','',item.deleted_by||'—'),
              n('td','admin-date',siteDate(item.trashed_at)),n('td','admin-date',siteDate(item.purge_at)),actions);
   return row;
  },'回收站为空。',selected.reset,{key:'trashed_at',direction:'desc'});
  await load();
  if(api.getUser()?.is_superuser)await templateRecycleAdmin(container,notify);
}
async function templateRecycleAdmin(container,notify){
 var card=n('section','admin-card admin-tpl-recycle'),head=n('div','admin-toolbar'),titleWrap=n('div'),
     badge=n('span','rail-count'),heading=n('h3','','导图模板回收与彻底删除审批'),
     status=n('p','admin-hint admin-form-result'),wrap=n('div','learning-listing'),table=n('table','learning-table'),thead=n('thead'),tbody=n('tbody');
 badge.hidden=true;titleWrap.append(heading);head.append(titleWrap,badge);
 card.append(head,note('导图模板移入回收站后不自动过期；所有模式（含隐私模板）的彻底删除均须超级管理员同意。此区域仅超级管理员可见。'),wrap,status);
 thead.append((function(){var r=n('tr');['模板名称','模式','创建人','删除人 / 移入时间','彻底删除申请','操作'].forEach(function(t){var th=n('th','',t);r.append(th)});return r})());
 table.append(thead,tbody);wrap.append(table);container.append(card);
 function btn(label,cls,fn){var el=n('button',cls,label);el.type='button';el.addEventListener('click',fn);return el}
 async function runAction(item,action,extra,confirmText){
  if(confirmText&&!win.confirm(confirmText))return;
  status.textContent='';status.classList.remove('admin-error');
  try{
   await api.request('/api/projects/templates/'+item.id+'/',{method:'POST',data:Object.assign({action:action},extra||{})});
   notify(action==='purge'?'已彻底删除导图模板「'+item.title+'」':'导图模板操作已完成');
   await load();
  }catch(error){status.textContent=error.message;status.classList.add('admin-error')}
 }
 async function load(){
  var data=await api.request('/api/projects/templates/admin-recycle/'),items=data.items||[],pending=data.pending_purge_count||0;
  badge.hidden=!pending;badge.textContent=pending>99?'99+':String(pending);
  badge.title=pending?'待审彻底删除申请 '+pending+' 项':'';
  heading.textContent=pending?'导图模板回收与彻底删除审批（'+pending+' 项待审）':'导图模板回收与彻底删除审批';
  tbody.replaceChildren();
  for(var i=0;i<items.length;i++)(function(item){
   var tr=n('tr'),ops=n('div','admin-row-actions'),requestText=item.purge_requested?
     ('申请人：'+(item.purge_requested_by||'—')+' · 待审'+(item.purge_reason?' · 原因：'+item.purge_reason:'')):'—';
   var restore=btn(item.purge_requested?'驳回并恢复':'恢复','button',function(){
    return runAction(item,'restore',{},'确认恢复模板「'+item.title+'」？将清除其待审申请并移出回收站。');
   });
   ops.append(restore);
   if(item.purge_requested)ops.append(btn('驳回申请（保留在回收站）','button',function(){return runAction(item,'dismiss_purge',{})}));
   ops.append(btn(item.purge_requested?'同意彻底删除':'彻底删除','button admin-danger-btn',function(){
    return runAction(item,'purge',{},'确认彻底删除模板「'+item.title+'」？此操作不可恢复，参考附件副本将一并删除。');
   }));
   tr.append(n('td','',item.title),n('td','',item.mode_label),n('td','',item.owner||'系统初始'),
     n('td','',(item.trashed_by||'—')+' / '+(item.trashed_at?siteDate(item.trashed_at):'—')),n('td','',requestText));
   var td=n('td');td.append(ops);tr.append(td);tbody.append(tr);
  })(items[i]);
  if(!items.length){var empty=n('tr'),td=n('td','admin-hint','导图模板回收站为空。');td.colSpan=6;empty.append(td);tbody.append(empty)}
 }
 try{await load()}catch(error){status.textContent=error.message;status.classList.add('admin-error')}
}
async function submissionFormatsPage(container,onSaved){
  function report(item){
   const formats=['skills','tools'].map(k=>(k==='skills'?'Skill ':'工具 ')+(item[k]===null?'不限':item[k].length+' 种'));
   formats.push('附件 '+(item.attachment_max_mb?item.attachment_max_mb+' MB':'不限'));onSaved(formats.join(' · '));
  }
  var endpoint='/api/admin/submission-formats/', card=n('section','admin-card admin-mail-card'),
      form=n('form','admin-settings-form'), saved=n('p','admin-form-result'), controls={};
  card.append(n('h3','','投稿与附件'),note(T.submission_formats_hint));
  container.append(card);
  try{
   var response=await api.request(endpoint);
  }catch(error){card.append(statusError(error.message));return}
  report(response.item);
  [['skills',T.nav_skills],['tools',T.nav_tools]].forEach(function(group){
   var key=group[0], existing=response.item[key], panel=n('fieldset','admin-guide-editor'),
       mode=n('label','submission-format-mode',T.submission_formats_any),
       check=n('input'), field=n('div','admin-field'), label=n('label','',T.submission_formats_extensions), extensions=n('textarea');
   check.type='checkbox';check.checked=existing===null;mode.prepend(check);
   extensions.id='submission-extensions-'+key;label.htmlFor=extensions.id;extensions.rows=2;extensions.maxLength=2700;
   extensions.value=(existing||[]).map(function(ext){return '.'+ext}).join(', ');
   function sync(){extensions.disabled=check.checked;extensions.required=!check.checked}
   check.addEventListener('change',sync);sync();
   controls[key]={check:check,extensions:extensions};
   field.append(label,extensions);panel.append(n('legend','',group[1]),mode,field);form.append(panel);
  });
  const panel=n('fieldset','admin-guide-editor'),limit=n('input'),limitField=n('div','admin-field'),label=n('label','','文件附件单份上限（MB）');
  limit.id='attachment-max-mb';label.htmlFor=limit.id;
  limit.type='number';limit.required=true;limit.min='0';limit.step='1';limit.value=response.item.attachment_max_mb;
  limitField.append(label,limit,note('附件不限格式。填 0 表示网站程序不限制大小，实际上传仍受服务器反向代理的单次请求上限约束。'));
  panel.append(n('legend','','文件附件'),limitField);form.append(panel);
  saved.setAttribute('role','status');saved.hidden=true;
  var submit=b('保存投稿与附件','auth-button');submit.type='submit';
  form.append(saved,submit);card.append(form);
  form.addEventListener('submit',async function(event){
   event.preventDefault();if(submit.disabled)return;
   submit.disabled=limit.disabled=true;saved.hidden=true;
   try{
    var value={attachment_max_mb:Number(limit.value)};Object.keys(controls).forEach(function(key){
     var field=controls[key];value[key]=field.check.checked?null:field.extensions.value.split(/[\s,，、;；]+/).filter(Boolean);
    });
    var result=await api.request(endpoint,{method:'PATCH',data:value});
    Object.keys(controls).forEach(function(key){
     if(result.item[key])controls[key].extensions.value=result.item[key].map(function(ext){return '.'+ext}).join(', ');
    });
    limit.value=result.item.attachment_max_mb;
    report(result.item);saved.textContent='投稿与附件设置已保存';saved.classList.add('success');
   }catch(error){saved.textContent=error.message;saved.classList.remove('success')}
   finally{saved.hidden=false;submit.disabled=limit.disabled=false}
  });
 }
 async function mailSettingsPage(container,onSaved){
  var card=n('section','admin-card admin-mail-card'),heading=n('div','admin-section-title');
  heading.append(n('h3','','发送验证码邮箱设置'),b('设置教程','admin-help-link',function(){doc.getElementById('mail-help-dialog').showModal()}));
  card.append(heading,n('p','admin-mail-description',api.getUser()?.is_superuser?
   '此邮箱用于发送注册、找回密码和新设备登录等验证码。保存时不会试发邮件，请确保发信设置有效。':
   '此邮箱负责发送超级管理员的新设备登录验证码。为保护账号安全，仅超级管理员可以修改发信设置。'));
  container.appendChild(card);
  var result;try{result=await api.request('/api/admin/mail-settings/')}catch(error){card.appendChild(statusError(error.message));return}
  var data=result.item,f=n('form','admin-settings-form admin-mail-form'),local={},secretHint,clearBox;
  function input(label,key,value,options,parent){options=options||{};var wrap=n('div','admin-field'),title=n('label','',label),control=n(options.options?'select':'input');control.id='mail-'+key;title.htmlFor=control.id;if(options.options)options.options.forEach(function(o){var item=n('option','',o[1]);item.value=o[0];control.appendChild(item)});else control.type=options.type||'text';if(control.type==='checkbox')control.checked=!!value;else control.value=value;control.required=!!options.required;if(options.max)control.maxLength=options.max;if(options.placeholder)control.placeholder=options.placeholder;if(options.type==='password')control.autocomplete='new-password';if(options.type==='number'){control.min='1';control.max='65535'}local[key]=control;wrap.append(title,control);if(options.hint)wrap.appendChild(note(options.hint));(parent||f).appendChild(wrap);return wrap}
  input('发信邮箱地址','from_email',data.from_email,{type:'email',required:true,max:254,placeholder:'例如 yourname@qq.com'});input('发件人名称','from_name',data.from_name,{max:100});input('SMTP服务器','smtp_host',data.smtp_host,{required:true,max:253,placeholder:'例如 smtp.qq.com'});
  var pair=n('div','admin-editor-grid');f.appendChild(pair);input('SMTP端口','smtp_port',data.smtp_port,{type:'number',required:true},pair);input('连接加密方式','smtp_security',data.smtp_security,{options:[['ssl','SSL/TLS'],['starttls','STARTTLS']]},pair);
  input('SMTP登录账号','smtp_username',data.smtp_username,{max:254,hint:'通常与发信邮箱地址相同；留空时使用上方邮箱地址。'});
  var secret=input('邮箱授权码','auth_code','',{type:'password',max:2048,placeholder:data.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'});secretHint=note('');secret.appendChild(secretHint);clearBox=input('清除已保存的授权码','clear_auth_code',false,{type:'checkbox'});clearBox.hidden=!data.has_auth_code;
  var state=n('p','admin-hint'),message=n('p','admin-form-result');message.hidden=true;message.setAttribute('role','status');var save=b('保存发信设置','auth-button');save.type='submit';f.append(state,message,save);card.appendChild(f);
  if(!api.getUser()?.is_superuser){
   Object.values(local).forEach(control=>{control.disabled=true});
   secret.hidden=clearBox.hidden=true;save.disabled=true;
   state.textContent=(data.configured?'已配置发信邮箱。':'发信设置尚未完成。')+(data.has_auth_code?'授权码已加密保存。':'尚未保存授权码。');
   onSaved(data.configured?data.smtp_username||'已配置':'未配置');
   f.addEventListener('submit',e=>e.preventDefault());
   return;
  }
  function sync(profile){onSaved(profile.configured?profile.smtp_username||"已配置":"未配置");secretHint.textContent=profile.has_auth_code?'授权码已加密保存，不回显；留空保存会保留原值。':'尚未保存授权码，可先保存其他发信参数。';state.textContent=profile.configured?'发信参数已保存。':'请完善发信参数和授权码，否则新设备将无法接收登录验证码。';clearBox.hidden=!profile.has_auth_code;local.auth_code.placeholder=profile.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'}
  sync(data);f.addEventListener('input',function(){message.hidden=true});f.addEventListener('submit',async function(e){e.preventDefault();if(!f.reportValidity())return;save.disabled=true;message.hidden=true;try{var payload={};Object.keys(local).forEach(function(key){payload[key]=local[key].type==='checkbox'?local[key].checked:local[key].type==='number'?Number(local[key].value):local[key].value});var saved=await api.request('/api/admin/mail-settings/',{method:'PATCH',data:payload});local.auth_code.value='';local.clear_auth_code.checked=false;local.smtp_username.value=saved.item.smtp_username;sync(saved.item);message.textContent='发信设置已保存。';message.classList.add('success');message.hidden=false}catch(error){message.classList.remove('success');message.textContent=error.message;message.hidden=false}finally{save.disabled=false}});
 }
 function mountOperations(){
  const fragment=doc.getElementById('admin-operations-template').content.cloneNode(true);
  fragment.querySelectorAll('[data-label-text]').forEach(function(element){
   element.setAttribute('aria-label',T[element.dataset.labelText]);
  });
  const operations=fragment.firstElementChild;
  const toggle=operations.querySelector('.admin-operations-toggle');
  const tools=operations.querySelector('.admin-operations-tools');
  const details=operations.querySelector('.admin-operations-details');
  const options=Array.from(tools.querySelectorAll('button'),function(button){
   return [button,details.querySelector('#'+button.getAttribute('aria-controls'))];
  });
  const breakdowns=details.querySelector('.admin-quota-breakdowns');
  const breakdownOptions=Array.from(details.querySelectorAll('.admin-quota-breakdown-trigger'),function(button){
   return [button,breakdowns.querySelector('#'+button.getAttribute('aria-controls'))];
  });
  const readouts=new Map(Array.from(details.querySelectorAll('[data-operation-value]'),
   element=>[element.dataset.operationValue,element]));
  const meters=new Map(Array.from(details.querySelectorAll('[data-operation-meter]'),
   element=>[element.dataset.operationMeter,element]));
  let activePanel, pollTimer, ticket=0;
  const cleanButton=operations.querySelector('#admin-disk-cleanup');
  if(!has('cleanup'))cleanButton.hidden=true;
  operations.querySelector('#admin-disk-breakdown .admin-operations-heading').append(cleanButton);
  operations.querySelector('.admin-disk-cleanup .admin-hint').textContent='可清理网站缓存、过期临时文件和旧备份。符合条件的空 sudoers 临时目录需单独勾选。';
  const cleanup=doc.getElementById('admin-cleanup-dialog');
  const cleanForm=doc.getElementById('admin-cleanup-form');
  const cleanItems=doc.getElementById('admin-cleanup-items');
  const heldDetails=n('details','admin-hint');
  heldDetails.hidden=true;
  cleanItems.after(heldDetails);
  const cleanResult=doc.getElementById('admin-cleanup-result');
  const cleanAll=doc.getElementById('admin-cleanup-all');
  cleanAll.nextElementSibling.textContent='全选普通项目（主机清理项目需单独勾选）';
  const cleanSubmit=doc.getElementById('admin-cleanup-submit');
  const cleanCancel=doc.getElementById('admin-cleanup-cancel');
  const cleanClose=doc.getElementById('admin-cleanup-close');
  const diskList=operations.querySelector('#admin-disk-inventory');
  const diskStatus=operations.querySelector('#admin-disk-inventory-status');
  const diskFolders=operations.querySelector('#admin-disk-folders');
  const memoryList=operations.querySelector('#admin-memory-inventory');
  const diskRing=operations.querySelector('[data-capacity-ring="disk"]');
  const memoryRing=operations.querySelector('[data-capacity-ring="memory"]');
  const quotaPanel=operations.querySelector('#admin-quota-panel');
  if(win.ResizeObserver){
   const watchQuota=new win.ResizeObserver(()=>{
    if(quotaPanel.offsetHeight)operations.style.setProperty('--ops-quota-height',quotaPanel.offsetHeight+'px');
   });
   watchQuota.observe(quotaPanel);
  }
  const renewalLinks=Array.from(operations.querySelectorAll('[data-renewal-link]'));
  const guideButton=operations.querySelector('#renewal-guide-open');
  const guide=doc.getElementById('renewal-guide-dialog');
  guideButton.addEventListener('click',function(){
   guide.querySelectorAll('[data-renewal-guide-image]').forEach(function(image){
    if(image.hasAttribute('src'))return;
    image.addEventListener('load',function(){image.closest('.renewal-guide-shot').hidden=false},{once:true});
    image.src='/api/admin/operations/renewal/guide/'+image.dataset.renewalGuideImage+'/';
   });
   if(!guide.open)guide.showModal();
  });
  guide.querySelector('#renewal-guide-close').addEventListener('click',function(){guide.close()});
  const imageDialog=doc.getElementById('renewal-image-dialog');
  const enlargedImage=imageDialog.querySelector('#renewal-image-original');
  guide.querySelectorAll('.renewal-guide-shot').forEach(function(button){
   button.addEventListener('click',function(){
    const image=button.querySelector('img');
    enlargedImage.src=image.src;
    enlargedImage.alt=image.alt;
    if(!imageDialog.open)imageDialog.showModal();
   });
  });
  imageDialog.querySelector('.renewal-image-frame').addEventListener('click',function(){imageDialog.close()});
  imageDialog.addEventListener('keydown',function(event){
   if(event.key!=='Escape')return;
   event.preventDefault();
   event.stopPropagation();
   imageDialog.close();
  });
  imageDialog.addEventListener('click',function(event){
   if(event.target===imageDialog)imageDialog.close();
  });
  const revealButtons=Array.from(operations.querySelectorAll('[data-renewal-credentials]'));
  const credentials=doc.getElementById('renewal-credentials-dialog');
  const verifyForm=doc.getElementById('renewal-credentials-form');
  const password=doc.getElementById('renewal-credentials-password');
  const verifyError=doc.getElementById('renewal-credentials-error');
  const revealResult=doc.getElementById('renewal-credentials-result');
  const account=doc.getElementById('renewal-credentials-username');
  const secret=doc.getElementById('renewal-credentials-value');
  let provider, revealTimer, revealRequest=0;

  function resetReveal(){
   ++revealRequest;
   win.clearTimeout(revealTimer);
   password.value='';verifyError.hidden=true;verifyError.textContent='';
   account.textContent='';secret.textContent='';revealResult.hidden=true;
   verifyForm.hidden=false;verifyForm.querySelector('button').disabled=false;
  }
  function closeReveal(){
   resetReveal();
   if(credentials.open)credentials.close();
  }
  revealButtons.forEach(function(button){
   button.addEventListener('click',function(){
    resetReveal();
    provider=button.dataset.renewalCredentials;
    doc.getElementById('renewal-credentials-title').textContent=provider==='domain'?'域名续费账密':'服务器续费账密';
    credentials.showModal();
    password.focus({preventScroll:true});
   });
  });
  credentials.addEventListener('close',function(){if(!credentials.open)resetReveal()});
  doc.getElementById('renewal-credentials-close').addEventListener('click',closeReveal);
  doc.addEventListener('visibilitychange',function(){if(doc.hidden&&credentials.open)closeReveal()});
  verifyForm.addEventListener('submit',async function(event){
   event.preventDefault();
   const submit=verifyForm.querySelector('button'), request=++revealRequest;
   submit.disabled=true;verifyError.hidden=true;
   const data={password:password.value};password.value='';
   try{
    const result=await api.request('/api/admin/operations/renewal/'+provider+'/credentials/',{method:'POST',data});
    if(!credentials.open||request!==revealRequest)return;
    account.textContent=result.username;secret.textContent=result.password;
    verifyForm.hidden=true;revealResult.hidden=false;
    revealTimer=win.setTimeout(closeReveal,30000);
   }catch(error){
    if(!credentials.open||request!==revealRequest)return;
    verifyError.textContent=error.message;verifyError.hidden=false;password.focus();
   }finally{
    if(request===revealRequest)submit.disabled=false;
   }
  });
  renewalLinks.forEach(function(link){
   function confirmRenewal(event){
    if(!link.hasAttribute('href')||!win.confirm(T.admin_ops_renew_confirm+'\n'+link.hostname))event.preventDefault();
   }
   link.addEventListener('click',confirmRenewal);
   link.addEventListener('auxclick',event=>{if(event.button===1)confirmRenewal(event)});
  });
  let diskOpen=false,diskBusy=false,cleanBusy=false;
  const numberFormat=new Intl.NumberFormat('zh-CN',{maximumFractionDigits:2});
  const percentFormat=new Intl.NumberFormat('zh-CN',{style:'percent',maximumFractionDigits:1});
  const timeFormat=new Intl.DateTimeFormat('zh-CN',{timeZone:'Asia/Hong_Kong',dateStyle:'short',timeStyle:'medium'});
  function formatBytes(bytes){
   if(!Number.isFinite(bytes))return '—';
   const units=['B','KiB','MiB','GiB','TiB'];
   let index=0;
   while(bytes>=1024&&index<units.length-1){bytes/=1024;index++}
   return numberFormat.format(bytes)+' '+units[index];
  }
  function formatTime(timestamp){
   return timestamp?timeFormat.format(new Date(timestamp)):'—';
  }
  function display(key,text){readouts.get(key).textContent=text}
  function meter(key,usage){
   display(key+'-usage',usage?formatBytes(usage.used)+' / '+formatBytes(usage.total):'—');
   const element=meters.get(key);
   element.max=usage?.total||1;
   element.value=usage?.used||0;
   element.hidden=!usage;
  }
  const cloudStates={
   not_configured:T.admin_ops_cloud_pending,
   loading:T.admin_ops_cloud_loading,
   unavailable:T.admin_ops_unavailable
  };
  function cloudAsOf(status,liveLabel){
   const label=status.state==='stale'?T.admin_ops_cloud_cached:liveLabel||T.admin_ops_cloud_checked;
   return label+' '+formatTime(status.updated_at);
  }
  const diskSeries=[
   ['learning',T.admin_quota_learning_files,'blue'],
   ['skills',T.admin_ops_disk_skills,'violet'],
   ['tools',T.admin_ops_disk_tools,'cyan'],
   ['wps',T.admin_ops_disk_wps,'rose'],
   ['music',T.admin_ops_music_files,'pink'],
   ['database',T.admin_ops_database,'amber'],
   ['uploads',T.admin_ops_disk_uploads,'green'],
   ['website',T.admin_ops_disk_website,'indigo'],
   ['unattributed','待核实差额','slate'],
   ['reserved',T.admin_ops_disk_reserved,'orange'],
   ['available',T.admin_quota_available,'free']
  ];
  const memorySeries=[
   ['program',T.admin_ops_memory_program,'blue'],
   ['cache',T.admin_ops_memory_cache,'cyan'],
   ['kernel',T.admin_ops_memory_kernel,'violet'],
   ['other',T.admin_ops_memory_other,'slate'],
   ['combined',T.admin_ops_memory_combined,'deep-blue'],
   ['free',T.admin_ops_memory_free,'free']
  ];

  function usageRow(label,size,emphasis=false){
   const value=n('dd','',formatBytes(size));
   if(Number.isFinite(size))value.title=size.toLocaleString('zh-CN')+' B';
   const row=n('div',emphasis?'admin-quota-available':'');
   row.append(n('dt','',label),value);
   return row;
  }
  function renderCapacity(ring,list,series,values,data,totalLabel){
   const total=data?.total;
   ring.hidden=!(total>0);
   const rows=[],stops=[];
   let cumulative=0;
   for(const [key,label,color] of series){
    const size=values[key];
    if(!Number.isFinite(size)||size<0)continue;
    const row=usageRow(label,size);
    const dot=n('span','admin-capacity-dot');
    dot.style.setProperty('--capacity-color','var(--capacity-'+color+')');
    dot.setAttribute('aria-hidden','true');
    row.firstElementChild.prepend(dot);
    if(total>0){
     row.lastElementChild.title+=' · '+percentFormat.format(size/total);
     if(size){
      const start=cumulative/total*100;
      cumulative+=size;
      stops.push('var(--capacity-'+color+') '+start+'% '+Math.min(100,cumulative/total*100)+'%');
     }
    }
    rows.push(row);
   }
   if(Number.isFinite(total))rows.push(usageRow(totalLabel,total,true));
   list.replaceChildren(...rows);
   if(ring.hidden)return;
   ring.style.setProperty('--capacity-segments',stops.length?'conic-gradient('+stops.join(',')+')':'var(--capacity-free)');
   ring.firstElementChild.textContent=percentFormat.format(data.used/total);
   ring.lastElementChild.textContent=T.admin_ops_capacity_used+' '+formatBytes(data.used);
  }
  function showMemory(data){
   const usage=data?{...data,used:data.working??data.used}:null;
   meter('memory',usage);
   renderCapacity(memoryRing,memoryList,memorySeries,usage?.breakdown||{},usage,T.admin_ops_memory_total);
   if(usage?.total){
    const ratio=usage.used/usage.total*100;
    memoryRing.style.setProperty('--capacity-segments','conic-gradient(var(--capacity-blue) '+ratio+'%,var(--capacity-free) 0)');
    memoryRing.lastElementChild.textContent='估算占用 '+formatBytes(usage.used);
    memoryList.querySelectorAll('.admin-capacity-dot').forEach(dot=>dot.remove());
    const estimates=[usageRow('整机估算占用',usage.used),usageRow('整机可用（含可回收）',usage.available)];
    estimates.forEach((row,i)=>{
     const dot=n('span','admin-capacity-dot');
     dot.style.setProperty('--capacity-color',i?'var(--capacity-free)':'var(--capacity-blue)');
     dot.setAttribute('aria-hidden','true');
     row.firstElementChild.prepend(dot);
    });
    if(Number.isFinite(data.process_rss))estimates.push(usageRow('本站进程常驻内存',data.process_rss));
    memoryList.prepend(...estimates,usageRow('整机明细（含缓存）',data.used,true));
    if(data.swap_total)memoryList.append(usageRow('交换空间已用',data.swap_used));
   }
   display('memory-available',data?'系统预计可回收约 '+formatBytes(Math.max(0,data.used-usage.used)):'');
  }
  async function loadDiskInventory(){
   if(diskBusy||!diskOpen)return;
   diskBusy=true;
   if(!diskList.children.length)diskStatus.textContent=T.admin_ops_inventory_loading;
   try{
    const data=await api.request('/api/admin/operations/disk/');
    if(data.state!=='ready')return;
    diskStatus.textContent=data.volume+' · '+T.admin_ops_inventory_stamp+' '+formatTime(data.measured_at);
    diskStatus.textContent+=data.host_scan?' · 主机盘点':' · 站点权限盘点';
    if(data.partial)diskStatus.textContent+='。部分目录未完成统计';
    if(data.pending_paths?.length)diskStatus.textContent+='，待扫描 '+data.pending_paths.join('、');
    if(data.unreadable_count)diskStatus.textContent+='，'+data.unreadable_count+' 处受限';
    if(data.unattributed)diskStatus.textContent+='。差额为分区已用减去盘点总和，可能含受限目录、文件系统开销和统计期间的变化。';
    const values={...data.buckets,unattributed:data.unattributed,reserved:data.reserved,available:data.available};
    diskFolders.hidden=!data.folders.length;
    const categories=new Map();
    for(const folder of data.folders){
     const key=folder.category||'其他目录';
     categories.set(key,(categories.get(key)||0)+folder.bytes);
    }
    const colors=['deep-blue','orange','cyan','green','violet','rose','indigo','amber'];
    const hostSeries=[...categories].sort((a,b)=>b[1]-a[1]).map(([label,bytes],index)=>{
     const key='folder-'+index;
     values[key]=bytes;
     return [key,label,colors[index%colors.length]];
    });
    const series=[...diskSeries.slice(0,-3),...hostSeries,...diskSeries.slice(-3)];
    renderCapacity(diskRing,diskList,series.filter(([key])=>values[key]>0||key==='available'),values,data,T.admin_ops_disk_total);
    diskFolders.querySelector('summary').textContent='按目录查看占用';
    diskFolders.querySelector('dl').replaceChildren(...data.folders.map(folder=>usageRow(folder.path,folder.bytes)));
   }catch(error){
    diskStatus.textContent=error.message;
   }finally{
    diskBusy=false;
   }
  }
  function showQuota(data){
   meter('disk',data.disk);
   display('host-time',T.admin_ops_loaded_at+' '+formatTime(data.updated_at));
   showMemory(data.memory);
   loadDiskInventory();
   const traffic=data.traffic;
   meter('traffic',traffic.value);
   display('traffic-note',traffic.value?[
    T.admin_ops_cloud_remaining+' '+formatBytes(traffic.value.available),
    T.admin_ops_cloud_period_end+' '+formatTime(traffic.value.period_end),
    cloudAsOf(traffic)
   ].join(' · '):cloudStates[traffic.state]||T.admin_ops_cloud_no_package);
  }
  function showRenewal(data){
   const domain=data.domain_expiry_status;
   const domainLabels={manual:'手动配置',fallback:'阿里云查询暂不可用 · 显示手动配置',
    loading:'正在查询阿里云',unavailable:'暂时无法查询阿里云',not_configured:'未配置域名到期时间'};
   display('domain-expiry',domain.value?formatTime(domain.value):domainLabels[domain.state]||'—');
   const syncNote=domain.updated_at?cloudAsOf(domain,'阿里云查询时间'):domain.value?domainLabels[domain.state]:'';
   display('domain-sync',[domain.domain,syncNote].filter(Boolean).join(' · '));
   readouts.get('domain-sync').hidden=!domain.domain&&!syncNote;
   revealButtons.forEach(button=>{button.hidden=!api.getUser()?.is_superuser});
   const server=data.server_expiry;
   let expiry=server.value?formatTime(server.value):cloudStates[server.state]||'—';
   if(server.state==='stale')expiry+=' · '+cloudAsOf(server);
   display('server-expiry',expiry);
   renewalLinks.forEach(function(link){
    const url=data[link.dataset.renewalLink+'_url'];
    if(url){link.href=url;link.removeAttribute('aria-disabled')}
   });
  }
  async function refresh(panel,request){
   try{
    const data=await api.request('/api/admin/operations/'+panel+'/');
    if(request!==ticket)return;
    if(panel==='quota')showQuota(data);
    else showRenewal(data);
   }catch(error){
    if(request!==ticket)return;
    display(panel==='quota'?'host-time':'domain-expiry',T.admin_ops_unavailable);
   }finally{
    if(request===ticket)pollTimer=win.setTimeout(()=>refresh(panel,request),15000);
   }
  }
  const cleanEndpoint='/api/admin/operations/disk-cleanup/';
  const cleanupLabels={
   history:'历史整站备份',recycle:T.admin_ops_cleanup_recycle,temporary:T.admin_ops_cleanup_temporary,
   sudoers_empty:'空 sudoers 临时目录',
   disk_cache:T.admin_ops_cleanup_disk_cache,memory_cache:T.admin_ops_cleanup_memory_cache
  };
  function requiresConfirmation(id){
   return id.startsWith('history:')||id.startsWith('deployment:')||id.startsWith('sudoers_empty:');
  }
  function setCleanBusy(busy){
   cleanBusy=busy;
   cleanClose.disabled=busy;
   cleanCancel.disabled=busy;
   cleanItems.querySelectorAll('input').forEach(input=>{input.disabled=busy});
   syncCleanSelection();
  }
  function syncCleanSelection(showCount=false){
   const inputs=Array.from(cleanItems.querySelectorAll('input'));
   const selected=inputs.filter(input=>input.checked);
   const checked=selected.length;
   const bytes=selected.reduce((sum,input)=>sum+Number(input.dataset.bytes),0);
   const regular=inputs.filter(input=>!requiresConfirmation(input.value));
   cleanAll.checked=regular.length>0&&regular.every(input=>input.checked);
   cleanAll.indeterminate=!cleanAll.checked&&regular.some(input=>input.checked);
   cleanAll.disabled=cleanBusy||!regular.length;
   cleanSubmit.disabled=cleanBusy||!checked;
   if(showCount)cleanResult.textContent=T.admin_ops_cleanup_selected.replace('{count}',checked)+' · 预计释放 '+formatBytes(bytes);
  }
  function renderCleanup(items){
   const bySize=items.slice().sort((a,b)=>Number(b.kind==='deployment')-Number(a.kind==='deployment')
    ||(b.size||0)-(a.size||0));
   cleanItems.replaceChildren(...bySize.map(item=>{
    const input=n('input');
    input.type='checkbox';
    input.value=item.id;
    input.dataset.bytes=String(item.size||0);
    const content=n('span','',item.kind==='history'?'整站备份 · '+formatTime(new Date(item.modified*1000).toISOString()):item.name);
    const details=[cleanupLabels[item.kind],item.location];
    if(item.kind==='deployment'){
     details[0]=item.empty_stage?'网站更新空目录':
      item.deployment_type==='stage'?'网站更新解包目录':'网站更新上传包';
     details.push(formatTime(new Date(item.modified*1000).toISOString()));
    }
    if(item.kind==='sudoers_empty')details.push(formatTime(new Date(item.modified*1000).toISOString()));
    content.append(n('small','',details.filter(Boolean).join(' · ')));
    const label=n('label');
    label.append(input,content,n('span','',item.count?item.count+' 项':formatBytes(item.size)));
    const row=n('li');
    row.append(label);
    return row;
   }));
   syncCleanSelection();
  }
  function renderHeldStages(data={}){
   const held=data.held_stages||[];
   heldDetails.hidden=!held.length;
   heldDetails.replaceChildren();
   if(!held.length)return;
   const labels={
    recent:'48 小时保护期内',recent_metadata:'文件属性在最近 48 小时内有变化',
    ownership_or_type:'属主、权限、文件类型或分区不符',
    unrecognized_contents:'包含未识别的文件或目录',mount:'目录内存在挂载点',
    entry_limit:'目录条目超过扫描上限',unreadable:'读取失败',in_use:'仍有进程使用'
   };
   heldDetails.append(n('summary','','暂保留的解包目录（'+(data.held_stage_count||held.length)+' 项）'));
   const entries=n('ul','admin-cleanup-items');
   held.forEach(item=>{
    const nextCheck=item.ready?' · '+formatTime(new Date(item.ready*1000).toISOString())+' 后重新检查':'';
    const row=n('li','',item.name+' · '+(labels[item.reason]||'未通过检查')+nextCheck);
    if(item.where)row.append(n('small','',' · '+item.where));
    entries.append(row);
   });
   heldDetails.append(entries);
  }
  cleanButton.addEventListener('click',async function(){
   if(cleanup.open)return;
   cleanup.showModal();
   renderCleanup([]);
   renderHeldStages();
   cleanResult.textContent=T.admin_ops_inventory_loading;
   try{
    const data=await api.request(cleanEndpoint);
    if(!cleanup.open)return;
    const hints=['可清理缓存、过期临时文件和到期回收站。'];
    hints.push(data.deployment_available
     ?'网站更新文件保留最近 48 小时及最新 2 份上传包。更新文件需单独勾选。'
     :'主机清理组件未就绪，当前无法读取 /tmp 中的更新文件。');
    if(data.history_available)hints.push('整站备份保留最近 7 天及最新 3 份，清理后会失去对应恢复点。');
    if(data.empty_sudoers_available)hints.push('空 sudoers 临时目录需超过 48 小时且无人占用，再单独勾选。Snap 和 systemd 私有目录由系统管理。');
    cleanup.querySelector('.admin-hint').textContent=hints.join('');
    renderCleanup(data.items);
    renderHeldStages(data);
    cleanResult.textContent=data.items.length?T.admin_ops_cleanup_selected.replace('{count}',0):T.admin_ops_cleanup_empty;
   }catch(error){cleanResult.textContent=error.message}
  });
  cleanClose.addEventListener('click',()=>cleanup.close());
  cleanCancel.addEventListener('click',()=>cleanup.close());
  cleanup.addEventListener('cancel',event=>{if(cleanBusy)event.preventDefault()});
  cleanAll.addEventListener('change',function(){
   cleanItems.querySelectorAll('input').forEach(input=>{
    if(!requiresConfirmation(input.value))input.checked=cleanAll.checked;
   });
   syncCleanSelection(true);
  });
  cleanItems.addEventListener('change',()=>syncCleanSelection(true));
  cleanForm.addEventListener('submit',async function(event){
   event.preventDefault();
   const items=Array.from(cleanItems.querySelectorAll('input:checked'),input=>input.value);
   if(cleanBusy||!items.length)return;
   const history=items.filter(id=>id.startsWith('history:'));
   const deployment=items.filter(id=>id.startsWith('deployment:'));
   const emptySudoers=items.filter(id=>id.startsWith('sudoers_empty:'));
   if(history.length&&!win.confirm('将永久删除 '+history.length+' 份历史整站备份，包含当时的数据库和上传文件副本。确认清理？'))return;
   if(deployment.length&&!win.confirm('将永久删除 '+deployment.length+' 项过期网站更新文件。请先确认仍需用于重装或回滚的更新包已有副本。确认清理？'))return;
   if(emptySudoers.length&&!win.confirm('确认清理所选 '+emptySudoers.length+' 个空 sudoers 临时目录？'))return;
   setCleanBusy(true);
   cleanResult.textContent=T.admin_ops_cleanup_running;
   try{
    const result=await api.request(cleanEndpoint,{method:'POST',data:{
     items,confirm_history:!!history.length,confirm_deployment:!!deployment.length,confirm_empty_sudoers:!!emptySudoers.length
    }});
    const messages=[T.admin_ops_cleanup_result.replace('{removed}',result.removed).replace('{size}',formatBytes(result.bytes))];
    if(result.memory_cache)messages.push(T.admin_ops_cleanup_memory_result.replace('{count}',result.memory_cache));
    if(result.skipped||result.failed)messages.push(T.admin_ops_cleanup_skipped.replace('{count}',result.skipped+result.failed));
    cleanResult.textContent=messages.join(' ');
    cleanResult.focus();
    renderCleanup([]);
    const updated=await api.request(cleanEndpoint);
    renderCleanup(updated.items);
    renderHeldStages(updated);
    if(activePanel==='quota'){
     win.clearTimeout(pollTimer);
     refresh('quota',++ticket);
    }
   }catch(error){
    cleanResult.textContent=error.message;
   }finally{setCleanBusy(false)}
  });
  function showBreakdown(selected){
   breakdowns.hidden=!selected;
   diskOpen=selected?.getAttribute('aria-controls')==='admin-disk-breakdown';
   loadDiskInventory();
   breakdownOptions.forEach(function([button,panel]){
    const active=button===selected;
    panel.hidden=!active;
    button.setAttribute('aria-expanded',String(active));
   });
  }
  function showDetails(selected){
   const panel=selected?.getAttribute('aria-controls')==='admin-quota-panel'?'quota':selected?'renewal':null;
   if(panel!=='quota')showBreakdown(null);
   details.hidden=!selected;
   options.forEach(function([button,detail]){
    const active=button===selected;
    detail.hidden=!active;
    button.setAttribute('aria-expanded',String(active));
   });
   if(panel!==activePanel){
    activePanel=panel;
    win.clearTimeout(pollTimer);
    ++ticket;
    if(panel)refresh(panel,ticket);
   }
  }
  function setExpanded(open){
   operations.classList.toggle('expanded',open);
   toggle.setAttribute('aria-expanded',String(open));
   toggle.setAttribute('aria-label',open?T.admin_operations_collapse:T.admin_operations_expand);
   tools.inert=!open;
   if(!open)showDetails(null);
  }
  toggle.addEventListener('click',function(){
   setExpanded(toggle.getAttribute('aria-expanded')==='false');
  });
  options.forEach(function([button]){
   button.addEventListener('pointerenter',function(event){
    if(event.pointerType!=='touch')showDetails(button);
   });
   button.addEventListener('focus',function(){showDetails(button)});
   button.addEventListener('click',function(){showDetails(button)});
  });
  breakdownOptions.forEach(function([button]){
   button.closest('.admin-quota-breakdown-row').addEventListener('pointerenter',function(event){
    if(event.pointerType!=='touch')showBreakdown(button);
   });
   button.addEventListener('focus',function(){showBreakdown(button)});
   button.addEventListener('click',function(){showBreakdown(button)});
  });
  details.querySelector('.admin-quota-traffic').addEventListener('pointerenter',function(event){
   if(event.pointerType!=='touch')showBreakdown(null);
  });
  operations.addEventListener('pointerleave',function(event){
   if(event.pointerType!=='touch'&&!guide.open&&!operations.querySelector(':focus-visible'))showDetails(null);
  });
  operations.addEventListener('focusout',function(event){
   if(!guide.open&&!operations.contains(event.relatedTarget)&&!operations.matches(':hover'))showDetails(null);
  });
  doc.addEventListener('pointerdown',function(event){
   if(!guide.open&&toggle.getAttribute('aria-expanded')==='true'&&!operations.contains(event.target))setExpanded(false);
  });
  operations.addEventListener('keydown',function(event){
   if(event.key!=='Escape'||toggle.getAttribute('aria-expanded')==='false')return;
   event.preventDefault();
   toggle.focus();
   setExpanded(false);
  });
  root.appendChild(operations);
  return function(){if(imageDialog.open)imageDialog.close();if(guide.open)guide.close();setExpanded(false);closeReveal();if(cleanup.open&&!cleanBusy)cleanup.close()};
 }
 function mountWorkspace(){
  var workspace=n('div','admin-workspace'),rail=n('nav','admin-rail'),brand=n('div','admin-brand');
  rail.setAttribute('aria-label','管理导航');
  var railKey='cabin_admin_rail_collapsed',collapsed=false;
  try{collapsed=win.localStorage?.getItem(railKey)==='1'}catch(_){}
  var brandRow=n('div','admin-brand-row'),brandCopy=n('div','admin-brand-copy');
  brandCopy.append(n('strong','',D.site.title+' 管理'),n('small','','内容与账号工作台'));
  var railToggle=b('','admin-rail-toggle',function(){setRailCollapsed(!collapsed)});
  function setRailCollapsed(next){
   collapsed=!!next;
   workspace.classList.toggle('is-rail-collapsed',collapsed);

   railToggle.title=collapsed?'展开侧边栏':'收起侧边栏';
   railToggle.setAttribute('aria-label',collapsed?'展开管理导航':'收起管理导航');
   railToggle.setAttribute('aria-expanded',String(!collapsed));
   try{win.localStorage?.setItem(railKey,collapsed?'1':'0')}catch(_){}
  }
  brandRow.append(brandCopy,railToggle);
  brand.appendChild(brandRow);
  const railList=n('div','admin-rail-list');
  brandRow.prepend(railIcon('admin'));
  rail.append(brand,railList);
  var required={users:['users'],content:['navigation'],resources:['resources','music','rules'],welcome:['welcome'],uploads:['review'],invoices:['invoice_ocr','invoice_verify','invoice_review','invoice_stats','invoice_cost','invoice_original','invoice_correct'],visits:['visits'],recycle:['recycle'],settings:['site','login','mail','formats']};
  tabs.forEach(function(tab){
   if(!required[tab[0]].some(has)&&!(tab[0]==='invoices'&&has('rules')&&has('review')))return;
   var link=a('','#admin/'+tab[0],'admin-tab');
   link.title=tab[1];
   link.dataset.tab=tab[0];link.setAttribute('aria-label',tab[1]);
   link.append(railIcon(tab[0]),n('span','admin-tab-text',tab[1]));
   tabLinks.set(tab[0],link);
   railList.appendChild(link);
  });
  var backLink=a('','#welcome','admin-back');
  backLink.title='返回网站';
  backLink.setAttribute('aria-label','返回网站');backLink.append(railIcon('back'),n('span','admin-tab-text','返回网站'));
  railList.appendChild(backLink);
  mountRail(railList,railToggle,()=>collapsed&&win.innerWidth>760,a=>{
   const items=[[a.title,a.dataset.route]];
   if(a.dataset.tab==='resources'&&has('music')&&(has('rules')||has('resources')))items.push(['音乐盒','#admin/resources/music',1]);
   if(a.dataset.tab==='invoices'){
    if(['invoice_review','invoice_stats','invoice_original','invoice_correct'].some(has))items.push(['异常与复核','#admin/invoices/review',1]);
    if(has('invoice_ocr')||has('invoice_verify')||has('invoice_cost')||(has('rules')&&has('review')))items.push(['文件夹规则','#admin/invoices/rules',1]);
   }
   if(a.dataset.tab==='uploads')items.push(['待审核','#admin/uploads/pending',1],['已通过','#admin/uploads/approved',1],['未通过','#admin/uploads/rejected',1]);
   return items;
  });
  if(has('review')||has('invoice_review')){
   win.setInterval(refreshCounts,30000);
   doc.addEventListener('visibilitychange',refreshCounts);
   let timer;
   win.addEventListener('cabin-review-changed',()=>{clearTimeout(timer);timer=setTimeout(refreshCounts,350)});
  }
  setRailCollapsed(collapsed);
  panel=n('div','admin-main');
  workspace.append(rail,panel);
  root.appendChild(workspace);
  if(has('operations'))closeOperations=mountOperations();
 }
 let countTicket=0;
 async function refreshCounts(){
  if(doc.hidden||doc.documentElement.dataset.page!=='admin'||!(has('review')||has('invoice_review')))return;
  const ticket=++countTicket;
  try{
   const result=await api.request('/api/admin/rail-counts/');
   if(ticket!==countTicket)return;
   for(const key of ['uploads','invoices']){
    const link=tabLinks.get(key),value=result[key];
    if(!link||value==null)continue;
    let badge=link.querySelector('.rail-count');
    if(!badge){badge=n('span','rail-count');link.append(badge)}
    badge.textContent=value>99?'99+':String(value);
    link.setAttribute('aria-label',link.title+'，待处理 '+value+' 项');
   }
  }catch{}
 }
 async function show(tab,subview){
  if(!api.getUser()?.is_admin)return;
  if(!panel)mountWorkspace();
  refreshCounts();
  if(!tabLinks.has(tab))tab=tabLinks.keys().next().value;
  if(!tab){panel.replaceChildren(note('当前没有已授权的管理页面。'));return}
  var ticket=++sequence;
  tabLinks.forEach(function(link,key){
   link.classList.toggle('active',key===tab);
   if(key===tab)link.setAttribute('aria-current','page');else link.removeAttribute('aria-current');
  });
  var header=n('div','admin-heading'),title=n('div'),headingActions=n('div','admin-heading-actions');
  title.append(n('div','eyebrow','ADMIN / '+tab.toUpperCase()),n('h1','',tabs.find(function(t){return t[0]===tab})[1]),n('p','',({welcome:'选择全站品牌图标，管理首页展示的下载资源。',invoices:'逐票核对原件、查验结果及有效金额。',users:'按账号、角色或状态定位用户，跨页选择后统一处理。',visits:'查看全站记录或追踪单个账号的访问时间线。',settings:'各组单独保存，切换分类时保留当前草稿。'})[tab]||T.admin_intro));
  headingActions.appendChild(pill(api.getUser().is_superuser?'超级管理员':'管理员',true));
  var inlinePreview=null;
  if(tab==='content'){
   inlinePreview=buildNavigationPreview();
   var preview=b('预览','auth-button admin-preview',function(){
    inlinePreview.hidden=!inlinePreview.hidden;
    preview.textContent=inlinePreview.hidden?'预览':'收起预览';
    preview.setAttribute('aria-expanded',String(!inlinePreview.hidden));
   });
   preview.setAttribute('aria-expanded','false');
   preview.setAttribute('aria-controls',inlinePreview.id);
   headingActions.appendChild(preview);
  }
  header.append(title,headingActions);
  var loading=n('div','admin-loading-skeleton');
  loading.setAttribute('aria-label','正在读取数据');
  loading.append(n('i'),n('i'),n('i'));
  panel.replaceChildren(header,loading);
  if(inlinePreview)loading.before(inlinePreview);
  try{
   var content=n('div','admin-panel-content');
   if(tab==='users')await usersPage(content);
   else if(tab==='content'){
    var categories=await api.request('/api/admin/categories/');
    await navigationSettings(content,categories.items);
   }
   else if(tab==='resources')await resourcesPage(content,subview);
   else if(tab==='welcome')await welcomePage(content);
   else if(tab==='uploads')await Promise.all([api.directory.history(content,true),reviewPage(content,subview),reviewSharedFiles(content)]);
   else if(tab==='invoices')await cabinInvoiceDesk(doc,win,api).admin(content,subview);
   else if(tab==='visits')await visitsPage(content);
   else if(tab==='recycle')await recyclePage(content);
   else await settingsPage(content);
   if(ticket!==sequence)return;
   loading.replaceWith(content);
   if(motion&&motion.enter)motion.enter(content);
  }catch(error){
   if(ticket!==sequence)return;
   loading.replaceWith(statusError(error.message));
   if(error.status===401||error.status===403){try{var session=await api.refreshSession();api.setUser(session.user);if(!session.user||!session.user.is_admin)win.location.hash='#welcome'}catch(e){}}
  }
 }
 return {show:show,leaveRoute:leaveRoute};
}
