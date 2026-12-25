function createCabinAdmin(D,doc,win,api,notify,motion,icon,transfers){
 "use strict";
 var T=D.text;
 var root=doc.getElementById("admin-content"),dialog=doc.getElementById("admin-editor"),form=doc.getElementById("admin-editor-form"),fields=doc.getElementById("admin-editor-fields"),controls={},submitAction=null,sequence=0;
 var editorRequest=0,saveButton=doc.getElementById('admin-editor-save');
 var tabs=[['users',T.admin_users,'◎'],['content',T.admin_content,'▤'],['resources',T.admin_resources,'⇩'],['welcome',T.admin_welcome,'↓'],['uploads',T.admin_uploads,'✓'],['invoices','发票管理','▧'],['visits',T.admin_visits,'◷'],['recycle',T.admin_recycle,'♲'],['settings',T.admin_settings,'⚙']];
 var panel=null,tabLinks=new Map(),closeOperations=null;
 function n(tag,cls,text){var node=doc.createElement(tag);if(cls)node.className=cls;if(text!==undefined)node.textContent=text;return node}
 function b(text,cls,action){var button=n('button',cls,text);button.type='button';if(action)button.addEventListener('click',action);return button}
 function a(text,href,cls){var link=n('a',cls,text);link.href=href;return link}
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
  controls[key]=input;wrap.append(title,input);if(options.hint)wrap.appendChild(note(options.hint));(parent||fields).appendChild(wrap);return input;
 }
 function editor(title,build,save){
  controls={};fields.replaceChildren();doc.getElementById('admin-editor-title').textContent=title;
  doc.getElementById('admin-editor-error').hidden=true;
  saveButton.disabled=false;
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
  if(actionPanel.open)actionPanel.close();
  closeOperations?.();
 }

 const actionPanel=n('dialog','resource-actions-dialog');
 actionPanel.setAttribute('aria-labelledby','resource-actions-title');
 actionPanel.setAttribute('aria-describedby','resource-actions-name');
 const actionHeading=n('h2');
 actionHeading.id='resource-actions-title';
 const resourceName=n('p');
 resourceName.id='resource-actions-name';
 const actionHeader=n('header','admin-editor-head');
 const closeActions=b('×','icon-btn',()=>actionPanel.close());
 closeActions.setAttribute('aria-label','关闭操作面板');
 actionHeader.append(actionHeading,closeActions);
 const actionChoices=n('div','resource-action-list');
 actionPanel.append(actionHeader,resourceName,actionChoices);
 doc.body.append(actionPanel);
 actionPanel.addEventListener('close',()=>{
  if(!actionPanel.open)actionChoices.replaceChildren();
 });
 function actionGroup(label,name,choices){
  choices=choices.filter(([title])=>{
   if(/下载密码|可见度设置/.test(title))return has('access');
   if(/下载设置|版本发布|发布版本/.test(title))return has('publish');
   if(/命名规则/.test(title))return has('rules');
   return true
  });
  if(!choices.length)return n('span');
  const trigger=b(label,'button resource-action-group',()=>{
   ++editorRequest;
   actionHeading.textContent=label;
   resourceName.textContent=name;
   actionChoices.replaceChildren(...choices.map(([title,description,run])=>{
    const option=b('','resource-action-choice',()=>{
     actionPanel.close();
     run(trigger);
    });
    option.setAttribute('aria-label',title);
    option.append(n('strong','',title),n('span','',description));
    return option;
   }));
   actionPanel.showModal();
   actionChoices.firstElementChild.focus({preventScroll:true});
  });
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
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
 function reload(){win.location.reload()}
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
 function ledger(card,labels){
  var box=n('div','ac-scroll'),table=n('table','ac-table'),head=n('thead'),titles=n('tr'),body=n('tbody');
  labels.forEach(function(label){var th=n('th');th.append(label);titles.append(th)});
  head.append(titles);table.append(head,body);box.append(table);card.append(box);return body
 }
 var accounts='/api/admin/accounts/',excel=accounts+'excel/';
 function postAccount(data){return api.request(accounts,{method:'POST',data:data})}
 function userEditor(user,refresh,matrix){
  var grantData=function(){return {}};
  editor(user?'编辑用户':'新增用户',function(){
   field('用户名','username',user?.username||'',{required:true,readonly:!!user&&!has('rename')});
   field('邮箱','email',user?.email||'',{type:'email',readonly:!!user&&(!has('email')||user.needs_activation)});
   if(!user?.is_superuser){
    var enabled=field('账号启用','active',user?user.active:true,{type:'checkbox'});
    enabled.disabled=!!user&&!has('state')
   }
   if(!user||has('password')&&!user.needs_activation)field(user?'设置新密码':'初始密码','password','',{type:'password',required:!user,hint:user?'留空保留现有密码。':'至少 8 个字符。'});
   if(!matrix||user?.is_superuser||user?.needs_activation)return;
   var role=field('角色','role',user?.role||'user',{options:[['user','普通用户'],['admin','管理员']]}),
       panel=n('section','ac-grants'),tools=n('div','ac-tools'),grid=n('div','ac-grid'),checks={},templates=matrix.templates;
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
   fields.append(panel);role.onchange=function(){panel.hidden=role.value!=='admin'};role.onchange()
  },async function(data){
   if(data.role==='admin'&&!win.confirm('确认授予所选管理员权限？'))throw new Error('请核对权限后重新保存');
   await api.request('/api/admin/users/'+(user?user.id+'/':''),{method:user?'PATCH':'POST',data:Object.assign(data,grantData())});
   if(user&&user.id===api.getUser().id)await api.refreshSession();
   notify('用户信息已保存');await refresh()
  })
 }
 async function usersPage(container){
  var endpoint='/api/admin/users/',selected=new Set(),page=1,trash=false,revision=0,last,loaded=false;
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
   return v
  }
  function commands(){
   actions.replaceChildren();heading.firstChild.textContent=trash?'账号回收站':'账号目录';
   if(has('restore'))actions.append(b(trash?'返回用户列表':'账号回收站','ac-btn',function(){trash=!trash;clear()}));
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
   if(has('import')&&has('bulk'))actions.append(a('下载模板',excel+'?template=1','ac-btn'),b('导入 Excel','ac-btn',chooseSheet));
   if(has('export'))actions.append(b('导出 Excel','ac-btn',function(){
    var params=query();if(selected.size)params.set('ids',Array.from(selected).join(','));
    var anchor=a('',excel+'?'+params);anchor.download='AuditCabin-users.xlsx';anchor.click()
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
      if(res.rows.some(r=>r.fields.includes('new')))field('新用户统一临时密码','password','',{type:'password',hint:'至少 8 位，有效期 7 天。共享密码可能被他人抢先使用，请及时通知用户。'});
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
     if(action==='temporary')field('新临时密码','password','',{type:'password',required:true});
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
  function render(){
   list.replaceChildren();commands();selection();
   var all=tick('全选本页',false,function(on){last.items.forEach(u=>on?selected.add(u.id):selected.delete(u.id));render()});
   function sync(){var count=last.items.filter(u=>selected.has(u.id)).length;all.checked=!!count&&count===last.items.length;all.indeterminate=!!count&&!all.checked}
   sync();
   var body=ledger(list,[all,'账号 / 邮箱','角色','状态',trash?'移除 / 到期':'注册时间','操作']);
   last.items.forEach(function(u){
    var row=n('tr'),check=n('td'),name=n('td'),role=n('td'),state=n('td'),dateCell=n('td','num'),cell=n('td'),tools=n('div','ac-inline');
    var own=u.id===api.getUser().id,editable=!u.is_admin||!!matrix,approved=u.registration_status==='approved';
    check.append(tick('选择 '+u.username,selected.has(u.id),function(on){on?selected.add(u.id):selected.delete(u.id);sync();selection()}));
    name.append(n('strong','',u.username+(own?' · 我':'')),n('small','',u.email||'未设置邮箱'));
    role.append(pill(u.is_superuser?'超级管理员':u.is_admin?'管理员':'普通用户',u.is_admin));
    state.append(pill(!approved?(u.registration_status==='pending'?'待审核':'未通过'):!u.active?'停用':u.needs_activation?'待激活':'启用',u.active&&!u.needs_activation));
    dateCell.textContent=date(trash?u.removed:u.created_at);
    if(trash){
     dateCell.append(n('small','',u.removed_by+' · '+date(u.expires)+' 到期'));
     if(editable)tools.append(b('恢复','ac-btn',()=>apply('restore','恢复',[u.id])))
    }else if(editable){
     if(approved&&(matrix||['email','rename','password','state'].some(has)))tools.append(b('编辑','ac-btn',()=>userEditor(u,refresh,matrix)));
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
   field('公开显示','visible',item?item.visible:true,{type:'checkbox',hint:item&&item.protected?'内置加载项分类须保留公开。':''});
  },async function(data){
   var result=await api.request('/api/admin/categories/'+(item?item.id+'/':''),{method:item?'PATCH':'POST',data:data});
   reloadCategory(result.item.id);
  });
 }
 function resourceEditor(item,categories,initialCategory){
  var guideEditor;
  editor(item?'修改资源与功能':'新增资源',function(){
   var basic=n('div','admin-editor-grid');fields.appendChild(basic);
   field('资源标识','id',item?item.id:'',{required:true,readonly:!!item},basic);field('所属分类','category',item?item.category:initialCategory,{options:categories.map(function(c){return[c.id,c.name]}),readonly:!!(item&&item.builtin)},basic);
   field('资源名称','name',item?item.name:'',{required:true},basic);field('版本','version',item?item.version:'1.0.0',{required:true,readonly:!!(item&&item.builtin),hint:item&&item.builtin?'当前附件版本在下载设置或更新附件中维护。':'填写三段版本号，例如 1.0.1。'},basic);
   field('一句话介绍','summary',item?(item.summary||item.tagline):'',{required:true});field('详细介绍','purpose',item?item.purpose:'',{type:'textarea',required:true});
   var meta=n('div','admin-editor-grid');fields.appendChild(meta);field('提供者','author',item?item.author:'',{},meta);field('许可说明','license',item?item.license:'',{},meta);field('排序','position',item?item.position:10,{type:'number'},meta);field('公开显示','visible',item?item.visible:true,{type:'checkbox',hint:item&&item.builtin?'内置加载项须保留公开。':''},meta);
   var guides=item?item.guides:[{title:'开始使用',summary:'简要说明操作方式。',steps:['下载资源并查看附带说明。'],note:''}];
   guideEditor=createCabinGuideEditor(doc,fields,guides,T,'admin-edit-guide',function(g,box){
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
   ['feedback',T.nav_feedback],['admin',T.admin_page]].forEach(function(page){option(page[0],page[1])});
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
    render();notify('网址导航已保存');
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
    field('网址','url',entry?.url||'',{type:'url',required:true,maxLength:2000});
    field('说明','description',entry?.description||'',{maxLength:160});
    field('所属分组','group',String(groupIndex),{options:data.groups.map(function(group,index){
     return [String(index),group.name];
    })});
   },function(values){
    var target=Number(values.group), details={name:values.name,description:values.description,url:values.url};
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
 async function welcomePage(container){
  var endpoint='/api/admin/welcome-downloads/',
      groups=[['addins','WPS 加载项'],['skills','Skill 文件'],['tools','效率工具']],
      results=await Promise.all([api.request(endpoint),api.request('/api/admin/resources/')]),
      resources=results[1].items,card=n('section','admin-card'),head=n('div','admin-toolbar'),list=n('div','admin-resource-list');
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
    field('关联资源','resource_slug',item?item.resource_slug:'',{options:sources,hint:'关联后，留空的名称、简介和下载地址会沿用该资源。'});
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
    if(item.resource_slug&&!source)info.appendChild(note('关联资源已删除，可重新选择。'));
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
      pager=n('div','submission-pages'),counter=n('span'),page=1,sequence=0;
  filter.setAttribute('aria-label',T.admin_review_filter);
  Object.keys(statuses).forEach(function(key){filter.add(new Option(statuses[key],key))});
  filter.value=Object.hasOwn(statuses,initialStatus)?initialStatus:'pending';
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
   data.items.forEach(function(item){
    var row=n('article','submission-row'),heading=n('div','submission-heading'),
        actions=n('div','admin-row-actions'),file=a(T.admin_review_file,item.review_download,'button');
    file.target='_blank';file.rel='noopener noreferrer';
    heading.append(n('h3','',item.title),n('span','submission-badge '+item.status,item.status_label));
    row.append(heading,n('p','admin-hint',item.uploader+' · '+item.category+' · '+date(item.created_at)),
     n('p','submission-note',item.description),n('p','admin-hint',item.filename+' · '+cabinFileSize(item.size)+(item.version?' · '+item.version:'')));
    actions.appendChild(file);
    if(item.status==='pending'){
     actions.append(b(T.admin_approve,'auth-button',function(){decide(item,'approved')}),
                    b(T.admin_reject,'admin-link-button danger',function(){decide(item,'rejected')}));
    }else{
     if(item.review_note)row.append(n('p','submission-note','审核说明：'+item.review_note));
     if(item.published_slug)actions.append(a('查看公开资源 ↗','#guide/'+item.published_slug+'/overview','button'));
    }
    row.appendChild(actions);list.appendChild(row);
   });
   if(!data.items.length)list.append(note('暂无'+statuses[filter.value]+'的投稿。'));
   page=data.page;
   counter.textContent=page+' / '+data.pages;
   prev.disabled=page<=1;
   next.disabled=page>=data.pages;
   pager.hidden=data.pages===1;
  }
  async function load(number){
   var ticket=++sequence;
   try{
    var data=await api.request(endpoint+'?status='+filter.value+'&page='+number);
    if(ticket===sequence)render(data);
   }catch(error){
    if(ticket===sequence){list.replaceChildren(statusError(error.message));pager.hidden=true}
   }
  }
  var prev=b('上一页','button btn sm',function(){load(page-1)}),
      next=b('下一页','button btn sm',function(){load(page+1)});
  pager.append(prev,counter,next);pager.hidden=true;
  filter.addEventListener('change',function(){load(1)});
  toolbar.append(n('h3','',T.admin_review_title),filter);
  if(api.getUser().is_superuser||api.getUser().permissions?.includes('invoice_review'))
   toolbar.append(a('发票投稿审核 ↗','#admin/invoices/approval','button btn sm'));
  card.append(toolbar,list,pager);
  container.append(card);
  await load(1);
 }
 async function reviewSharedFiles(container){
  var endpoint='/api/admin/shared-uploads/', card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),
      list=n('div','submission-list'),filter=n('select'),revision=0;
  filter.setAttribute('aria-label','资料与演示文件审核状态');
  [['pending','待审核'],['approved','已通过'],['rejected','未通过']].forEach(function(item){
   filter.add(new Option(item[1],item[0]));
  });
  toolbar.append(n('h3','','资料与演示文件审核'),filter);
  card.append(toolbar,list);container.append(card);
  async function decide(item,status){
   if(status==='rejected'&&!win.confirm('拒绝共享文件“'+item.name+'”？'))return;
   try{
    var result=await api.request(endpoint+item.kind+'/'+item.id+'/',{method:'PATCH',data:{status:status}});
    notify(result.message);
    await load();
   }catch(error){notify(error.message)}
  }
  async function load(){
   var ticket=++revision;
   list.inert=true;
   try{
    var data=await api.request(endpoint+'?status='+filter.value);
    if(ticket!==revision)return;
    list.replaceChildren();
    data.items.forEach(function(item){
     var row=n('article','submission-row'),actions=n('div','admin-row-actions');
     var file=a('下载送审文件','/downloads/shared-review/'+item.kind+'/'+item.id,'button');
     actions.append(file);
     if(filter.value==='pending'){
      actions.append(b(T.admin_approve,'auth-button',function(){decide(item,'approved')}),
                     b(T.admin_reject,'admin-link-button danger',function(){decide(item,'rejected')}));
     }
     row.append(n('h4','',item.name),n('p','admin-hint',item.location+' · '+date(item.created_at)),actions);
     list.append(row);
    });
    if(!data.items.length)list.append(note('当前没有符合筛选条件的文件。'));
   }catch(error){if(ticket===revision)list.replaceChildren(statusError(error.message))}
   finally{if(ticket===revision)list.inert=false}
  }
  filter.addEventListener('change',load);
  await load();
 }
 function setupMailHelp(){
  var help=doc.getElementById('mail-help-dialog'),content=doc.getElementById('mail-help-content');
  content.appendChild(n('p','','授权码是供网站通过SMTP发信使用的专用凭据，不是邮箱网页登录密码。请在邮箱官网完成下面的操作，再把授权码填回本页。'));
  var params=n('section','mail-help-section');params.appendChild(n('h3','','常用个人邮箱SMTP参数'));
  var tableWrap=n('div','mail-help-table-wrap'),table=n('table','mail-help-table'),head=n('thead'),row=n('tr');['邮箱','SMTP服务器','端口','连接加密方式'].forEach(function(t){row.appendChild(n('th','',t))});head.appendChild(row);table.appendChild(head);var body=n('tbody');[['QQ邮箱','smtp.qq.com','465','SSL/TLS'],['网易163','smtp.163.com','465','SSL/TLS'],['网易126','smtp.126.com','465','SSL/TLS']].forEach(function(values){var tr=n('tr');values.forEach(function(value,i){var td=n('td');td.appendChild(n(i===1?'code':'span','',value));tr.appendChild(td)});body.appendChild(tr)});table.appendChild(body);tableWrap.appendChild(table);params.append(tableWrap,n('p','admin-hint','上表端口与加密方式配套使用：465选择SSL/TLS。SMTP登录账号填完整邮箱地址，邮箱授权码填客户端授权码；QQ邮箱还可按官网说明使用587与STARTTLS。'));content.appendChild(params);
  var providers=[{title:'QQ邮箱',steps:['登录QQ邮箱网页版，打开“设置”，查找账户或账号与安全中的客户端服务。','找到包含SMTP的服务入口，开启POP3/SMTP或IMAP/SMTP服务。','按照邮箱页面提示完成身份验证，生成授权码并妥善保存。','回到本页填写完整邮箱地址、SMTP服务器和授权码，参数以邮箱官网说明为准。'],url:'https://hiflow.tencent.com/document/applications/qq-mail/',label:'腾讯官方说明'},{title:'网易163 / 126邮箱',steps:['登录对应的网页版邮箱，在“设置”中进入“POP3/SMTP/IMAP”。','开启包含SMTP的客户端服务，或选择“新增授权密码”。','按提示验证身份后获取授权码；授权码可能只展示一次，请及时保存。','将授权码填到本页，服务器地址使用对应邮箱官方提供的SMTP地址。'],url:'https://help.mail.126.com/faqDetail.do?code=d7a5dc8471cd0c0e8b4b8f4f8e49998b374173cfe9171305fa1ce630d7f67ac286624f309a1a7089',label:'网易官方说明'}];
  providers.forEach(function(provider){var section=n('section','mail-help-section'),list=n('ol');section.appendChild(n('h3','',provider.title));provider.steps.forEach(function(step){list.appendChild(n('li','',step))});var link=a(provider.label+' ↗',provider.url);link.target='_blank';link.rel='noopener noreferrer';section.append(list,link);content.appendChild(section)});
  var final=n('section','mail-help-section');final.append(n('h3','','填写与保存'),n('p','admin-hint','SMTP登录账号通常是完整邮箱地址；SSL/TLS与STARTTLS须选择服务商支持的方式。其他邮箱请在官网查找SMTP、客户端授权码或应用专用密码说明。'),n('p','admin-hint','不同版本的邮箱界面名称可能有所变化，以官网当前页面为准。授权码遗失或失效时可重新生成；网页不回显已保存的授权码，留空保存会保留原值。'),n('p','admin-hint','启用注册邮箱验证后，验证码使用这里保存的邮箱发送。保存设置本身不会发送邮件。'));content.appendChild(final);
  ['mail-help-close','mail-help-done'].forEach(function(id){doc.getElementById(id).addEventListener('click',function(){help.close()})});
  help.addEventListener('click',function(e){if(e.target!==help)return;var r=help.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)help.close()});
 }
 setupMailHelp();
 async function musicSettingsPage(container){
  var endpoint='/api/admin/music/',card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),
      list=n('div','admin-music-list');
  toolbar.append(n('h3','',T.audio_title),b(T.audio_track_add,'auth-button',function(){editTrack()}));
  card.append(toolbar,list);
  container.append(card);
  var result=await api.request(endpoint);
  function trackPath(track){return endpoint+track.id+'/'}
  function editTrack(track){
   editor(track?T.audio_track_edit:T.audio_track_add,function(){
    field(T.audio_track_name,'name',track?.name||'',{required:true,maxLength:80});
    field(T.audio_track_description,'description',track?.description||'',{maxLength:160});
    field(T.audio_track_position,'position',track?.position??Math.min((result.items.at(-1)?.position||0)+10,10000),{
     type:'number',required:true,hint:T.audio_track_position_hint});
    field(T.audio_track_enable,'enabled',track?.enabled??true,{type:'checkbox'});
    var file=field(track?T.audio_track_replace:T.audio_track_upload,'file','',{type:'file',required:!track,
     hint:track?T.audio_track_replace_hint:T.audio_track_upload_hint});
    file.accept='.mp3,audio/mpeg';
   },async function(data){
    var payload=new win.FormData();
    ['name','description','position','enabled'].forEach(function(key){payload.append(key,data[key])});
    if(data.file)payload.append('file',data.file);
    var task=data.file?transfers.start(T.audio_title,[data.file]):null;
    try{
     await api.request(track?trackPath(track):endpoint,{method:'POST',form:payload,progress:task?.file(data.file,0)});
     task?.finish(T.audio_track_saved);
    }catch(error){task?.finish(error.message,true);throw error}
    reload();
   });
  }
  async function removeTrack(track){
   if(!win.confirm(T.audio_track_delete_confirm.replace('{name}',()=>track.name)))return;
   try{await api.request(trackPath(track),{method:'DELETE'});reload()}
   catch(error){notify(error.message)}
  }
  result.items.forEach(function(track){
   var row=n('div','admin-category-row'),info=n('div'),actions=n('div','admin-row-actions');
   const order=T.audio_track_order.replace('{position}',track.position);
   info.append(n('strong','',track.name),n('small','',[track.description,track.filename||T.audio_track_builtin,order].filter(Boolean).join(' · ')));
   actions.append(pill(track.enabled?T.audio_track_enabled:T.audio_track_disabled,track.enabled),
    b(T.audio_track_edit_action,'auth-button',function(){editTrack(track)}));
   if(!track.builtin&&has("music_delete"))actions.append(b(T.audio_track_delete_action,'auth-button danger',function(){removeTrack(track)}));
   row.append(info,actions);list.append(row);
  });
 }
 async function settingsPage(container){
  var tabs=n('div','ac-switch'),layout=n('div','ac-settings'),summary=n('aside','admin-card ac-summary'),
      parts={},buttons={},saved={},data={},db='',keys=['site','login','mail','formats'].filter(has);
  var labels={overview:'总览',site:'网站资料',login:'注册与登录',mail:'发信邮箱',formats:'投稿格式'};
  if(has('site')||has('login')){
   var res=await api.request('/api/admin/settings/');data=res.item;db=res.database
  }
  function summarize(){
   summary.replaceChildren(n('h3','','已保存的设置'));
   var rows=[['网站名称',data.site_title],['数据库',db],['允许注册',data.registration_enabled],['邮箱验证',data.email_verification_enabled],['登录有效期',data.session_hours?data.session_hours+' 小时':''],['发信邮箱',saved.mail],['投稿格式',saved.formats]];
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
   Object.keys(buttons).forEach(k=>buttons[k].setAttribute('aria-pressed',String(k===key)));
   var overview=key==='overview';
   layout.classList.toggle('detail',!overview);summary.hidden=overview;
   for(var k of keys)parts[k].hidden=overview?!['site','login'].includes(k):k!==key;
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
  if(has('site'))group('site',[['site_title','网站名称'],['site_intro','网站简介','textarea']],'用于站点标题和 Cabin 首页介绍。');
  if(has('login'))group('login',[['registration_enabled','允许新用户注册','checkbox'],['email_verification_enabled','注册时验证邮箱','checkbox'],['session_hours','登录有效期（小时）','number']],'登录时长在下次登录后生效。首次激活始终需要邮箱验证。');
  summarize();layout.append(summary);container.append(tabs,layout);await switchTo(buttons.overview?'overview':keys[0])
 }
 async function visitsPage(container){
  var card=n('section','admin-card ac-card'),title=n('div','ac-tools'),tools=n('form','ac-tools'),
      advanced=n('div','ac-tools'),listing=n('div'),pager=n('div','ac-pages'),message=note(''),
      period=choice('日期',[['','全部日期'],['day','今天'],['week','本周'],['month','本月'],['year','今年'],['custom','自定义日期']]),
      fields={},dates=n('div','ac-inline'),query=new URLSearchParams(),revision=0,person=null,prior=1,page=1;
  function add(target,key,label,type){
   var x=n('input','ac-control');x.type=type||'search';x.placeholder=label;x.setAttribute('aria-label',label);x.maxLength=150;
   fields[key]=x;target.append(x)
  }
  function range(){dates.hidden=period.value!=='custom';fields.start.required=fields.end.required=!dates.hidden}
  tools.append(period,dates);add(dates,'start','开始日期','date');add(dates,'end','结束日期','date');range();period.onchange=range;
  add(tools,'account','账号');add(tools,'ip','IP 地址');add(tools,'browser','浏览器');
  add(advanced,'system','设备或系统');add(advanced,'browser_id','浏览器编号');add(advanced,'session_id','会话编号');
  var search=b('查询','ac-btn primary');search.type='submit';
  var more=b('高级查询','ac-btn',function(){advanced.hidden=!advanced.hidden;more.setAttribute('aria-expanded',String(!advanced.hidden))});
  advanced.hidden=true;more.setAttribute('aria-expanded','false');
  tools.append(search,more,b('重置','ac-btn',function(){tools.reset();range();person=null;query=new URLSearchParams();load(1)}),advanced);
  tools.onsubmit=function(e){
   e.preventDefault();query=new URLSearchParams();
   if(period.value)query.set('period',period.value);
   Object.keys(fields).forEach(k=>{if(fields[k].value.trim()&&(!dates.hidden||!['start','end'].includes(k)))query.set(k,fields[k].value.trim())});
   load(1)
  };
  card.append(title,tools,message,listing,pager);container.append(card);
  async function load(index){
   var request=++revision,params=new URLSearchParams(query);params.set('page',index);
   if(person){params.set('person',person.account_id||'legacy');params.set('exact',person.username)}
   try{
    var result=await api.request('/api/admin/visits/?'+params);if(request!==revision)return;
    page=result.page;listing.replaceChildren();pager.replaceChildren();
    title.replaceChildren(n('strong','',person?'个人轨迹 · '+person.username:'全站访问明细'));
    if(person)title.append(b('← 返回全站明细','ac-btn',function(){person=null;load(prior)}));
    title.append(pill('最近 15,000 条',true),note('北京时间 · 每个登录会话在固定半小时内计一次'));
    tools.hidden=!!person;
    message.textContent=person?(person.account_id?'当前筛选范围内的账号轨迹':'历史记录仅按当时的用户名匹配'):'点击账号查看个人轨迹，展开设备查看浏览器详情。';
    var body=ledger(listing,['访问时间','账号','IP 地址','设备与浏览器','浏览器编号','会话编号']);
    result.items.forEach(function(item){
     var row=n('tr'),device=n('td'),source=n('details','visit-agent'),who=n('td');
     source.append(n('summary','',item.device),n('small','',item.user_agent));device.append(source);
     if(person)who.textContent=item.username;
     else who.append(b(item.username,'ac-link',function(){prior=page;person=item;load(1)}));
     row.append(n('td','num',siteDate(item.entered_at)),who,n('td','num',item.ip||'—'),device,n('td','ac-id',item.browser),n('td','ac-id',item.session));
     body.append(row)
    });
    if(!result.total)listing.append(note('没有符合条件的访问记录。'));
    pages(pager,result,load)
   }catch(e){if(request===revision){message.textContent=e.message;person=null;tools.hidden=false;listing.replaceChildren();pager.replaceChildren()}}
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
 function chooseAttachment(item,category,currentVersion){
  const endpoint='/api/admin/release-downloads/'+item.id+'/';
  editor('更新附件 · '+item.name,function(){
   field('本地文件','file','',{type:'file',hint:'留空会保留当前附件。'});
   field('文件版本','version',currentVersion==='待补充'?'':currentVersion||'',{required:true,maxLength:40,
    hint:'填写三段版本号，例如 1.0.1。'});
   if(item.builtin)field('更新说明','release_notes','',{type:'textarea',rows:5,maxLength:4000,required:true,
    hint:'保存后同步到该插件的版本历程。'});
  },async function(data){
   const version=data.version.trim(), release_notes=data.release_notes||'';
   if(!data.file){
    await api.request(endpoint,{method:'PATCH',data:{version,release_notes}});
   }else{
    const payload=new win.FormData();
    payload.append('file',data.file);
    payload.append('version',version);
    payload.append('release_notes',release_notes);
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
 function libraryTable(target,sortable){
  var wrap=n('div','learning-listing'),table=n('table','learning-table admin-library-table'),
      head=n('thead'),header=n('tr'),body=n('tbody');
  [['index','索引号'],['name','名称'],['modified','修改时间'],['type','文件类型'],['size','文件大小'],
   ['owner','上传人'],['','可见度'],['','操作']].forEach(function(column){
   var th=n('th',column[0]?'learning-col-'+column[0]:'');th.scope='col';
   if(sortable&&column[0])th.append(b(column[1],'learning-sort',function(){sortable(column[0],th)}));
   else th.textContent=column[1];
   header.append(th);
  });
  head.append(header);table.append(head,body);wrap.append(table);target.append(wrap);
  return body;
 }
 function putLibraryRow(body,item,title,actions,visibility){
  var row=n('tr');
  row.append(n('td','num learning-col-index',item.index_number||'—'));
  var name=n('td','admin-library-name');name.append(title);
  row.append(name,n('td','',date(item.updated_at)),n('td','',item.file_type||'—'),
   n('td','num',item.size==null&&item.resource?'未记录':cabinFolderSizeLabel(item)),n('td','',item.owner||'未记录'),visibility);
  var controls=n('td');controls.append(actions);row.append(controls);body.append(row);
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
  chooser.setAttribute('role','group');chooser.setAttribute('aria-label','资源分组');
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
   ['规则名称','命名格式与示例','接收文件类型','已应用文件夹','操作'].forEach(function(label){var th=n('th','',label);th.scope='col';tr.append(th)});
   thead.append(tr);table.append(thead,tbody);wrap.append(table);listWrap.append(wrap);
   folderRules.forEach(function(rule){
    var row=n('tr');
    var nameTd=n('td'),nameMeta=n('div','admin-rule-table-meta');
    nameMeta.append(n('strong','',rule.name));
    if(rule.description)nameMeta.append(n('small','',rule.description));
    nameTd.append(nameMeta);
    var fmtTd=n('td'),fmtMeta=n('div','admin-rule-table-meta');
    fmtMeta.append(n('span','',rule.format_summary),n('small','','连接符「'+rule.separator+'」 · 示例：'+rule.example));
    fmtTd.append(fmtMeta);
    var typesText=rule.allowed_extensions&&rule.allowed_extensions.length
     ?rule.allowed_extensions.map(function(e){return e.toUpperCase()}).join('、'):'不限类型';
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
    row.append(nameTd,fmtTd,n('td','',typesText),n('td','num',(rule.folder_count||0)+' 个'),opsTd);
    tbody.append(row);
   });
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
   var body=libraryTable(list);
   section.items.forEach(function(item){
    var file=metadata['resource:'+item.id],filename=file?.filename||item.filename||'';
    resourceRow(body,item,category,Object.assign({},item,{file_type:filename.split('.').length>1?filename.split('.').pop().toUpperCase():'',filename:filename}));
   });
  }
  function resourceRow(body,item,category,rowData,refresh){
   var title=n('div'), nameLine=n('span','file-name-line'), badges=cabinPolicyBadges(doc,item),
       actions=n('div','admin-row-actions'), file=metadata['resource:'+item.id],
       attachment=attachments.get(item.id),version=file?.version||item.version,
       visibility=n('td','',item.visible?libraryVisibility(item):'草稿');
   nameLine.append(n('strong','',item.name),badges);title.append(nameLine);
   function updatePolicy(saved){
    Object.assign(item,{audience:saved.audience,download_status:saved.download_status,visibility_status:saved.visibility_status});
    if(item.visible)visibility.textContent=libraryVisibility(item);
    cabinPolicyBadges(doc,item,badges);
   }
   var group=category.groups?.find(function(entry){return entry.id===rowData.group}),
       extra=[rowData.filename,version&&version!=='待补充'?'v'+version:'',group?.name].filter(Boolean);
   if(extra.length)title.append(n('small','admin-hint',extra.join(' · ')));
   const downloads=[
    ['下载设置','管理下载地址、文件名和版本号',()=>editDownloads(item,category.id)]
   ];
   if(attachment){
    downloads.push(['上传更新',item.builtin?'替换安装包或更新版本号和版本说明':'替换附件或更新文件版本',()=>chooseAttachment(item,category.id,version)]);
   }
   const content=[
    ['编辑内容','修改资源信息和使用说明',()=>resourceEditor(item,categories,category.id)],
    ['下载密码','管理此资源的下载密码',source=>editPolicy(source,'resource',item.id,item.name,false,updatePolicy)],
    ['可见度设置','选择可以查看此资源的用户',source=>editPolicy(source,'resource',item.id,item.name,true,updatePolicy)]
   ];
   actions.append(actionGroup('更新与下载',item.name,downloads),actionGroup('内容与权限',item.name,content));
   if(category.groups?.length)content.push(['设置分组','调整资源所属分组',function(){
    editor('设置分组 · '+item.name,function(){
     var options=[['','未分组']].concat(category.groups.map(function(entry){return [String(entry.id),entry.name]}));
     field('所属分组','group',rowData.group?String(rowData.group):'',{options:options});
    },async function(data){
     await api.request('/api/admin/resources/'+item.id+'/group/',{method:'PATCH',data:{group:data.group?Number(data.group):null}});
     await refresh();
    });
   }]);
   actions.append(b('移入回收站','admin-link-button danger',async function(){
    if(!win.confirm('将资源“'+item.name+'”移入回收站？'))return;
    try{
     await api.request('/api/admin/resources/'+item.id+'/',{method:'DELETE'});
     resourceIndex.delete(item.id);
     if(refresh)refresh();else reloadCategory(category.id);
    }catch(error){notify(error.message)}
   }));
   putLibraryRow(body,Object.assign({},rowData,{resource:item.id,size:rowData.size??item.size,owner:item.owner||rowData.owner}),title,actions,visibility);
  }
  function mountLibrary(category,list,controls,sectionTicket){
   var isLearning=category.id==='learning', endpoint=isLearning?'/api/learning/':'/api/catalog/'+category.id+'/',
       toolbar=n('div','admin-library-toolbar'),path=n('nav','breadcrumb admin-library-path'),
       ruleBanner=n('div','learning-rule-banner'),activeRule=null,
       search=n('input'),status=n('p','admin-hint admin-library-status'),pager=n('div','submission-pages'),
       previous=b('上一页','button btn sm',function(){load(page-1)}),next=b('下一页','button btn sm',function(){load(page+1)}),
       count=n('span','num'), folder='', page=1,sort='name',direction='asc',request=0,lastTimer=0;
   ruleBanner.hidden=true;
   search.type='search';search.placeholder='搜索当前文件夹';search.setAttribute('aria-label',search.placeholder);
   search.addEventListener('input',function(){win.clearTimeout(lastTimer);lastTimer=win.setTimeout(function(){load(1)},180)});
   toolbar.append(path,search);
   var groupPanel=n('details'), groupControls=n('div','admin-row-actions'),
       groupEndpoint='/api/admin/categories/'+category.id+'/groups/';
   groupPanel.append(n('summary','','资源分组'),groupControls);
   groupPanel.hidden=true;
   toolbar.append(groupPanel);
   function renderResourceGroups(groups){
    groupPanel.hidden=!groups;
    if(!groups)return;
    category.groups=groups;
    function editGroup(group){
     editor(group?'修改分组':'新增分组',function(){
      field('分组名称','name',group?group.name:'',{required:true,maxLength:60});
      field('排序（数字小的在前）','position',group?group.position:10,{type:'number'});
     },async function(data){
      await api.request(groupEndpoint+(group?group.id+'/':''),{method:group?'PATCH':'POST',data:data});
      await load(page);
     });
    }
    groupControls.replaceChildren(b('新增分组','button',function(){editGroup(null)}));
    groups.forEach(function(group){
     groupControls.append(b('编辑 '+group.name,'button btn sm',function(){editGroup(group)}),
      b('删除 '+group.name,'admin-link-button danger',async function(){
       if(!win.confirm('删除分组「'+group.name+'」？原有资源会归入未分组。'))return;
       try{await api.request(groupEndpoint+group.id+'/',{method:'DELETE'});await load(page)}
       catch(error){notify(error.message)}
      }));
    });
   }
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
   var body=libraryTable(list,function(key,th){
    direction=key===sort&&direction==='asc'?'desc':'asc';sort=key;
    th.parentElement.querySelectorAll('[aria-sort]').forEach(function(cell){cell.removeAttribute('aria-sort')});
    th.setAttribute('aria-sort',direction==='asc'?'ascending':'descending');load(1);
   });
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
     page=result.page;body.replaceChildren();
     activeRule=result.active_rule||null;
     cabinRuleHelpers.renderBanner(doc,ruleBanner,activeRule);
     renderResourceGroups(result.resource_groups);
     path.replaceChildren(b('根目录','button btn sm',function(){go('')}));
     result.trail.forEach(function(item){path.append(n('span','','/'),b(item.name,'button btn sm',function(){go(item.id)}))});
     if(uploadLink)uploadLink.href='#learning'+(folder?'/'+folder:'');
     result.items.forEach(function(item){
      if(item.resource){var resource=resourceIndex.get(item.resource);if(resource)resourceRow(body,resource,category,item,function(){load(page)});return}
      var actions=n('div','admin-row-actions'), visibility=n('td','',libraryVisibility(item)),
          title=n('span','file-name-line'),badges=cabinPolicyBadges(doc,item),
          name=item.kind==='folder'?b('打开 '+item.name,'button btn sm',function(){go(item.id)}):n('strong','',item.name);
      title.append(name,badges);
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
      var itemChoices=[['编辑内容','修改名称和索引号',editEntry]];
      if(item.kind==='folder'){
       itemChoices.push(['文件夹规则','套用规则模板、继承上级或禁用规则',source=>editFolderRuleAssignment(source,item,()=>load(page))]);
      }
      itemChoices.push(
       ['下载密码','设置下载密码或继承上级设置',source=>editPolicy(source,'learning',item.id,item.name,false,updatePolicy)],
       ['可见度设置','选择可以查看此项目的用户',source=>editPolicy(source,'learning',item.id,item.name,true,updatePolicy)]
      );
      actions.append(actionGroup('内容与权限',item.name,itemChoices));
      if(item.kind!=='folder'){
       var download=a(T.learning_download,'/downloads/learning/'+item.id,'button btn');
       download.dataset.downloadName=item.name;actions.append(download);
      }
      actions.append(b('移入回收站','admin-link-button danger',async function(){
       if(!win.confirm('将“'+item.name+'”移入回收站？'))return;
       try{await api.request(endpoint+item.id+'/',{method:'DELETE'});await load(page)}catch(error){notify(error.message)}
      }));
      putLibraryRow(body,item,title,actions,visibility);
     });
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

 function adminPagedTable(container,columns,request,renderRow,emptyText,onLoad){
  var wrapper=n('div','admin-table-wrap'),table=n('table','admin-table'),head=n('thead'),
      header=n('tr'),body=n('tbody'),status=n('div'),pager=n('div','submission-pages'),counter=n('span'),
      page=1,ticket=0;
  columns.forEach(function(label){var cell=n('th','',label);cell.scope='col';header.append(cell)});
  head.append(header);table.append(head,body);wrapper.append(table);
  var prev=b('上一页','button',function(){load(page-1)}),next=b('下一页','button',function(){load(page+1)});
  pager.append(prev,counter,next);pager.hidden=true;container.append(status,wrapper,pager);
  async function load(number=1){
   var version=++ticket;
   if(onLoad)onLoad();
   prev.disabled=next.disabled=true;
   try{
    var data=await request(number);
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
  var load=adminPagedTable(card,['选择','名称','类型','原位置','删除人','移入时间','到期时间','操作'],async function(page){
   var data=await api.request(endpoint+'?page='+page);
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
  },'回收站为空。',selected.reset);
  await load();
 }
 async function submissionFormatsPage(container,onSaved){
  function report(item){onSaved(['skills','tools'].map(k=>(k==='skills'?'Skill ':'工具 ')+(item[k]===null?'不限':item[k].length+' 种')).join(' · '))}
  var endpoint='/api/admin/submission-formats/', card=n('section','admin-card admin-mail-card'),
      form=n('form','admin-settings-form'), saved=n('p','admin-form-result'), controls={};
  card.append(n('h3','',T.submission_formats_title),note(T.submission_formats_hint));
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
  saved.setAttribute('role','status');saved.hidden=true;
  var submit=b(T.submission_formats_save,'auth-button');submit.type='submit';
  form.append(saved,submit);card.append(form);
  form.addEventListener('submit',async function(event){
   event.preventDefault();submit.disabled=true;saved.hidden=true;
   try{
    var value={};Object.keys(controls).forEach(function(key){
     var field=controls[key];value[key]=field.check.checked?null:field.extensions.value.split(/[\s,，、;；]+/).filter(Boolean);
    });
    var result=await api.request(endpoint,{method:'PATCH',data:value});
    Object.keys(controls).forEach(function(key){
     if(result.item[key])controls[key].extensions.value=result.item[key].map(function(ext){return '.'+ext}).join(', ');
    });
    report(result.item);saved.textContent=T.submission_formats_saved;saved.classList.add('success');
   }catch(error){saved.textContent=error.message;saved.classList.remove('success')}
   finally{saved.hidden=false;submit.disabled=false}
  });
 }
 async function mailSettingsPage(container,onSaved){
  var card=n('section','admin-card admin-mail-card'),heading=n('div','admin-section-title');heading.append(n('h3','','发送验证码邮箱设置'),b('设置教程','admin-help-link',function(){doc.getElementById('mail-help-dialog').showModal()}));card.append(heading,n('p','admin-mail-description','注册验证码通过这里保存的邮箱发送。保存设置本身不会发送邮件。'));container.appendChild(card);
  var result;try{result=await api.request('/api/admin/mail-settings/')}catch(error){card.appendChild(statusError(error.message));return}
  var data=result.item,f=n('form','admin-settings-form admin-mail-form'),local={},secretHint,clearBox;
  function input(label,key,value,options,parent){options=options||{};var wrap=n('div','admin-field'),title=n('label','',label),control=n(options.options?'select':'input');control.id='mail-'+key;title.htmlFor=control.id;if(options.options)options.options.forEach(function(o){var item=n('option','',o[1]);item.value=o[0];control.appendChild(item)});else control.type=options.type||'text';if(control.type==='checkbox')control.checked=!!value;else control.value=value;control.required=!!options.required;if(options.max)control.maxLength=options.max;if(options.placeholder)control.placeholder=options.placeholder;if(options.type==='password')control.autocomplete='new-password';if(options.type==='number'){control.min='1';control.max='65535'}local[key]=control;wrap.append(title,control);if(options.hint)wrap.appendChild(note(options.hint));(parent||f).appendChild(wrap);return wrap}
  input('发信邮箱地址','from_email',data.from_email,{type:'email',required:true,max:254,placeholder:'例如 yourname@qq.com'});input('发件人名称','from_name',data.from_name,{max:100});input('SMTP服务器','smtp_host',data.smtp_host,{required:true,max:253,placeholder:'例如 smtp.qq.com'});
  var pair=n('div','admin-editor-grid');f.appendChild(pair);input('SMTP端口','smtp_port',data.smtp_port,{type:'number',required:true},pair);input('连接加密方式','smtp_security',data.smtp_security,{options:[['ssl','SSL/TLS'],['starttls','STARTTLS']]},pair);
  input('SMTP登录账号','smtp_username',data.smtp_username,{max:254,hint:'通常与发信邮箱地址相同；留空时使用上方邮箱地址。'});
  var secret=input('邮箱授权码','auth_code','',{type:'password',max:2048,placeholder:data.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'});secretHint=note('');secret.appendChild(secretHint);clearBox=input('清除已保存的授权码','clear_auth_code',false,{type:'checkbox'});clearBox.hidden=!data.has_auth_code;
  var state=n('p','admin-hint'),message=n('p','admin-form-result');message.hidden=true;message.setAttribute('role','status');var save=b('保存发信设置','auth-button');save.type='submit';f.append(state,message,save);card.appendChild(f);
  function sync(profile){onSaved(profile.configured?profile.smtp_username||"已配置":"未配置");secretHint.textContent=profile.has_auth_code?'授权码已加密保存，不回显；留空保存会保留原值。':'尚未保存授权码，可先保存其他发信参数。';state.textContent=profile.configured?'发信参数已保存，获取注册验证码时会使用这些设置。':'请完善发信参数和授权码，注册验证码才能发送。';clearBox.hidden=!profile.has_auth_code;local.auth_code.placeholder=profile.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'}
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
  brand.append(n('strong','',D.site.title+' 管理'),n('small','','内容与账号工作台'));
  rail.appendChild(brand);
  var required={users:['users'],content:['navigation'],resources:['resources','music','rules'],welcome:['welcome'],uploads:['review'],invoices:['invoice_ocr','invoice_verify','invoice_review','invoice_stats','invoice_cost','invoice_original'],visits:['visits'],recycle:['recycle'],settings:['site','login','mail','formats']};
  tabs.forEach(function(tab){
   if(!required[tab[0]].some(has)&&!(tab[0]==='invoices'&&has('rules')&&has('review')))return;
   var link=a(tab[2]+' '+tab[1],'#admin/'+tab[0],'admin-tab');
   tabLinks.set(tab[0],link);
   rail.appendChild(link);
  });
  rail.appendChild(a('← 返回网站','#welcome','admin-back'));
  panel=n('div','admin-main');
  workspace.append(rail,panel);
  root.appendChild(workspace);
  if(has('operations'))closeOperations=mountOperations();
 }
 async function show(tab,subview){
  if(!api.getUser()?.is_admin)return;
  if(!panel)mountWorkspace();
  if(!tabLinks.has(tab))tab=tabLinks.keys().next().value;
  if(!tab){panel.replaceChildren(note('当前没有已授权的管理页面。'));return}
  var ticket=++sequence;
  tabLinks.forEach(function(link,key){
   link.classList.toggle('active',key===tab);
   if(key===tab)link.setAttribute('aria-current','page');else link.removeAttribute('aria-current');
  });
  var header=n('div','admin-heading'),title=n('div'),headingActions=n('div','admin-heading-actions');
  title.append(n('div','eyebrow','ADMIN / '+tab.toUpperCase()),n('h1','',tabs.find(function(t){return t[0]===tab})[1]),n('p','',({invoices:'逐票核对原件、查验结果及有效金额。',users:'按账号、角色或状态定位用户，跨页选择后统一处理。',visits:'查看全站记录或追踪单个账号的访问时间线。',settings:'各组单独保存，切换分类时保留当前草稿。'})[tab]||T.admin_intro));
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
  var loading=n('p','admin-hint','正在读取数据…');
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
   else if(tab==='uploads')await Promise.all([reviewPage(content,subview),reviewSharedFiles(content)]);
   else if(tab==='invoices')await cabinInvoiceDesk(doc,win,api).admin(content,subview);
   else if(tab==='visits')await visitsPage(content);
   else if(tab==='recycle')await recyclePage(content);
   else await settingsPage(content);
   if(ticket!==sequence)return;
   loading.replaceWith(content);
  }catch(error){
   if(ticket!==sequence)return;
   loading.replaceWith(statusError(error.message));
   if(error.status===401||error.status===403){try{var session=await api.refreshSession();api.setUser(session.user);if(!session.user||!session.user.is_admin)win.location.hash='#welcome'}catch(e){}}
  }
 }
 // The server rechecks every write. Invalidate stale editors across tabs.
 var checking=false;
 async function checkSession(){
  var old=api.getUser();
  if(checking||!old||doc.hidden||!api.refreshSession)return;
  checking=true;
  try{
   var current=(await api.request('/api/auth/session/')).user;
   if(!current||old.id!==current.id||old.is_admin!==current.is_admin||
      old.is_superuser!==current.is_superuser||JSON.stringify(old.permissions)!==JSON.stringify(current.permissions)){
    leaveRoute();win.location.reload()
   }
  }catch(e){}finally{checking=false}
 }
 if(win.setInterval&&api.refreshSession){
  win.setInterval(checkSession,4000);doc.addEventListener('visibilitychange',checkSession)
 }
 return {show:show,leaveRoute:leaveRoute};
}
