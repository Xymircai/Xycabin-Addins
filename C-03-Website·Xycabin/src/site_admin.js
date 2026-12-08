function createCabinAdmin(D,doc,win,api,notify,motion,icon){
 "use strict";
 var T=D.text;
 var root=doc.getElementById("admin-content"),dialog=doc.getElementById("admin-editor"),form=doc.getElementById("admin-editor-form"),fields=doc.getElementById("admin-editor-fields"),controls={},submitAction=null,sequence=0;
 var tabs=[['users',T.admin_users,'◎'],['content',T.admin_content,'▤'],['resources',T.admin_resources,'⇩'],['welcome',T.admin_welcome,'↓'],['uploads',T.admin_uploads,'✓'],['visits',T.admin_visits,'◷'],['recycle',T.admin_recycle,'♲'],['settings',T.admin_settings,'⚙']];
 var panel=null,tabLinks=new Map();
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
 function editor(title,build,save){controls={};fields.replaceChildren();doc.getElementById('admin-editor-title').textContent=title;doc.getElementById('admin-editor-error').hidden=true;submitAction=save;build();dialog.showModal();dialog.scrollTop=0;var first=fields.querySelector('input:not([readonly]),select,textarea');if(first)first.focus({preventScroll:true})}
 function closeEditor(){if(dialog.open)dialog.close()}
 ['admin-editor-close','admin-editor-cancel'].forEach(function(id){doc.getElementById(id).addEventListener('click',closeEditor)});
 dialog.addEventListener('close',function(){if(dialog.open)return;form.reset();fields.replaceChildren();controls={};submitAction=null});
 form.addEventListener('input',function(){doc.getElementById('admin-editor-error').hidden=true});
 form.addEventListener('submit',async function(e){
  e.preventDefault();
  var save=submitAction,button=doc.getElementById('admin-editor-save');
  if(button.disabled||!save||!form.reportValidity())return;
  button.disabled=true;
  try{await save(values());if(dialog.open&&submitAction===save)closeEditor()}
  catch(error){if(dialog.open&&submitAction===save){var p=doc.getElementById('admin-editor-error');p.textContent=error.message;p.hidden=false;p.scrollIntoView({block:'nearest'})}}
  finally{button.disabled=false}
 });
 function reload(){win.location.reload()}
 function reloadCategory(identity){
  try{win.sessionStorage.setItem('auditcabin-open-admin-category',identity)}catch(error){}
  reload();
 }
 function userEditor(user,refresh){
  editor(user?'编辑用户':'新增用户',function(){
   field('用户名','username',user?user.username:'',{required:true});
   field('邮箱','email',user?user.email:'',{type:'email'});
   if(api.getUser().is_superuser){
    field('角色','role',user?user.role:'user',{options:[['user','普通用户'],['admin','管理员']]});
   }
   field('账号启用','active',user?user.active:true,{type:'checkbox'});
   field(user?'设置新密码':'初始密码','password','',{type:'password',required:!user,
    hint:user?'留空保留原密码，修改后该用户的其他登录会话失效。':'至少 8 个字符。'});
  },async function(data){
   await api.request('/api/admin/users/'+(user?user.id+'/':''),{method:user?'PATCH':'POST',data:data});
   if(user&&user.id===api.getUser().id)await api.refreshSession();
   notify('用户信息已保存');
   await refresh();
  });
 }
 async function usersPage(container){
  var endpoint='/api/admin/users/',overview=await api.request('/api/admin/overview/');
  var stats=n('div','admin-stats');
  [['可管理用户',overview.users],['有效管理员',overview.administrators],['资源条目',overview.resources]].forEach(function(item){
   var card=n('div','admin-stat');card.append(n('span','',item[0]),n('strong','num',String(item[1])));stats.append(card);
  });
  container.append(stats);
  var card=n('section','admin-card'),toolbar=n('div','admin-toolbar'),search=n('input'),filter=n('select');
  search.type='search';search.placeholder='搜索用户名或邮箱';search.setAttribute('aria-label','搜索用户');
  filter.setAttribute('aria-label','注册审核状态');
  [['','全部用户'],['pending','待审核注册'],['approved','已通过'],['rejected','未通过'],['unsent','待发送通知']].forEach(function(item){
   filter.add(new Option(item[1],item[0]));
  });
  toolbar.append(search,filter,b('新增用户','auth-button',function(){userEditor(null,load)}));
  var wrapper=n('div','admin-table-wrap'),table=n('table','admin-table'),head=n('thead'),titles=n('tr'),body=n('tbody');
  ['账号','邮箱','角色','状态','注册时间','操作'].forEach(function(title){titles.append(n('th','',title))});
  head.append(titles);table.append(head,body);wrapper.append(table);
  card.append(toolbar,wrapper,note(api.getUser().is_superuser?'可将账号设为管理员或普通用户。':'可审核注册、修改账号信息和停用账号。'));
  container.append(card);
  async function review(user,action){
   if(action==='reject'&&!win.confirm('拒绝 '+user.username+' 的注册申请？'))return;
   try{
    var result=await api.request(endpoint+user.id+'/registration/',{method:'POST',data:{action:action}});
    notify(result.message);
    await load();
   }catch(error){notify(error.message)}
  }
  function render(items){
   body.replaceChildren();
   items.forEach(function(user){
    var row=n('tr'),name=n('td'),role=n('td'),state=n('td'),actions=n('td','admin-row-actions'),
        registration=user.registration_status||'approved',pending=registration==='pending';
    name.append(n('strong','',user.username));
    if(user.id===api.getUser().id)name.append(n('small','admin-self','当前账号'));
    role.append(pill(user.is_admin?'管理员':'普通用户',user.is_admin));
    state.append(pill(pending?'待审核':registration==='rejected'?'未通过':user.active?'启用':'停用',registration==='approved'&&user.active));
    if(pending){
     actions.append(b('审核通过','auth-button',function(){review(user,'approve')}),
                    b('拒绝','admin-link-button danger',function(){review(user,'reject')}));
    }else if(registration==='approved'){
     actions.append(b('编辑','admin-link-button',function(){userEditor(user,load)}));
     if(user.registration_reviewed&&!user.approval_email_sent&&user.active){
      actions.append(b('重发通知','admin-link-button',function(){review(user,'retry-email')}));
     }
    }
    if(user.id!==api.getUser().id){
     actions.append(b('删除','admin-link-button danger',async function(){
      if(!win.confirm('确认删除账号“'+user.username+'”？此操作不可恢复。'))return;
      try{await api.request(endpoint+user.id+'/',{method:'DELETE'});notify('账号已删除');await load()}
      catch(error){notify(error.message)}
     }));
    }
    row.append(name,n('td','',user.email||'未设置'),role,state,n('td','admin-date',date(user.created_at)),actions);
    body.append(row);
   });
   if(!items.length){var cell=n('td','admin-empty','没有找到用户'),row=n('tr');cell.colSpan=6;row.append(cell);body.append(row)}
  }
  var revision=0,debounce;
  async function load(){
   var ticket=++revision,params=new URLSearchParams({q:search.value});
   if(filter.value==='unsent')params.set('notification','unsent');
   else if(filter.value)params.set('registration',filter.value);
   try{var result=await api.request(endpoint+'?'+params);if(ticket===revision)render(result.items)}
   catch(error){if(ticket===revision)notify(error.message)}
  }
  search.addEventListener('input',function(){win.clearTimeout(debounce);debounce=win.setTimeout(load,250)});
  filter.addEventListener('change',load);
  await load();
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
 function resourceGroupEditor(category,group){
  editor(group?'修改分组':'新增分组',function(){
   field('分组名称','name',group?group.name:'',{required:true,maxLength:60});
   field('排序（数字小的在前）','position',group?group.position:10,{type:'number'});
  },async function(data){
   var endpoint='/api/admin/categories/'+category.id+'/groups/';
   await api.request(endpoint+(group?group.id+'/':''),{method:group?'PATCH':'POST',data:data});
   reloadCategory(category.id);
  });
 }
 function assignResourceGroup(category,item){
  editor('设置分组 · '+item.name,function(){
   var options=[['','未分组']].concat(category.groups.map(function(group){return [String(group.id),group.name]}));
   field('所属分组','group',item.group?String(item.group):'',{options:options});
  },async function(data){
   await api.request('/api/admin/resources/'+item.id+'/group/',{method:'PATCH',data:{group:data.group?Number(data.group):null}});
   reloadCategory(category.id);
  });
 }
 function resourceEditor(item,categories,initialCategory){
  var guideEditor;
  editor(item?'修改资源与功能':'新增资源',function(){
   var basic=n('div','admin-editor-grid');fields.appendChild(basic);
   field('资源标识','id',item?item.id:'',{required:true,readonly:!!item},basic);field('所属分类','category',item?item.category:initialCategory,{options:categories.map(function(c){return[c.id,c.name]}),readonly:!!(item&&item.builtin)},basic);
   field('资源名称','name',item?item.name:'',{required:true},basic);field('版本','version',item?item.version:'1.0.0',{required:true,readonly:!!(item&&item.builtin),hint:item&&item.builtin?'加载项版本由程序配置器管理。':''},basic);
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
      status=n('p','admin-form-result'),save=b('保存导航窗格设置','auth-button');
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
  [['learning',T.nav_learning],['upload',T.nav_upload],['team',T.nav_team],
   ['feedback',T.nav_feedback],['admin',T.admin_page]].forEach(function(page){option(page[0],page[1])});
  status.setAttribute('role','status');save.type='submit';
  form.append(fields,save,status);
  card.append(n('h3','','导航窗格显示'),note('勾选要在导航窗格显示的页面和资源分类。'),form);
  container.append(card);
  form.addEventListener('submit',async function(event){
   event.preventDefault();save.disabled=true;
   var selection=[...form.querySelectorAll('input:not(:checked)')].map(function(input){return input.value});
   try{await api.request(endpoint,{method:'PATCH',data:{hidden:selection}});reload()}
   catch(error){status.textContent=error.message;save.disabled=false}
  });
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
        row=n('article','admin-resource-row'),info=n('div'),actions=n('div','admin-row-actions');
    info.append(n('h4','',name),n('p','',item.summary||(source&&(source.summary||source.tagline))||''),
                n('small','',group[1]+' · 排序 '+item.position+' · '+(item.visible?'已启用':'隐藏')));
    if(item.resource_slug&&!source)info.appendChild(note('关联资源已删除，可重新选择。'));
    actions.append(b('编辑','button',function(){edit(item)}),b('删除','admin-link-button danger',async function(){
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
 async function settingsPage(container){
  var result=await api.request('/api/admin/settings/'),data=result.item,card=n('section','admin-card'),f=n('form','admin-settings-form'),saved=n('p','admin-form-result');saved.hidden=true;var local={};
  function add(label,key,value,type){var wrap=n('div','admin-field'),l=n('label','',label),input=n(type==='textarea'?'textarea':'input');input.id='settings-'+key;l.htmlFor=input.id;if(type!=='textarea')input.type=type||'text';if(type==='checkbox')input.checked=value;else input.value=value;if(type==='number'){input.min='1';input.max='720'}if(type==='textarea')input.rows=4;local[key]=input;wrap.append(l,input);f.appendChild(wrap)}
  add('网站名称','site_title',data.site_title);add('网站简介','site_intro',data.site_intro,'textarea');add('允许新用户注册','registration_enabled',data.registration_enabled,'checkbox');add('注册时验证邮箱','email_verification_enabled',data.email_verification_enabled,'checkbox');add('登录有效期（小时）','session_hours',data.session_hours,'number');f.appendChild(note('登录有效期在下次登录时生效。注册验证码使用下方发信邮箱；邮件找回暂未开放。'));
  var info=n('div','admin-system-status');info.append(pill('数据库：'+result.database,true),pill(data.email_verification_enabled?'邮箱验证：已启用':'邮箱验证：未启用',data.email_verification_enabled));f.append(info,saved);var submit=b('保存设置','auth-button');submit.type='submit';f.appendChild(submit);f.addEventListener('submit',async function(e){e.preventDefault();submit.disabled=true;try{await api.request('/api/admin/settings/',{method:'PATCH',data:{site_title:local.site_title.value,site_intro:local.site_intro.value,registration_enabled:local.registration_enabled.checked,email_verification_enabled:local.email_verification_enabled.checked,session_hours:Number(local.session_hours.value)}});reload()}catch(error){saved.textContent=error.message;saved.hidden=false}finally{submit.disabled=false}});card.appendChild(f);container.appendChild(card);
  await Promise.all([submissionFormatsPage(container),mailSettingsPage(container)]);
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
   if(item.builtin)field('直链安装包版本','direct_download_version',item.direct_download_version||'',{hint:'填写指定安装包的四段版本号。'});
   else field('文件版本','version',item.version==='待补充'?'':item.version||'',{maxLength:40});
  },async function(data){
   await api.request('/api/admin/resources/'+item.id+'/download-settings/',{method:'PATCH',data:data});
   reloadCategory(category);
  });
 }
 function chooseAttachment(item,category){
  var picker;
  editor('更新附件 · '+item.name,function(){
   picker=field('本地文件','file','',{type:'file',required:true});
   field('文件版本','version','',{required:true,maxLength:40,
    hint:item.id==='word'||item.id==='excel'?'填写四段版本号，例如 0.9.9.9。':'填写附件的实际版本。'});
  },async function(data){
   var payload=new win.FormData();
   payload.append('file',data.file);payload.append('version',data.version.trim());
   await api.request('/api/admin/release-downloads/'+item.id+'/',{method:'POST',form:payload});
   reloadCategory(category);
  });
  picker.click();
 }
 async function resourcesPage(container){
  var data=await Promise.all([
   api.request('/api/admin/categories/'),api.request('/api/admin/resources/'),api.request('/update/manifest.json'),
   api.request('/api/admin/release-downloads/')
  ]);
  var categories=data[0].items,resources=data[1].items,metadata=data[2].files,
      attachments=new Map(data[3].items.map(function(item){return [item.id,item]})),
      tabTitles={addins:T.nav_addins,skills:T.nav_skills,tools:T.nav_tools},
      tabOrder=Object.keys(tabTitles), buttons=new Map(),lastCategory;
  try{lastCategory=win.sessionStorage.getItem('auditcabin-open-admin-category');win.sessionStorage.removeItem('auditcabin-open-admin-category')}catch(error){}
  var sections=categories.slice().sort(function(first,second){
   function rank(item){return Object.hasOwn(tabTitles,item.id)?tabOrder.indexOf(item.id):tabOrder.length}
   return rank(first)-rank(second);
  }).map(function(category){return {
   category:category,title:tabTitles[category.id]||category.name,
   items:resources.filter(function(item){return item.category===category.id})
  }});
  var head=n('div','admin-toolbar'),card=n('section','admin-card admin-resource-overview'),
      chooser=n('div','admin-resource-groups'),detail=n('section','admin-card admin-resource-detail');
  chooser.setAttribute('role','group');chooser.setAttribute('aria-label','资源分组');
  detail.id='admin-selected-group';
  head.append(n('h3','','分类与资源'),b('新增分类','auth-button',function(){categoryEditor(null)}));
  card.append(head,chooser);container.append(card,detail);
  sections.forEach(function(section){
   var category=section.category,choice=b('','admin-resource-group',function(){showGroup(section)}),
       top=n('span','admin-group-card-heading'),names=n('span','admin-group-names');
   choice.setAttribute('aria-controls',detail.id);
   top.append(icon(category.icon,'•',true),n('strong','',section.title),n('small','num',section.items.length+' 项'));
   if(section.items.length){
    section.items.slice(0,3).forEach(function(item){names.append(n('span','',item.name))});
    if(section.items.length>3)names.append(n('span','','等 '+section.items.length+' 项'));
   }else names.append(n('span','','暂无资源'));
   choice.append(top,names);buttons.set(category.id,choice);chooser.append(choice);
  });
  if(!sections.length){detail.hidden=true;chooser.append(note('暂无分类'));return}
  showGroup(sections.find(function(section){return section.category.id===lastCategory})||sections[0]);
  function showGroup(section){
   var category=section.category,head=n('div','admin-toolbar'),heading=n('div'),
       controls=n('div','admin-row-actions'),list=n('div','admin-resource-list');
   buttons.forEach(function(choice,id){choice.setAttribute('aria-pressed',String(id===category.id))});
   heading.append(n('h3','',section.title),n('small','admin-group-detail-meta',section.items.length+' 项 · '+(category.visible?'公开':'隐藏')));
   controls.append(b('修改分类','admin-link-button',function(){categoryEditor(category)}),
    b('新增资源','auth-button',function(){resourceEditor(null,categories,category.id)}));
   if(category.groups)controls.append(b('新增分组','button',function(){resourceGroupEditor(category,null)}));
   controls.append(b('删除分类','admin-link-button danger',async function(){
     if(!win.confirm('确认删除分类“'+section.title+'”？删除前须清空分类，并等待关联的回收站资源清理。'))return;
     try{await api.request('/api/admin/categories/'+category.id+'/',{method:'DELETE'});reload()}catch(error){notify(error.message)}
    }));
   head.append(heading,controls);detail.replaceChildren(head,list);
   if(!category.groups?.length){
    if(!section.items.length)list.append(note('此分类暂无资源。'));
    section.items.forEach(function(item){list.append(resourceRow(item,category))});
    return;
   }
   category.groups.concat([{id:null,name:'未分组'}]).forEach(function(group){
    var items=section.items.filter(function(item){return (item.group||null)===group.id});
    if(!group.id&&!items.length)return;
    var block=n('section','admin-resource-subgroup'),header=n('div','admin-toolbar'),
        title=n('h4','',group.name),actions=n('div','admin-row-actions');
    title.append(n('small','resource-group-count',items.length+' 项'));
    if(group.id)actions.append(b('修改分组','admin-link-button',function(){resourceGroupEditor(category,group)}),
     b('删除分组','admin-link-button danger',async function(){
      if(!win.confirm('删除分组“'+group.name+'”？组内资源将归入「未分组」。'))return;
      try{await api.request('/api/admin/categories/'+category.id+'/groups/'+group.id+'/',{method:'DELETE'});reloadCategory(category.id)}catch(error){notify(error.message)}
     }));
    header.append(title,actions);block.append(header);
    if(!items.length)block.append(note('此分组暂无资源。'));
    items.forEach(function(item){block.append(resourceRow(item,category))});
    list.append(block);
   });
  }
  function resourceRow(item,category){
   var info=n('div','admin-download-info'),row=n('article','admin-resource-row'),
       actions=n('div','admin-row-actions'),file=metadata['resource:'+item.id],
       attachment=attachments.get(item.id),version=file&&file.version||item.version;
   info.append(n('h4','',item.name),n('p','',item.summary||item.tagline),
    n('small','',[(file&&file.filename)||(attachment&&attachment.filename)||item.filename,
      version&&version!=='待补充'?'版本 '+version:'',item.guides.length+' 个功能',item.visible?'公开':'草稿'].filter(Boolean).join(' · ')));
   actions.append(b('编辑内容','button',function(){resourceEditor(item,categories,category.id)}),
    b('下载设置','button',function(){editDownloads(item,category.id)}));
   if(attachment)actions.append(b('上传更新','button',function(){chooseAttachment(item,category.id)}));
   if(category.groups?.length)actions.append(b('设置分组','button',function(){assignResourceGroup(category,item)}));
   actions.append(b('移入回收站','admin-link-button danger',async function(){
    if(!win.confirm('将资源“'+item.name+'”移入回收站？'))return;
    try{await api.request('/api/admin/resources/'+item.id+'/',{method:'DELETE'});reloadCategory(category.id)}catch(error){notify(error.message)}
   }));
   row.append(info,actions);return row;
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
 async function visitsPage(container){
  var card=n('section','admin-card'),filter=cabinVisitFilter(doc,T,'all',function(){load()},true);
  var details=note('按访问时间从新到旧排列。同一登录会话每 30 分钟区间最多记录一次。设备信息来自浏览器报告。时间为 UTC+8。');
  card.append(details,filter.element);container.append(card);
  var load=adminPagedTable(card,['访问时间','账号','IP 地址','设备与浏览器','浏览器编号','会话编号'],function(page){
   var query=filter.query();query.set('page',page);
   return api.request('/api/admin/visits/?'+query);
  },function(item){
   var row=n('tr'),device=n('td');
   if(item.user_agent){
    var source=n('details','visit-agent'),summary=n('summary','',item.device);
    source.append(summary,n('small','',item.user_agent));device.append(source);
   }else device.textContent=item.device;
   row.append(n('td','admin-date',siteDate(item.entered_at)),n('td','',item.username),
              n('td','num',item.ip||'—'),device,n('td','num',item.browser),n('td','num',item.session));
   return row;
  },'没有符合条件的访问记录。');
  await load();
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
   var learning=item.type==='file'||item.type==='folder',location=learning&&item.category!=='启学指南'?'启学指南 / '+item.category:item.category,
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
 async function submissionFormatsPage(container){
  var endpoint='/api/admin/submission-formats/', card=n('section','admin-card admin-mail-card'),
      form=n('form','admin-settings-form'), saved=n('p','admin-form-result'), controls={};
  card.append(n('h3','',T.submission_formats_title),note(T.submission_formats_hint));
  container.append(card);
  try{
   var response=await api.request(endpoint);
  }catch(error){card.append(statusError(error.message));return}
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
    saved.textContent=T.submission_formats_saved;saved.classList.add('success');
   }catch(error){saved.textContent=error.message;saved.classList.remove('success')}
   finally{saved.hidden=false;submit.disabled=false}
  });
 }
 async function mailSettingsPage(container){
  var card=n('section','admin-card admin-mail-card'),heading=n('div','admin-section-title');heading.append(n('h3','','发送验证码邮箱设置'),b('设置教程','admin-help-link',function(){doc.getElementById('mail-help-dialog').showModal()}));card.append(heading,n('p','admin-mail-description','注册验证码通过这里保存的邮箱发送。保存设置本身不会发送邮件。'));container.appendChild(card);
  var result;try{result=await api.request('/api/admin/mail-settings/')}catch(error){card.appendChild(statusError(error.message));return}
  var data=result.item,f=n('form','admin-settings-form admin-mail-form'),local={},secretHint,clearBox;
  function input(label,key,value,options,parent){options=options||{};var wrap=n('div','admin-field'),title=n('label','',label),control=n(options.options?'select':'input');control.id='mail-'+key;title.htmlFor=control.id;if(options.options)options.options.forEach(function(o){var item=n('option','',o[1]);item.value=o[0];control.appendChild(item)});else control.type=options.type||'text';if(control.type==='checkbox')control.checked=!!value;else control.value=value;control.required=!!options.required;if(options.max)control.maxLength=options.max;if(options.placeholder)control.placeholder=options.placeholder;if(options.type==='password')control.autocomplete='new-password';if(options.type==='number'){control.min='1';control.max='65535'}local[key]=control;wrap.append(title,control);if(options.hint)wrap.appendChild(note(options.hint));(parent||f).appendChild(wrap);return wrap}
  input('发信邮箱地址','from_email',data.from_email,{type:'email',required:true,max:254,placeholder:'例如 yourname@qq.com'});input('发件人名称','from_name',data.from_name,{max:100});input('SMTP服务器','smtp_host',data.smtp_host,{required:true,max:253,placeholder:'例如 smtp.qq.com'});
  var pair=n('div','admin-editor-grid');f.appendChild(pair);input('SMTP端口','smtp_port',data.smtp_port,{type:'number',required:true},pair);input('连接加密方式','smtp_security',data.smtp_security,{options:[['ssl','SSL/TLS'],['starttls','STARTTLS']]},pair);
  input('SMTP登录账号','smtp_username',data.smtp_username,{max:254,hint:'通常与发信邮箱地址相同；留空时使用上方邮箱地址。'});
  var secret=input('邮箱授权码','auth_code','',{type:'password',max:2048,placeholder:data.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'});secretHint=note('');secret.appendChild(secretHint);clearBox=input('清除已保存的授权码','clear_auth_code',false,{type:'checkbox'});clearBox.hidden=!data.has_auth_code;
  var state=n('p','admin-hint'),message=n('p','admin-form-result');message.hidden=true;message.setAttribute('role','status');var save=b('保存发信设置','auth-button');save.type='submit';f.append(state,message,save);card.appendChild(f);
  function sync(profile){secretHint.textContent=profile.has_auth_code?'授权码已加密保存，不回显；留空保存会保留原值。':'尚未保存授权码，可先保存其他发信参数。';state.textContent=profile.configured?'发信参数已保存，获取注册验证码时会使用这些设置。':'请完善发信参数和授权码，注册验证码才能发送。';clearBox.hidden=!profile.has_auth_code;local.auth_code.placeholder=profile.has_auth_code?'已保存；留空保留原授权码':'填写邮箱提供的SMTP授权码'}
  sync(data);f.addEventListener('input',function(){message.hidden=true});f.addEventListener('submit',async function(e){e.preventDefault();if(!f.reportValidity())return;save.disabled=true;message.hidden=true;try{var payload={};Object.keys(local).forEach(function(key){payload[key]=local[key].type==='checkbox'?local[key].checked:local[key].type==='number'?Number(local[key].value):local[key].value});var saved=await api.request('/api/admin/mail-settings/',{method:'PATCH',data:payload});local.auth_code.value='';local.clear_auth_code.checked=false;local.smtp_username.value=saved.item.smtp_username;sync(saved.item);message.textContent='发信设置已保存。';message.classList.add('success');message.hidden=false}catch(error){message.classList.remove('success');message.textContent=error.message;message.hidden=false}finally{save.disabled=false}});
 }
 function mountWorkspace(){
  var workspace=n('div','admin-workspace'),rail=n('nav','admin-rail'),brand=n('div','admin-brand');
  rail.setAttribute('aria-label','管理导航');
  brand.append(n('strong','',D.site.title+' 管理'),n('small','','内容与账号工作台'));
  rail.appendChild(brand);
  tabs.forEach(function(tab){
   var link=a(tab[2]+' '+tab[1],'#admin/'+tab[0],'admin-tab');
   tabLinks.set(tab[0],link);
   rail.appendChild(link);
  });
  rail.appendChild(a('← 返回网站','#welcome','admin-back'));
  panel=n('div','admin-main');
  workspace.append(rail,panel);
  root.appendChild(workspace);
 }
 async function show(tab,subview){
  if(!panel)mountWorkspace();
  if(!tabLinks.has(tab))tab='users';
  var ticket=++sequence;
  tabLinks.forEach(function(link,key){
   link.classList.toggle('active',key===tab);
   if(key===tab)link.setAttribute('aria-current','page');else link.removeAttribute('aria-current');
  });
  var header=n('div','admin-heading'),title=n('div'),headingActions=n('div','admin-heading-actions');
  title.append(n('div','eyebrow','ADMIN / '+tab.toUpperCase()),n('h1','',tabs.find(function(t){return t[0]===tab})[1]),n('p','',T.admin_intro));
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
   else if(tab==='resources')await resourcesPage(content);
   else if(tab==='welcome')await welcomePage(content);
   else if(tab==='uploads')await Promise.all([reviewPage(content,subview),reviewSharedFiles(content)]);
   else if(tab==='visits')await visitsPage(content);
   else if(tab==='recycle')await recyclePage(content);
   else await settingsPage(content);
   if(ticket!==sequence)return;
   loading.replaceWith(content);if(motion)motion.enter(content);
  }catch(error){
   if(ticket!==sequence)return;
   loading.replaceWith(statusError(error.message));
   if(error.status===401||error.status===403){try{var session=await api.refreshSession();api.setUser(session.user);if(!session.user||!session.user.is_admin)win.location.hash='#welcome'}catch(e){}}
  }
 }
 return {show:show};
}
