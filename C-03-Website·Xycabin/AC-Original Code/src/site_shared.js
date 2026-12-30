// One set of document listeners. Rows may be replaced as a page, folder or filter changes.
function cabinRowMenu(doc,win){
 if(doc.cabinRowMenu)return doc.cabinRowMenu;
 const handlers=new WeakMap(),editable='input,textarea,select,[contenteditable]:not([contenteditable="false"])';
 let menu=null,trigger=null,anchorRect=null;
 const visible=row=>row&&row.isConnected&&!row.closest('[hidden],[inert]')&&row.offsetHeight>0;
 function activate(row){
  const old=doc.querySelector('[data-active-row]');
  if(old&&old!==row)old.removeAttribute('data-active-row');
  row.setAttribute('data-active-row','');
 }
 function close(restore=false){
  if(!menu)return;
  const anchor=trigger;
  anchor.setAttribute('aria-expanded','false');
  menu.remove();menu=trigger=anchorRect=null;
  if(restore&&anchor.isConnected)anchor.focus({preventScroll:true});
 }
 function show(row,source,x,y){
  close();
  const actions=handlers.get(row).items();
  if(!actions.some(item=>item&&item!=='-'))return;
  activate(row);
  trigger=source;trigger.setAttribute('aria-expanded','true');
  menu=doc.createElement('div');menu.className='cabin-row-menu';
  menu.setAttribute('role','menu');menu.setAttribute('aria-label','文件操作');
  let divider=false;
  for(const option of actions){
   if(!option)continue;
   if(option==='-'){divider=!!menu.firstChild;continue}
   if(divider){menu.append(doc.createElement('hr'));divider=false}
   const button=doc.createElement('button');
   button.type='button';button.tabIndex=-1;button.setAttribute('role','menuitem');
   button.textContent=option.label;
   if(option.danger)button.className='danger';
   if(option.rename){
    const key=doc.createElement('kbd');key.textContent='F2 / Shift+F2';button.append(key);
    button.setAttribute('aria-keyshortcuts','F2 Shift+F2');
   }
   button.addEventListener('click',()=>{
    close(true);
    if(visible(row))return option.run(source);
   });
   menu.append(button);
  }
  (row.closest('dialog')||doc.body).append(menu);
  // A stable scrollbar gutter can occupy part of the layout viewport.
  const vw=Math.min(doc.body.clientWidth||win.innerWidth,doc.documentElement.clientWidth||win.innerWidth);
  const vh=doc.documentElement.clientHeight||win.innerHeight;
  menu.style.maxWidth=Math.max(1,vw-16)+'px';
  const {width,height}=menu.getBoundingClientRect();
  menu.style.left=Math.max(8,Math.min(x,vw-width-8))+'px';
  menu.style.top=Math.max(8,Math.min(y,vh-height-8))+'px';
  menu.querySelector('button').focus({preventScroll:true});
  anchorRect=source.getBoundingClientRect();
 }
 function bind(row,actions,options={}){
  const more=doc.createElement('button');
  more.type='button';more.className='cabin-row-more';more.textContent='⋮';more.title='更多操作';
  more.setAttribute('aria-label','更多操作');more.setAttribute('aria-haspopup','menu');more.setAttribute('aria-expanded','false');
  row.setAttribute('data-cabin-row','');
  row.tabIndex=-1; // A click on the row itself moves keyboard focus out of the table scroller.
  handlers.set(row,{items:typeof actions==='function'?actions:()=>actions,checked:options.checked,more});
  row.addEventListener('click',event=>{
   if(!event.target.closest(editable))activate(row);
  },true);
  if(options.openFolder)row.addEventListener('dblclick',event=>{
   if(event.defaultPrevented||event.button!==0||event.ctrlKey||event.altKey||event.metaKey||event.shiftKey||
      event.target.closest(editable+',a,button,label,summary,[role="link"],[role="button"],.learning-select-col,.learning-col-index')||
      !visible(row))return;
   event.preventDefault();
   close();
   options.openFolder();
  });
  row.addEventListener('contextmenu',event=>{
   if(event.defaultPrevented||event.target.closest(editable)||win.getSelection()?.isCollapsed===false)return;
   event.preventDefault();
   show(row,more,event.clientX,event.clientY);
  });
  more.addEventListener('click',event=>{
   event.stopPropagation();
   if(trigger===more){close(true);return}
   const rect=more.getBoundingClientRect();
   show(row,more,rect.left,rect.bottom+4);
  });
  return more;
 }
 doc.addEventListener('keydown',event=>{
  if(event.defaultPrevented||event.isComposing)return;
  if(menu){
   if(event.key==='Escape'){event.preventDefault();close(true);return}
   if(event.key==='Tab'){close(true);return}
   if(['ArrowDown','ArrowUp','Home','End'].includes(event.key)){
    event.preventDefault();
    const buttons=Array.from(menu.querySelectorAll('button')),i=buttons.indexOf(doc.activeElement);
    const next=event.key==='Home'?0:event.key==='End'?buttons.length-1:(i+(event.key==='ArrowUp'?-1:1)+buttons.length)%buttons.length;
    buttons[next].focus({preventScroll:true});buttons[next].scrollIntoView({block:'nearest'});
    return;
   }
  }
 });
 // Capture either rename shortcut before the table's own keyboard handlers.
 doc.addEventListener('keydown',event=>{
  if((event.key!=='F2'&&event.code!=='F2')||event.defaultPrevented||event.isComposing||
    event.repeat||event.ctrlKey||event.altKey||event.metaKey||
    event.target.closest?.(editable)||doc.querySelector('dialog[open]'))return;
  let row=doc.querySelector('[data-active-row]');
  if(!visible(row)){
   const selected=Array.from(doc.querySelectorAll('[data-cabin-row]')).filter(r=>handlers.get(r)?.checked?.()&&visible(r));
   if(selected.length!==1)return;
   row=selected[0];
  }
  const record=handlers.get(row),action=record?.items().find(item=>item?.rename);
  if(!action)return;
  event.preventDefault();close();activate(row);action.run(record.more);
 },true);
 doc.addEventListener('pointerdown',event=>{
  if(menu&&!menu.contains(event.target)&&!trigger.contains(event.target))close();
 },true);
 doc.addEventListener('scroll',event=>{
  if(!menu||menu.contains(event.target))return;
  // Scrolling a narrow table to reveal the trigger can dispatch a pending
  // scroll event after the click. Only dismiss if the anchor has moved.
  const rect=trigger.getBoundingClientRect();
  if(!trigger.isConnected||rect.top!==anchorRect?.top||rect.left!==anchorRect?.left)close();
 },true);
 for(const type of ['resize','blur','hashchange'])win.addEventListener(type,()=>close());
 doc.cabinRowMenu={bind,close};
 return doc.cabinRowMenu;
}

function cabinPolicyBadges(doc,item,badges=doc.createElement("span")){
 badges.className="file-policy-badges";
 badges.replaceChildren();
 var ruleBadge=null;
 if(item.kind==="folder"){
  if(item.rule_status==="direct"){
   ruleBadge=["rule","规则 · "+item.rule_name,"本级规则（第 "+item.rule_level+" 层）："+(item.rule_summary||item.rule_name)];
  }else if(item.rule_status==="inherited"){
   ruleBadge=["rule-inherited","继承规则 · "+item.rule_name,"继承自上级「"+(item.rule_source_name||"")+"」（第 "+item.rule_level+" 层）："+(item.rule_summary||item.rule_name)];
  }else if(item.rule_status==="disabled"){
   ruleBadge=["rule-disabled","已禁用规则","已显式关闭上级规则继承"];
  }
 }
 [
  ruleBadge,
  ["password",item.download_status&&"已加密",""],
  ["visibility",{direct:"可见受限",inherited:"继承可见度"}[item.visibility_status],""]
 ].forEach(function(entry){
  if(!entry||!entry[1])return;
  var badge=doc.createElement("span");
  badge.className="file-policy-badge "+entry[0];
  badge.textContent=entry[1];
  if(entry[2])badge.title=entry[2];
  badges.append(badge);
 });
 return badges;
}

var cabinRuleHelpers=(function(){
 var typeLabels={text:"普通文本",date:"日期",number:"数字/金额"};
 var forbiddenName=/[\/\\:*?"<>|\x00-\x1f\x7f]/;
 var numberRe=/^\d+(?:,\d{3})*(?:\.\d{1,4})?$/;
 function splitExt(filename,allowed){
  var name=String(filename||""),lower=name.toLowerCase();
  var exts=(allowed||[]).slice().sort(function(a,b){return b.length-a.length});
  for(var i=0;i<exts.length;i++){
   var suffix="."+exts[i].toLowerCase();
   if(lower.endsWith(suffix)&&name.length>suffix.length){
    return {stem:name.slice(0,name.length-suffix.length),extDot:suffix,ext:exts[i].toLowerCase()};
   }
  }
  var dot=name.lastIndexOf(".");
  if(dot>0&&dot<name.length-1){
   return {stem:name.slice(0,dot),extDot:name.slice(dot).toLowerCase(),ext:name.slice(dot+1).toLowerCase()};
  }
  return {stem:name,extDot:"",ext:""};
 }
 function extAllowed(rule,filename){
  if(!rule||!rule.allowed_extensions||!rule.allowed_extensions.length)return true;
  var parsed=splitExt(filename,rule.allowed_extensions);
  return rule.allowed_extensions.indexOf(parsed.ext)>=0;
 }
 function validDate(value){
  var m=value.match(/^(\d{4})(\d{2})(\d{2})$/)||value.match(/^(\d{4})[-.](\d{1,2})[-.](\d{1,2})$/)||value.match(/^(\d{4})年(\d{1,2})月(\d{1,2})日$/);
  if(!m)return false;
  var y=Number(m[1]),mo=Number(m[2]),d=Number(m[3]);
  if(y<1900||y>2100||mo<1||mo>12||d<1||d>31)return false;
  var dt=new Date(y,mo-1,d);
  return dt.getFullYear()===y&&dt.getMonth()===mo-1&&dt.getDate()===d;
 }
 function validNumber(value){return numberRe.test(value)}
 function validateField(field,raw,sep){
  var value=String(raw||"").trim(),label=field.label;
  if(!value)return field.required?{value:"",error:"请填写必填字段「"+label+"」"}:{value:"",error:""};
  if(value.length>60||forbiddenName.test(value))return {value:value,error:"字段「"+label+"」须为 1 至 60 个合法文件名字符"};
  if(sep&&value.indexOf(sep)>=0){
   if(field.field_type==="date"&&sep==="-")return {value:value,error:"字段「"+label+"」不能包含连接符「-」，日期请用 YYYYMMDD 或 YYYY.MM.DD"};
   return {value:value,error:"字段「"+label+"」不能包含连接符「"+sep+"」"};
  }
  if(field.field_type==="date"&&!validDate(value)){
   var hint=sep==="-"?"20261222 或 2026.12.22":"20261222 或 2026-12-22";
   return {value:value,error:"字段「"+label+"」请填写有效日期（例如 "+hint+"）"};
  }
  if(field.field_type==="number"&&!numberRe.test(value)){
   return {value:value,error:"字段「"+label+"」请填写有效数字或金额（例如 1280 或 1280.50）"};
  }
  return {value:value,error:""};
 }
 function isSingleRequired(rule){
  return !!(rule&&Array.isArray(rule.fields)&&rule.fields.filter(function(f){return f.required}).length===1);
 }
 function escapeRegExp(text){return String(text||"").replace(/[.*+?^${}()|[\]\\]/g,"\\$&")}
 function stripAutoTimestamp(stem,rule){
  if(!stem||!isSingleRequired(rule))return stem||"";
  var sep=escapeRegExp(rule.separator||"—");
  var re=new RegExp(sep+"\\d{4}-\\d{2}-\\d{2}—\\d{2}\\.\\d{2}（\\d+）$");
  return stem.replace(re,"");
 }
 function sampleStamp(){
  var now=new Date(),p=function(n){return String(n).padStart(2,"0")};
  return now.getFullYear()+"-"+p(now.getMonth()+1)+"-"+p(now.getDate())+"—"+p(now.getHours())+"."+p(now.getMinutes());
 }
 function prefillValues(rule,filename){
  var values={},fields=rule.fields||[],sep=rule.separator||"—";
  fields.forEach(function(f){values[f.key]=""});
  var stem=stripAutoTimestamp(splitExt(filename,rule.allowed_extensions).stem,rule);
  if(!stem)return values;
  var reqFields=fields.filter(function(f){return f.required});
  if(!sep||stem.indexOf(sep)<0){
   if(reqFields.length===1)values[reqFields[0].key]=stem.trim();
   return values;
  }
  var parts=stem.split(sep).map(function(p){return p.trim()});
  if(!parts.length||parts.some(function(p){return !p}))return values;
  if(parts.length===fields.length){
   fields.forEach(function(f,i){values[f.key]=parts[i]});
  }else if(parts.length===reqFields.length){
   reqFields.forEach(function(f,i){values[f.key]=parts[i]});
  }else if(parts.length<fields.length){
   parts.forEach(function(part,i){values[fields[i].key]=part});
  }
  return values;
 }
 function buildFieldEditor(doc,rule,filename,initial,onChange){
  var wrap=doc.createElement("div"),grid=doc.createElement("div"),preview=doc.createElement("div");
  wrap.className="learning-rule-fields";grid.className="learning-rule-grid";preview.className="learning-rule-preview";
  var parsed=splitExt(filename,rule.allowed_extensions),extOk=extAllowed(rule,filename);
  var defaults=initial||prefillValues(rule,filename),inputs=new Map();
  (rule.fields||[]).forEach(function(field){
   var label=doc.createElement("label"),head=doc.createElement("span"),input=doc.createElement("input");
   label.className="learning-rule-field";head.className="learning-rule-field-head";
   var nameSpan=doc.createElement("span");nameSpan.textContent=field.label;head.append(nameSpan);
   var req=doc.createElement("span");
   req.className="learning-rule-tag"+(field.required?" required":"");
   req.textContent=field.required?"必填":"选填";
   head.append(req);
   if(field.field_type&&field.field_type!=="text"){
    var typeTag=doc.createElement("span");typeTag.className="learning-rule-tag";
    typeTag.textContent=typeLabels[field.field_type]||field.field_type;head.append(typeTag);
   }
   input.type="text";input.maxLength=60;input.required=!!field.required;
   input.disabled=!extOk;
   input.value=defaults[field.key]||"";
   input.placeholder=field.placeholder||(field.field_type==="date"?(rule.separator==="-"?"例如 20261222":"例如 20261222"):field.field_type==="number"?"例如 1280.50":"输入"+field.label);
   input.addEventListener("input",update);
   inputs.set(field.key,{field:field,input:input});
   label.append(head,input);grid.append(label);
  });
  wrap.append(grid,preview);
  var lastComposed="";
  function getValues(){
   var out={};
   inputs.forEach(function(entry,key){out[key]=entry.input.value.trim()});
   return out;
  }
  function evaluate(){
   if(!extOk){
    var formats=rule.allowed_extensions.map(function(e){return "."+e}).join("、");
    return {error:"当前文件夹规则「"+rule.name+"」仅接收 "+formats+" 格式的文件",composed:""};
   }
   var parts=[],firstError="";
   inputs.forEach(function(entry){
    var check=validateField(entry.field,entry.input.value,rule.separator);
    entry.input.setCustomValidity(check.error||"");
    if(check.error&&!firstError)firstError=check.error;
    if(check.value)parts.push(check.value);
   });
   var composed=parts.length?parts.join(rule.separator)+parsed.extDot:"";
   if(!firstError&&composed.length>160)firstError="按规则生成的文件名超过 160 个字符限制，请精简字段内容";
   return {error:firstError,composed:composed};
  }
  function update(){
   var res=evaluate();
   lastComposed=res.composed;
   preview.replaceChildren();
   preview.classList.toggle("invalid",!!res.error);
   if(res.error){
    preview.textContent=res.error;
   }else{
    var prefix=doc.createElement("span");prefix.textContent="将保存为：";
    var strong=doc.createElement("strong");
    if(isSingleRequired(rule)&&res.composed){
     var sp=splitExt(res.composed,rule.allowed_extensions);
     strong.textContent=sp.stem+(rule.separator||"—")+sampleStamp()+"（1）"+sp.extDot;
     var tip=doc.createElement("span");tip.textContent="（单必填项上传时自动附加北京时间与递增序号）";
     preview.append(prefix,strong,tip);
    }else{
     strong.textContent=res.composed;
     preview.append(prefix,strong);
    }
   }
   if(onChange)onChange(res.composed,res.error);
   return res.error;
  }
  update();
  return {
   element:wrap,
   getValues:getValues,
   validate:function(){return update()},
   getComposedName:function(){return lastComposed}
  };
 }
 function renderBanner(doc,target,activeRule){
  if(!target)return;
  target.replaceChildren();
  if(!activeRule){target.hidden=true;return}
  target.hidden=false;
  var head=doc.createElement("div"),title=doc.createElement("strong"),source=doc.createElement("span"),meta=doc.createElement("div");
  head.className="learning-rule-banner-head";meta.className="learning-rule-banner-meta";
  title.textContent="当前生效规则："+activeRule.name;
  source.className="file-policy-badge "+(activeRule.status==="direct"?"rule":"rule-inherited");
  source.textContent=activeRule.status==="direct"?"本级设置 · 第 "+activeRule.level+" 层":"继承自「"+activeRule.source_folder_name+"」· 第 "+activeRule.level+" 层";
  head.append(title,source);
  var types=activeRule.allowed_extensions&&activeRule.allowed_extensions.length
   ?"仅限 "+activeRule.allowed_extensions.map(function(e){return e.toUpperCase()}).join("、"):"不限文件类型";
  ["命名格式："+activeRule.format_summary,"接收类型："+types,"示例："+activeRule.example].forEach(function(text){
   var s=doc.createElement("span");s.textContent=text;meta.append(s);
  });
  target.append(head,meta);
  if(activeRule.description){
   var desc=doc.createElement("div");desc.className="learning-rule-banner-desc";desc.textContent=activeRule.description;
   target.append(desc);
  }
 }
 function populateSelect(doc,select,availableRules,parentActiveRule,mode,ruleId){
  select.replaceChildren();
  var inheritLabel="继承上级"+(parentActiveRule?"（当前上级："+parentActiveRule.name+"，第 "+parentActiveRule.level+" 层）":"（当前上级无规则）");
  function opt(val,label){var o=doc.createElement("option");o.value=val;o.textContent=label;return o}
  select.append(opt("inherit",inheritLabel));
  (availableRules||[]).forEach(function(rule){
   select.append(opt("custom:"+rule.id,"应用规则 · "+rule.name+"（"+rule.summary+"）"));
  });
  select.append(opt("none","禁用规则（不继承上级规则）"));
  var target=mode==="custom"&&ruleId?"custom:"+ruleId:mode==="none"?"none":"inherit";
  select.value=Array.from(select.options).some(function(o){return o.value===target})?target:"inherit";
 }
 function parseSelect(value){
  if(value&&value.indexOf("custom:")===0)return {rule_mode:"custom",folder_rule_id:value.slice(7)};
  if(value==="none")return {rule_mode:"none",folder_rule_id:null};
  return {rule_mode:"inherit",folder_rule_id:null};
 }
 return {
  typeLabels:typeLabels,splitExt:splitExt,extAllowed:extAllowed,validDate:validDate,validNumber:validNumber,
  isSingleRequired:isSingleRequired,stripAutoTimestamp:stripAutoTimestamp,
  validateField:validateField,prefillValues:prefillValues,buildFieldEditor:buildFieldEditor,
  renderBanner:renderBanner,populateSelect:populateSelect,parseSelect:parseSelect
 };
})();

function cabinFolderSizeLabel(item){
 if(item.size==null)return item.size_partial?"未记录":"—";
 return (item.size_partial?"≥ ":"")+cabinFileSize(item.size);
}

// Library archives use the same password challenge and transfer monitor in both views.
function cabinLibraryArchive(doc,win,api,{library,items,source,transfers,access,notify,current=()=>true,external}){
 const params=new win.URLSearchParams({include_attachments:"1"});
 items.forEach(item=>params.append(item.kind==="folder"?"folder":"item",item.id));
 const url="/downloads/library/"+library+"/archive?"+params;
 async function prepare(){
  if(!current())return;
  try{
   const result=await api.request(url+"&inspect=1");
   if(!current())return;
   if(result.lock){
    const lock=result.lock;
    access.authorize(lock.kind,lock.id,lock.name,source,prepare);
    return;
   }
   if(external)external(result.external);
   else if(result.external.length)notify("外链资源请通过原下载入口获取。");
   if(result.archive){
    const anchor=doc.createElement("a");
    anchor.href=url+"&transfer="+result.transfer;anchor.download="";
    transfers.archive(result,api);
    doc.body.append(anchor);anchor.click();anchor.remove();
   }
  }catch(error){if(current())notify(error.message,true)}
 }
 prepare();
}

// A small, DOM-only renderer. Limit constructed nodes even for marker-heavy input.
function cabinAttachmentText(doc,content,text,markdown,filename){
 function el(tag,value){
  const node=doc.createElement(tag);
  if(value!==undefined)node.textContent=value;
  return node;
 }
 function code(value,highlight){
  const pre=el("pre"),body=el("code");
  pre.append(body);
  let cursor=0,tokens=0;
  if(highlight){
   // Fixed-length keywords and simple literals only; never run a language grammar from an upload.
   const pattern=/\b(?:const|let|var|class|function|def|import|export|from|return|if|else|elif|for|in|while|try|except|catch|finally|break|continue|async|await|new|true|false|null|True|False|None|\d+)\b|"(?:[^"\\\r\n]|\\.){0,256}"|'(?:[^'\\\r\n]|\\.){0,256}'/g;
   for(const match of value.matchAll(pattern)){
    if(++tokens>3500)break;
    const token=el("span",match[0]);
    token.className=/^['"]/.test(match[0])?"fa-string":"fa-keyword";
    body.append(value.slice(cursor,match.index),token);
    cursor=match.index+match[0].length;
   }
  }
  body.append(value.slice(cursor));return pre;
 }
 if(!markdown){
  content.replaceChildren(code(text,/\.(?:json|[cm]?js|ts|py|css|yml|yaml|java|cs|sql|sh|cpp|c|go|rs|xml|html?)$/i.test(filename)));
  return;
 }
 const article=el("article"),lines=text.replace(/\r\n?/g,"\n").split("\n",10001);
 article.className="fa-markdown";
 // Render very large documents as text instead of building an unbounded DOM.
 if(lines.length>10000||text.length>512*1024){content.replaceChildren(code(text,false));return}
 let budget=14000;
 function inline(node,line){
  if(budget<=0||line.length>8192){node.append(line);return}
  let cursor=0;
  const pattern=/`([^`]+)`|\*\*([^*]+)\*\*|\*([^*]+)\*|\[([^\]]{1,256})\]\((https?:\/\/[^)\s]{1,2048})\)/gi;
  for(const match of line.matchAll(pattern)){
   if(--budget<0)break;
   const [,literal,strong,em,label,url]=match;
   const token=el(literal?"code":strong?"strong":em?"em":"a",literal||strong||em||label);
   if(url){token.href=url;token.rel="noopener noreferrer";token.target="_blank"}
   node.append(line.slice(cursor,match.index),token);cursor=match.index+match[0].length;
  }
  node.append(line.slice(cursor));
 }
 const cells=line=>line.trim().replace(/^\||\|$/g,"").split("|",65).map(cell=>cell.trim());
 let list=null,paragraph=null;
 for(let i=0;i<lines.length;i++){
  const line=lines[i],match=line.match(/^\s*(?:([-+*])|(\d+)\.)\s+(.+)$/);
  if(!line.trim()){list=paragraph=null;continue}
  if(match){
   const tag=match[1]?"ul":"ol";
   if(!list||list.tagName.toLowerCase()!==tag){list=el(tag);article.append(list)}
   const li=el("li");inline(li,match[3]);list.append(li);paragraph=null;continue;
  }
  list=null;
  const heading=line.match(/^(#{1,6})\s+(.+)$/);
  if(/^```/.test(line)){
   const start=++i;
   while(i<lines.length&&!/^```/.test(lines[i]))i++;
   article.append(code(lines.slice(start,i).join("\n"),false));
  }else if(heading||line.startsWith(">")){
   const node=el(heading?"h"+heading[1].length:"blockquote");
   inline(node,heading?heading[2]:line.slice(1).trim());article.append(node);
  }else if(line.includes("|")&&lines[i+1]?.includes("|")&&cells(lines[i+1]).every(cell=>/^:?-{3,}:?$/.test(cell))){
   const table=el("table"),scroll=el("div");scroll.className="fa-table-wrap";
   function addRow(values,tag){
    const tr=el("tr");
    for(const value of values){
     if(--budget<0)break;
     const td=el(tag);inline(td,value);tr.append(td);
    }
    table.append(tr);
   }
   addRow(cells(line),"th");i++;
   while(budget>0&&lines[i+1]?.includes("|"))addRow(cells(lines[++i]),"td");
   scroll.append(table);article.append(scroll);
  }else{
   if(!paragraph){paragraph=el("p");article.append(paragraph)}
   else paragraph.append(el("br"));
   inline(paragraph,line);continue;
  }
  paragraph=null;
 }
 if(budget<0)content.replaceChildren(code(text,false));
 else content.replaceChildren(article);
}

function cabinFileAttachments(doc,win,api,options){
 "use strict";
 const {item,title,refresh,access,admin,expanded,library}=options;
 const kind=item.resource?"resource":"learning",identity=item.resource||item.id,key=kind+":"+identity;
 const endpoint="/api/file-attachments/"+kind+"/"+identity+"/";
 const rows=[],actions=[],files=item.attachments||[],manage=item.can_manage_attachments;
 const labels={video:"视频教程",audio:"音频",image:"图文说明",markdown:"MD 文档",pdf:"PDF 文档",text:"纯文本"};
 let toggle,opened=expanded?.has(key)||false;
 function node(tag,cls,text){
  const element=doc.createElement(tag);
  if(cls)element.className=cls;
  if(text!=null)element.textContent=text;
  return element;
 }
 function button(label,run,cls="text-link learning-link"){
  const el=node("button",cls,label);
  el.type="button";el.addEventListener("click",()=>run(el));return el;
 }
 function authorize(source,run){
  access.authorize(kind,identity,item.name,source,run);
 }
 function archive(source){
  if(options.archive)return options.archive(source);
  cabinLibraryArchive(doc,win,api,{library,items:[item],source,access,transfers:options.transfers,
   notify:options.notify,current:()=>title.isConnected});
 }
 function dialog(label,cls){
  const box=node("dialog","learning-dialog fa-dialog "+cls),header=node("header","fa-header");
  const close=button("×",()=>box.close(),"icon-btn fa-close");
  close.setAttribute("aria-label","关闭");box.setAttribute("aria-label",label);
  header.append(node("h2","",label),close);box.append(header);
  const controller=new win.AbortController();
  const leave=()=>{controller.abort();if(box.open)box.close()};
  const user=api.getUser()?.id,session=()=>{if(api.getUser()?.id!==user)leave()};
  win.addEventListener("hashchange",leave);win.addEventListener("cabin-session",session);
  box.addEventListener("close",()=>{
   win.removeEventListener("hashchange",leave);win.removeEventListener("cabin-session",session);
   controller.abort();
   box.querySelectorAll("video,audio").forEach(media=>{media.pause();media.removeAttribute("src");media.load()});
   box.remove();
   win.dispatchEvent(new win.Event("cabin-modal-closed"));
  });
  doc.body.append(box);
  return {box,close,signal:controller.signal};
 }
 function download(file){
  const anchor=node("a");anchor.href=file.download_url;anchor.download=file.name;
  doc.body.append(anchor);anchor.click();anchor.remove();
 }
 async function showPreview(file){
  const primary=file===item;
  const url=primary?(item.resource?"/media/catalog/":"/media/learning/")+identity:file.preview_url;
  const {box,signal}=dialog(file.name,"fa-preview");
  const content=node("div","fa-content"),footer=node("footer","fa-footer");
  footer.append(node("span","fa-meta",[file.tag||labels[file.preview]||"附件",file.size!=null&&cabinFileSize(file.size)].filter(Boolean).join(" · ")));
  if(!primary)footer.append(button("下载",()=>download(file),"button btn sm primary"));
  box.append(content,footer);box.showModal();
  function unavailable(message){
   content.replaceChildren(node("p","fa-fallback",message||"浏览器无法显示这份文件，请下载后查看。"));
  }
  if(!url||!file.preview){unavailable("此格式暂不支持在线预览，请下载后查看。");return}
  if(file.preview==="markdown"||file.preview==="text"){
   if(file.size>2*1024*1024){unavailable("文本超过 2 MB，请下载后查看。");return}
   content.textContent="正在读取…";
   try{
    const text=await api.request(url,{attachmentText:true,signal});
    if(!signal.aborted)cabinAttachmentText(doc,content,text,file.preview==="markdown",file.name);
   }catch(error){if(!signal.aborted)unavailable(error.message)}
   return;
  }
  const tag={image:"img",audio:"audio",video:"video",pdf:"iframe"}[file.preview];
  if(!tag){unavailable();return}
  const media=node(tag);
  if(tag==="iframe"){
   // The dedicated PDF endpoint rejects other types. Chromium disables its PDF viewer in sandboxed frames.
   media.title=file.name;media.referrerPolicy="no-referrer";
   const open=node("a","text-link","新标签页打开");
   open.href=url;open.target="_blank";open.rel="noopener noreferrer";footer.prepend(open);
  }else if(tag==="img")media.alt=file.name;
  else {media.controls=true;media.playsInline=true;media.preload="metadata";media.setAttribute("aria-label",file.name)}
  media.addEventListener("error",()=>{if(!signal.aborted)unavailable()});
  media.src=url;content.append(media);
 }
 function preview(source){authorize(source,()=>showPreview(item))}
 function field(name,prompt,limit,value=""){
  const input=node("input");
  input.type="text";input.name=name;input.value=value;input.placeholder=prompt;input.maxLength=limit;
  input.setAttribute("aria-label",prompt);return input;
 }
 function editor(label,submitText,cls){
  const {box,close,signal}=dialog(label,cls),form=node("form","fa-form"),submit=node("button","button btn sm primary",submitText);
  const footer=node("footer","fa-footer"),message=node("p","fa-error");
  message.setAttribute("role","alert");
  submit.type="submit";footer.append(message,submit);
  box.append(node("p","fa-caption","主文件 · "+item.name),form);
  function busy(value){
   form.setAttribute("aria-busy",String(value));
   for(const el of form.elements)el.disabled=value;
   close.disabled=value;
  }
  box.addEventListener("cancel",event=>{if(close.disabled)event.preventDefault()});
  return {box,form,footer,submit,busy,message,signal};
 }
 function edit(file,remove){
  const {box,form,footer,busy,message,signal}=editor(remove?"删除附件":"重命名附件",remove?"确认删除":"保存","fa-edit");
  const name=field("name","附件名称",160,file.name),tag=field("tag","标签（选填）",32,file.tag),note=field("note","简短说明（选填）",300,file.note);
  if(remove)form.append(node("p","","确定删除「"+file.name+"」？删除后无法恢复。"));
  else{
   name.required=true;
   for(const input of [name,tag,note]){
    const label=node("label","",input.placeholder);label.append(input);form.append(label);
   }
  }
  form.append(footer);
  form.addEventListener("submit",async event=>{
   event.preventDefault();busy(true);message.textContent="";
   try{
    const data=remove?undefined:{name:name.value,tag:tag.value,note:note.value};
    await api.request(endpoint+file.id+"/",{method:remove?"DELETE":"PATCH",data,signal});
    if(!signal.aborted){box.close();refresh()}
   }catch(error){busy(false);message.textContent=error.message}
  });
  box.showModal();
  if(!remove){name.focus();name.select()}
 }
 function upload(){
  const {box,form,footer,submit,busy,message,signal}=editor("添加附件","上传","fa-upload");
  const entries=[],input=node("input"),list=node("div","fa-files"),drop=node("label","fa-drop");
  const limit=item.attachment_max_mb;
  input.type="file";input.multiple=true;input.className="sr";
  drop.append(input,node("strong","","选择或拖入文件"),node("small","",
   "可多选，不限格式 · "+(limit===0?"程序侧不限大小":limit>0?"单份上限 "+limit+" MB":"以管理员设置为准")));
  form.append(drop,list,footer);submit.disabled=true;
  function update(){
   submit.disabled=!entries.some(entry=>!entry.done);
   submit.textContent="上传"+(entries.length?"（"+entries.filter(entry=>!entry.done).length+"）":"");
  }
  function add(files){
   if(form.getAttribute("aria-busy")==="true")return;
   const errors=[];
   for(const file of files){
    if(!file.size||limit>0&&file.size>limit*1024*1024){
     errors.push(file.name+(!file.size?" 为空文件":" 超过 "+limit+" MB"));continue;
    }
    const container=node("section","fa-file"),head=node("div","fa-file-head");
    const progress=node("progress"),state=node("small"),tag=field("tag","标签（选填）",32),note=field("note","简短说明（选填）",300);
    progress.max=1;progress.value=0;progress.setAttribute("aria-label",file.name+" 上传进度");
    const del=button("移除",()=>{entries.splice(entries.indexOf(entry),1);container.remove();update()});
    const entry={container,file,tag,note,progress,state,del};
    head.append(node("bdi","",file.name),node("small","",cabinFileSize(file.size)),del);
    container.append(head,tag,note,progress,state);list.append(container);entries.push(entry);
   }
   message.textContent=errors.join("，");update();
  }
  input.addEventListener("change",()=>{add(input.files);input.value=""});
  for(const type of ["dragenter","dragover","dragleave","drop"])box.addEventListener(type,event=>{
   event.preventDefault();event.stopPropagation();
   drop.classList.toggle("fa-hover",type==="dragenter"||type==="dragover");
   if(type==="drop")add(event.dataTransfer.files);
  });
  form.addEventListener("submit",async event=>{
   event.preventDefault();
   if(submit.disabled)return;
   busy(true);message.textContent="";
   let failed=0;
   for(const entry of entries){
    if(entry.done)continue;
    if(signal.aborted)return;
    const {file,tag,note,state,progress}=entry;
    const data=new win.FormData();
    data.append("file",file);data.append("tag",tag.value);data.append("note",note.value);
    state.textContent="上传中";state.className="";progress.value=0;
    try{
     await api.request(endpoint,{method:"POST",form:data,signal,progress:fraction=>{progress.value=fraction}});
     state.textContent="已上传";progress.value=1;entry.done=true;entry.container.classList.add("fa-done");
     tag.remove();note.remove();entry.del.remove();
    }catch(error){
     failed++;state.textContent=error.message;state.className="fa-error";
     if([401,403,404,423].includes(error.status))break;
    }
   }
   if(signal.aborted)return;
   if(failed){
    busy(false);update();
    message.textContent="部分附件未上传，请检查后重试。";
   }else box.close();
  });
  box.addEventListener("close",()=>{
   if(entries.some(entry=>entry.done)){expanded?.add(key);refresh()}
  });
  box.showModal();
 }
 function sync(hidden=false){
  rows.forEach(row=>{row.hidden=hidden||!opened});
  if(toggle){
   toggle.textContent=(opened?"▾ ":"▸ ")+files.length+" 份附件";
   toggle.setAttribute("aria-expanded",String(opened));
  }
 }
 if(item.kind!=="folder"){
  if(files.length){
   actions.push({label:"打包下载（含 "+files.length+" 份附件）",run:archive});
   toggle=button("",()=>{
    opened=!opened;
    if(opened)expanded?.add(key);else expanded?.delete(key);
    sync();
   },"fa-toggle");
   title.append(toggle);
   for(const file of files){
    const row=node("tr","fa-subrow"),name=node("td","fa-name"),author=node("td"),cell=node("td"),controls=node("div","learning-row-actions");
    const branch=node("span","fa-branch","↳");branch.setAttribute("aria-hidden","true");
    const label=node("span","fa-label");label.append(node("span","fa-tag",file.tag||labels[file.preview]||"附件"),node("bdi","",file.name));
    if(file.note)label.append(node("small","",file.note));
    name.append(branch,label);
    if(file.person)author.append(cabinPerson(file,doc));else author.textContent=file.owner||"未记录";
    const view=source=>authorize(source,()=>showPreview(file)),save=source=>authorize(source,()=>download(file));
    const menu=[{label:"预览",run:view},{label:"下载",run:save}];
    if(manage)menu.push("-",{label:"重命名",rename:true,run:source=>authorize(source,()=>edit(file,false))},
     {label:"删除",danger:true,run:source=>authorize(source,()=>edit(file,true))});
    controls.append(button("预览",view),button("下载",save),cabinRowMenu(doc,win).bind(row,menu));cell.append(controls);
    const date=new Date(file.updated_at).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Shanghai"});
    if(!admin)row.append(node("td","learning-select-col"));
    const ext=file.name.match(/\.([a-z0-9]{1,10})$/i)?.[1];
    row.append(node("td"),name,node("td","learning-col-modified",date),node("td","",ext?.toUpperCase()||"附件"),
     node("td","learning-col-size",cabinFileSize(file.size)),author);
    if(admin)row.append(node("td","","随主文件"));
    row.append(cell);rows.push(row);
   }
   sync();
  }
  if(manage)actions.push({label:"添加附件",run:source=>authorize(source,upload)});
 }
 return {rows,actions,preview,archive,sync};
}
