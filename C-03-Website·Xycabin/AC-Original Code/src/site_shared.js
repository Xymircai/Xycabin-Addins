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

// Centered modal asking whether to download with attachments or only the main file.
// Shared by library rows and invoice management rows; core bundle loads site_shared.js first.
function cabinDownloadChoiceDialog(doc,win,options){
 "use strict";
 const opts=options||{},count=Math.max(0,Number(opts.count)||0),isInvoice=!!opts.invoice;
 const el=(tag,cls,text)=>{const e=doc.createElement(tag);if(cls)e.className=cls;if(text!==undefined&&text!==null)e.textContent=text;return e};
 const box=el("dialog","dl-choice-dialog"),titleId="dl-choice-title-"+Date.now().toString(36);
 box.setAttribute("aria-labelledby",titleId);
 const head=el("div","dl-choice-head"),title=el("h3","",opts.title||"选择下载方式");title.id=titleId;
 const closeBtn=el("button","icon-btn dl-choice-close","×");closeBtn.type="button";closeBtn.setAttribute("aria-label","关闭");
 head.append(title,closeBtn);
 const fileLine=el("p","dl-choice-file"),strong=el("strong","",opts.name||"");fileLine.append(strong);
 const meta=el("p","dl-choice-meta","当前含 "+count+" 份关联附件");
 const descText=isInvoice
  ?(opts.fallback
    ?"「连同附件一起下载」将合并可转换内容为 PDF，因含 OFD / Office 等不可直接合并格式，会自动打包为 ZIP（含已合并 PDF 与其余原件）。"
    :"「连同附件一起下载」将主发票与 "+count+" 份附件按顺序合并为一个 PDF（图片附件自动转为 PDF 页）。")
  :"「连同附件一起下载」将把主文件与 "+count+" 份附件打包为一个 ZIP 文件，保留各自原始格式。";
 const desc=el("p","dl-choice-desc",descText);
 const actions=el("div","dl-choice-actions");
 const mergeBtn=el("button","dl-choice-btn primary dl-choice-merge"),mergeSmall=el("small","",isInvoice?"合并 PDF（不可合并格式自动回落 ZIP）":"打包 ZIP（含全部附件原件）");
 mergeBtn.type="button";mergeBtn.append(el("span","","连同附件一起下载"),mergeSmall);
 const origBtn=el("button","dl-choice-btn dl-choice-original"),origSmall=el("small","","仅下载原文件，不附带任何附件");
 origBtn.type="button";origBtn.append(el("span","",isInvoice?"只下载发票":"只下载主文件"),origSmall);
 actions.append(mergeBtn,origBtn);
 const foot=el("div","dl-choice-foot"),cancelBtn=el("button","btn ghost sm dl-choice-cancel","取消");cancelBtn.type="button";
 foot.append(cancelBtn);
 box.append(head,fileLine,meta,desc,actions,foot);

 const onHash=()=>{if(box.open)box.close()};
 box.addEventListener("close",()=>{
  win.removeEventListener("hashchange",onHash);
  box.remove();
  if(opts.source&&opts.source.isConnected)opts.source.focus({preventScroll:true});
 });
 box.addEventListener("cancel",e=>{e.preventDefault();box.close()});
 box.addEventListener("click",e=>{
  if(e.target!==box)return;
  const r=box.getBoundingClientRect();
  if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)box.close();
 });
 closeBtn.addEventListener("click",()=>box.close());
 cancelBtn.addEventListener("click",()=>box.close());
 mergeBtn.addEventListener("click",()=>{box.close();if(typeof opts.onMerge==="function")opts.onMerge()});
 origBtn.addEventListener("click",()=>{box.close();if(typeof opts.onOriginal==="function")opts.onOriginal()});
 win.addEventListener("hashchange",onHash);
 doc.body.append(box);
 box.showModal();
 mergeBtn.focus({preventScroll:true});
 return box;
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
 const selectable=options.selectable!==undefined?!!options.selectable:!admin;
 const kind=item.resource?"resource":"learning",identity=item.resource||item.id,key=kind+":"+identity;
 const endpoint="/api/file-attachments/"+kind+"/"+identity+"/";
 const rows=[],actions=[],files=item.attachments||[],manage=item.can_manage_attachments;
 const canCorrect=cabinCanCorrect(api);
 const labels={video:"视频教程",audio:"音频",image:"图文说明",markdown:"MD 文档",pdf:"PDF 文档",text:"纯文本"};
 let toggle,opened=expanded?.has(key)||!!item.auto_expand_attachments;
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
 function editChannelName(file){
  const {box,form,footer,busy,message,signal}=editor("重命名文件","保存","fa-edit");
  const name=field("name","文件名称（须保留扩展名）",160,file.name);name.required=true;
  const label=node("label","",name.placeholder);label.append(name);
  form.append(label,node("p","fa-caption","重命名后实时同步回文件库与发票管理。"),footer);
  form.addEventListener("submit",async event=>{
   event.preventDefault();busy(true);message.textContent="";
   try{
    await api.request(file.edit_url,{method:"PATCH",data:{name:name.value},signal});
    if(!signal.aborted){box.close();if(refresh)refresh()}
   }catch(error){busy(false);message.textContent=error.message}
  });
  box.showModal();name.focus();name.select();
 }
 function removeChannelItem(file){
  const {box,form,footer,busy,message,signal}=editor("移入回收站","确认删除","fa-edit");
  form.append(node("p","","确认删除附件「"+file.name+"」？删除后该附件将同步从所在目录与发票管理中移入回收站。"),footer);
  form.addEventListener("submit",async event=>{
   event.preventDefault();busy(true);message.textContent="";
   try{
    await api.request(file.delete_url,{method:"DELETE",signal});
    if(!signal.aborted){box.close();if(refresh)refresh()}
   }catch(error){busy(false);message.textContent=error.message}
  });
  box.showModal();
 }
 function ownerChannel(file){
  cabinOwnerEditor(doc,win,api,{
   targets:[{type:file.item_kind||"learning",id:file.item_id,name:file.name,kind:"file",owner:file.owner,person:file.person,
    has_invoice_doc:true,invoice_kind:"attachment"}],
   access,onSaved:()=>{if(refresh)refresh()}
  });
 }
 function correctChannel(file){
  cabinInvoiceCorrector(doc,win,api,{record_id:file.invoice_record_id,access,onSaved:()=>{if(refresh)refresh()}});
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
    const isChannel=file.source==="invoice";
    const editSubOwner=source=>authorize(source,()=>isChannel?ownerChannel(file):cabinOwnerEditor(doc,win,api,{
     targets:[{type:"file_attachment",parent_type:kind,parent_id:identity,attachment_id:file.id,name:file.name,kind:"attachment",owner:file.owner,person:file.person}],
     access,onSaved:()=>{if(refresh)refresh()}
    }));
    if(canCorrect)author.append(cabinOwnerButton(doc,file,editSubOwner));
    else if(file.person)author.append(cabinPerson(file,doc));
    else author.textContent=file.owner||"未记录";
    const view=source=>authorize(source,()=>showPreview(file)),save=source=>authorize(source,()=>download(file));
    const menu=[{label:"预览",run:view},{label:"下载",run:save}];
    if(isChannel){
     if(canCorrect&&file.invoice_record_id)menu.push("-",{label:"修改发票信息",run:source=>authorize(source,()=>correctChannel(file))});
     if(canCorrect)menu.push({label:"修改上传人",run:editSubOwner});
     if(file.can_manage_item)menu.push("-",{label:"重命名",rename:true,run:source=>authorize(source,()=>editChannelName(file))},
      {label:"删除",danger:true,run:source=>authorize(source,()=>removeChannelItem(file))});
    }else{
     if(canCorrect)menu.push("-",{label:"修改上传人",run:editSubOwner});
     if(manage)menu.push("-",{label:"重命名",rename:true,run:source=>authorize(source,()=>edit(file,false))},
      {label:"删除",danger:true,run:source=>authorize(source,()=>edit(file,true))});
    }
    controls.append(button("预览",view),button("下载",save),cabinRowMenu(doc,win).bind(row,menu));cell.append(controls);
    const date=new Date(file.updated_at).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Shanghai"});
    if(selectable)row.append(node("td","learning-select-col"));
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

function cabinCanCorrect(api){
 "use strict";
 const u=api?.getUser?.();
 return !!(u?.is_admin&&(u.is_superuser||!Array.isArray(u.permissions)||u.permissions.includes("invoice_correct")));
}

function cabinOwnerButton(doc,item,onClick){
 "use strict";
 const btn=doc.createElement("button");
 btn.type="button";
 btn.className="cabin-owner-trigger";
 btn.title="点击修改上传人";
 btn.setAttribute("aria-label","修改 "+(item.name||"此项")+" 的上传人");
 if(item.person&&typeof cabinPerson==="function")btn.append(cabinPerson(item,doc));
 else{
  const span=doc.createElement("span");
  span.textContent=item.owner||item.uploader||"未记录";
  btn.append(span);
 }
 const edit=doc.createElement("span");
 edit.className="cabin-owner-edit-mark";
 edit.setAttribute("aria-hidden","true");
 edit.textContent="✎";
 btn.append(edit);
 btn.addEventListener("click",event=>{event.stopPropagation();onClick(btn)});
 return btn;
}

function cabinOwnerEditor(doc,win,api,options){
 "use strict";
 const targets=(options?.targets||[]).filter(Boolean);
 if(!targets.length)return;
 const single=targets.length===1;
 const isSuper=!!api.getUser()?.is_superuser;
 const hasFolder=targets.some(t=>t.kind==="folder");
 const hasInvoiceLike=targets.some(t=>t.type==="invoice"?t.kind!=="attachment":(t.kind!=="folder"&&t.type!=="file_attachment"&&t.invoice_kind!=="attachment"&&(t.has_invoice_doc||t.in_invoice_folder||targets.length>1)));
 const el=(tag,cls,text)=>{const n=doc.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n};
 const dlg=el("dialog","iv-modal iv-modal-compact ic-modal");
 dlg.setAttribute("aria-label",single?"修改上传人":"批量修改上传人");
 const alert=el("p","iv-alert");alert.setAttribute("role","alert");
 const head=el("div","iv-row ic-modal-head");
 const closeBtn=el("button","iv-btn","关闭");closeBtn.type="button";closeBtn.onclick=()=>dlg.close();
 head.append(el("h2","",single?"修改上传人":"批量修改上传人（共 "+targets.length+" 项）"),closeBtn);
 dlg.append(head,alert);
 const controller=new win.AbortController();
 dlg.addEventListener("close",()=>{
  controller.abort();dlg.remove();
  win.dispatchEvent(new win.Event("cabin-modal-closed"));
 },{once:true});

 const summary=el("div","ic-summary-box");
 if(single){
  const t=targets[0];
  const kindLabel=t.kind==="folder"?"文件夹":t.type==="file_attachment"?"文件附件":t.type==="invoice"&&t.kind==="attachment"?"关联附件":t.type==="invoice"?"发票":"文件";
  const line=el("div","ic-summary-line");
  line.append(el("span","iv-pill",kindLabel),el("strong","",t.name||"未命名"));
  const cur=el("div","ic-summary-sub");
  cur.append(el("span","","当前上传人："));
  if(t.person&&typeof cabinPerson==="function")cur.append(cabinPerson(t,doc));
  else cur.append(el("span","",t.owner||"未记录"));
  summary.append(line,cur);
 }else{
  const names=targets.slice(0,4).map(t=>t.name||t.id).filter(Boolean);
  summary.append(
   el("strong","","已选择 "+targets.length+" 项"),
   el("small","iv-note",names.join("、")+(targets.length>4?" 等 "+targets.length+" 项":""))
  );
 }
 dlg.append(summary);

 const pickerSection=el("div","ic-section");
 const searchRow=el("div","ic-search-row");
 const searchInput=el("input","ic-search-input");
 searchInput.type="search";searchInput.placeholder="按用户名或昵称搜索目标上传人…";
 searchInput.setAttribute("aria-label","搜索目标上传人");
 searchRow.append(searchInput);
 const scopeHint=el("p","iv-note",isSuper?"可选全站非回收站、注册已通过的账号（含超管、管理员、普通用户及已停用账号）。":"仅可选非超级管理员的已通过账号（含自己、其他管理员、普通用户及已停用非超管账号）。");
 const userList=el("div","ic-user-list");userList.setAttribute("role","listbox");userList.setAttribute("aria-label","目标上传人列表");
 pickerSection.append(el("label","ic-section-title","选择目标上传人"),searchRow,scopeHint,userList);
 dlg.append(pickerSection);

 const optsBox=el("div","ic-options");
 let syncAttCheck=null,includeChildrenCheck=null;
 if(hasInvoiceLike){
  const lbl=el("label","ic-check-row");
  syncAttCheck=el("input");syncAttCheck.type="checkbox";syncAttCheck.checked=true;
  lbl.append(syncAttCheck,el("span","","同步修改关联附件（如 —行程单.pdf）的上传人"));
  optsBox.append(lbl);
 }
 if(hasFolder){
  const lbl=el("label","ic-check-row");
  includeChildrenCheck=el("input");includeChildrenCheck.type="checkbox";includeChildrenCheck.checked=false;
  lbl.append(includeChildrenCheck,el("span","","同步修改该文件夹内所有子文件与子文件夹的上传人"));
  optsBox.append(lbl);
 }
 if(optsBox.childElementCount)dlg.append(optsBox);

 const reasonGroup=el("label","iv-field iv-field-full ic-reason-field");
 reasonGroup.append(el("span","","修改原因（选填）"));
 const reasonInput=el("input");reasonInput.type="text";reasonInput.maxLength=200;
 reasonInput.placeholder="选填，将记录到审计日志与发票处理历史";
 reasonGroup.append(reasonInput);
 dlg.append(reasonGroup);

 const footer=el("div","iv-modal-footer");
 const selectedLabel=el("span","iv-footer-hint","请选择目标上传人");
 const cancelBtn=el("button","iv-btn","取消");cancelBtn.type="button";cancelBtn.onclick=()=>dlg.close();
 const saveBtn=el("button","iv-btn iv-main","确认修改");saveBtn.type="button";saveBtn.disabled=true;
 const footBtns=el("div","iv-row");footBtns.append(cancelBtn,saveBtn);
 footer.append(selectedLabel,footBtns);
 dlg.append(footer);

 let pickedUser=null,loadSeq=0,searchTimer=0,busy=false;
 function syncPicked(){
  saveBtn.disabled=busy||!pickedUser;
  selectedLabel.textContent=pickedUser
   ?("将归属给："+pickedUser.display_name+(pickedUser.nickname&&pickedUser.nickname!==pickedUser.username?"（"+pickedUser.username+"）":"")+(pickedUser.active?"":" · 已停用"))
   :"请选择目标上传人";
 }
 function renderCandidates(items){
  userList.replaceChildren();
  const visible=items.filter(u=>isSuper||(!u.is_superuser&&u.role!=="superadmin"));
  if(!visible.length){
   userList.append(el("p","iv-note ic-empty","没有匹配的账号"));
   return;
  }
  for(const u of visible){
   const card=el("button","ic-user-item"+(pickedUser?.id===u.id?" is-selected":"")+(u.active?"":" is-disabled-acct"));
   card.type="button";card.setAttribute("role","option");card.setAttribute("aria-selected",String(pickedUser?.id===u.id));
   card.dataset.userId=String(u.id);
   if(typeof cabinAvatar==="function")card.append(cabinAvatar(doc,{name:u.display_name,avatar:u.avatar},"cabin-avatar ic-user-avatar"));
   const meta=el("div","ic-user-meta");
   const title=el("strong","",u.display_name);
   meta.append(title);
   if(u.nickname&&u.nickname!==u.username)meta.append(el("small","","@"+u.username));
   const badges=el("div","ic-user-badges");
   badges.append(el("span","ic-role-pill role-"+u.role,u.role_label));
   if(!u.active)badges.append(el("span","ic-pill-disabled","已停用"));
   card.append(meta,badges);
   card.onclick=()=>{
    pickedUser=u;
    userList.querySelectorAll(".ic-user-item").forEach(b=>{
     const on=b===card;b.classList.toggle("is-selected",on);b.setAttribute("aria-selected",String(on));
    });
    syncPicked();
   };
   userList.append(card);
  }
 }
 async function loadCandidates(){
  const ticket=++loadSeq;
  userList.replaceChildren(el("p","iv-note ic-empty","正在加载可选账号…"));
  try{
   const res=await api.request("/api/invoices/uploader_candidates/",{method:"POST",data:{q:searchInput.value.trim(),limit:120},signal:controller.signal});
   if(ticket!==loadSeq||!dlg.open)return;
   renderCandidates(res.items||[]);
  }catch(err){
   if(ticket===loadSeq&&dlg.open)userList.replaceChildren(el("p","iv-note iv-err-text",err.message||"加载账号列表失败"));
  }
 }
 searchInput.addEventListener("input",()=>{win.clearTimeout(searchTimer);searchTimer=win.setTimeout(loadCandidates,200)});

 async function submit(){
  if(busy||!pickedUser)return;
  if(!isSuper&&(pickedUser.is_superuser||pickedUser.role==="superadmin")){
   alert.textContent="普通管理员不能将上传人修改为超级管理员";
   return;
  }
  busy=true;alert.textContent="";saveBtn.disabled=true;saveBtn.textContent="保存中…";
  const payload={
   owner_id:pickedUser.id,
   reason:reasonInput.value.trim(),
   sync_attachments:syncAttCheck?syncAttCheck.checked:true,
   include_children:includeChildrenCheck?includeChildrenCheck.checked:false,
   targets:targets.map(t=>t.type==="file_attachment"
    ?{type:"file_attachment",parent_type:t.parent_type,parent_id:t.parent_id,attachment_id:t.attachment_id}
    :{type:t.type,id:t.id})
  };
  try{
   const res=await api.request("/api/invoices/change_owner/",{method:"POST",data:payload,signal:controller.signal});
   if(!dlg.open)return;
   dlg.close();
   if(options.onSaved)await options.onSaved(res);
  }catch(err){
   if(!dlg.open)return;
   if(err.status===423&&single&&options.access){
    const t=targets[0];
    const lockKind=t.type==="resource"?"resource":t.type==="file_attachment"?t.parent_type:"learning";
    const lockId=t.type==="file_attachment"?t.parent_id:t.id;
    busy=false;saveBtn.textContent="确认修改";syncPicked();
    if(t.type!=="invoice"){
     options.access.authorize(lockKind,lockId,t.name||"受保护文件",saveBtn,submit);
     return;
    }
   }
   alert.textContent=err.message||"修改上传人失败";
   busy=false;saveBtn.textContent="确认修改";syncPicked();
  }
 }
 saveBtn.onclick=submit;
 doc.body.append(dlg);
 dlg.showModal();
 loadCandidates();
 searchInput.focus({preventScroll:true});
}

function cabinInvoiceCorrector(doc,win,api,options){
 "use strict";
 const el=(tag,cls,text)=>{const n=doc.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n};
 const dlg=el("dialog","iv-modal ic-modal ic-invoice-modal");
 dlg.setAttribute("aria-label","修改发票信息");
 const alert=el("p","iv-alert");alert.setAttribute("role","alert");
 const head=el("div","iv-row ic-modal-head");
 const titleEl=el("h2","","修改发票信息");
 const closeBtn=el("button","iv-btn","关闭");closeBtn.type="button";closeBtn.onclick=()=>dlg.close();
 head.append(titleEl,closeBtn);
 const body=el("div","ic-correct-body");
 dlg.append(head,alert,body);
 const controller=new win.AbortController();
 dlg.addEventListener("close",()=>{
  controller.abort();dlg.remove();
  win.dispatchEvent(new win.Event("cabin-modal-closed"));
 },{once:true});
 doc.body.append(dlg);
 dlg.showModal();

 function makeField(parent,label,value,opts){
  opts=opts||{};
  const group=el("label","iv-field"+(opts.full?" iv-field-full":""));
  const headEl=el("span","iv-field-head");
  headEl.append(el("span","iv-field-title",label));
  if(typeof opts.req==="boolean"){
   headEl.append(el("span","iv-req-tag "+(opts.req?"is-req":"is-opt"),opts.req?"必填":"选填"));
  }
  const input=el(opts.choices?"select":"input");
  if(opts.choices){
   if(opts.emptyLabel!==undefined){
    const opt=el("option","",opts.emptyLabel);opt.value="";input.append(opt);
   }
   for(const [k,v] of Object.entries(opts.choices)){
    const opt=el("option","",v);opt.value=k;input.append(opt);
   }
  }else{
   input.type=opts.type||"text";
  }
  input.value=value??"";
  if(opts.placeholder)input.placeholder=opts.placeholder;
  if(opts.maxLength)input.maxLength=opts.maxLength;
  input.setAttribute("aria-label",label);
  group.append(headEl,input);
  parent.append(group);
  return input;
 }

 function previewFilename(rule,filename,values,isAttachment,tag){
  if(!rule||!Array.isArray(rule.fields)||!rule.fields.length)return filename||"";
  const sep=rule.separator||"—";
  const parts=[];
  for(const f of rule.fields){
   const v=String(values[f.key]||"").trim();
   if(v)parts.push(v);
   else if(f.required)parts.push("["+f.label+"]");
  }
  const extInfo=cabinRuleHelpers.splitExt(filename||"",rule.allowed_extensions);
  let base=parts.join(sep);
  if(isAttachment){
   let clean=String(tag||"").trim().replace(/^[—\-_－·•\s]+/,"").replace(/[\\/:*?"<>|（）()\r\n\t]+/g,"").trim().slice(0,20);
   base=(base||"附件")+sep+(clean||"行程单");
  }
  return (base||extInfo.stem)+(extInfo.extDot||"");
 }

 async function load(){
  body.replaceChildren(el("p","iv-note","正在加载发票信息…"));
  alert.textContent="";
  const req={};
  if(options.record_id!=null)req.record_id=options.record_id;
  if(options.doc_id)req.doc_id=options.doc_id;
  if(options.target_type)req.target_type=options.target_type;
  if(options.target_id)req.target_id=options.target_id;
  try{
   const data=await api.request("/api/invoices/correct_load/",{method:"POST",data:req,signal:controller.signal});
   if(!dlg.open)return;
   render(data);
  }catch(err){
   if(!dlg.open)return;
   if(err.status===423&&options.access&&options.lockKind&&options.lockId){
    options.access.authorize(options.lockKind,options.lockId,options.lockName||"受保护文件",closeBtn,load);
    return;
   }
   body.replaceChildren();
   alert.textContent=err.message||"加载发票信息失败";
  }
 }

 function render(data){
  body.replaceChildren();
  const labels=data.labels||{};
  const rule=data.rule||null;
  const mapping=data.mapping||{};
  const topKeys=["number","total","date"];
  const moreKeys=["type","code","check","net","tax","buyer","buyer_tax","seller","seller_tax"];
  const fullWidth=new Set(["buyer","seller"]);

  const meta=el("div","ic-summary-box");
  const modeBadge=data.mode==="ocr_invoice"?"OCR 发票":data.mode==="manual_invoice"?"手动上传发票":"关联附件";
  const metaLine=el("div","ic-summary-line");
  metaLine.append(el("span","iv-pill iv-pill-accent",modeBadge),el("strong","",data.filename||""));
  meta.append(metaLine,el("small","iv-note","所在目录："+(data.folder?.path||"")));
  body.append(meta);

  if(data.mode==="ocr_invoice"){
   titleEl.textContent="修改发票信息";
   const pageStates=data.pages.map(p=>({
    ...p,
    origFields:{...p.fields},
    fields:{...p.fields},
    values:{...p.values}
   }));
   let activeIdx=Math.max(0,pageStates.findIndex(p=>p.id===data.active_page_id));
   const coreVerify=new Set(data.core_verify_fields||["type","code","number","date","total","net","check","buyer_tax","seller_tax"]);

   const pageTabs=el("div","ic-page-tabs");
   const editorHost=el("div","ic-page-host");
   const warnBanner=el("div","ic-warn-banner");warnBanner.hidden=true;
   if(pageStates.length>1)body.append(pageTabs);
   body.append(editorHost,warnBanner);

   function isPageDirty(ps){
    return Object.keys(labels).some(k=>(ps.fields[k]||"")!==(ps.origFields[k]||""))||
     (rule?.fields||[]).some(f=>(ps.values[f.key]||"")!==(data.pages.find(x=>x.id===ps.id)?.values?.[f.key]||""));
   }
   function syncVerifiedWarning(){
    const affected=pageStates.filter(ps=>ps.is_verified&&[...coreVerify].some(k=>(ps.fields[k]||"")!==(ps.origFields[k]||"")));
    warnBanner.hidden=!affected.length;
    if(affected.length){
     warnBanner.textContent="提示：已变更核心验真字段，保存后将自动清空第 "+affected.map(x=>x.page).join("、")+" 页的「已验真」状态。如需重新查验，请勾选下方「保存后立即重新验真」。";
    }
   }
   function renderTabs(){
    if(pageStates.length<=1)return;
    pageTabs.replaceChildren();
    pageStates.forEach((ps,idx)=>{
     const b=el("button","ic-page-tab"+(idx===activeIdx?" is-active":"")+(isPageDirty(ps)?" is-dirty":""));
     b.type="button";
     b.append(el("span","","第 "+ps.page+" 页"),el("small","",ps.kind==="attachment"?"附件":ps.state_label));
     b.onclick=()=>{activeIdx=idx;renderTabs();renderActivePage()};
     pageTabs.append(b);
    });
   }
   function renderActivePage(){
    const ps=pageStates[activeIdx];
    editorHost.replaceChildren();
    if(ps.kind!=="invoice"){
     editorHost.append(el("p","iv-note","第 "+ps.page+" 页为非发票页面，无需编辑票面字段。"));
     return;
    }
    const layout=el("div",data.can_preview&&ps.preview_url?"iv-grid ic-split-preview":"");
    if(data.can_preview&&ps.preview_url){
     const img=el("img","iv-preview");img.src=ps.preview_url;img.alt="第 "+ps.page+" 页原件预览";
     img.onclick=()=>img.classList.toggle("zoomed");
     const pBox=el("div","iv-box");pBox.append(img);
     layout.append(pBox);
    }
    const formStack=el("div","ic-form-stack");
    const statusLine=el("div","ic-page-status");
    statusLine.append(
     el("span","iv-pill",ps.state_label),
     el("span","iv-pill "+(ps.is_verified?"iv-pill-ok":""),ps.is_verified?"已验真":"未验真"),
     ps.reason?el("small","iv-note",ps.reason):""
    );
    formStack.append(statusLine);

    const pinnedBox=el("div","ic-pinned-box");
    pinnedBox.append(el("strong","ic-box-title","核心票面信息与目录命名字段"));
    const pinnedGrid=el("div","iv-fields iv-fields-2col");
    const namePreview=el("div","ic-name-preview");
    const namePreviewVal=el("strong","");
    namePreview.append(el("span","","保存后文件名预览："),namePreviewVal);

    function syncMappedValues(){
     if(rule){
      for(const f of rule.fields){
       const target=mapping[f.key];
       if(target&&Object.prototype.hasOwnProperty.call(labels,target)&&ps.fields[target]){
        ps.values[f.key]=ps.fields[target];
       }
      }
     }
     namePreviewVal.textContent=pageStates.length===1?previewFilename(rule,data.filename,ps.values,false,""):(data.filename+"（多页按汇总模板自动更新）");
     syncVerifiedWarning();
     renderTabs();
    }

    for(const k of topKeys){
     const inp=makeField(pinnedGrid,k==="total"?"金额（价税合计）":(labels[k]||k),ps.fields[k]||"",{req:true,placeholder:k==="date"?"YYYYMMDD":""});
     inp.dataset.invoiceField=k;
     inp.oninput=()=>{ps.fields[k]=inp.value;syncMappedValues()};
    }
    // Show directory naming rule fields not already bound to the 3 pinned fields
    const extraRuleInputs={};
    if(rule){
     for(const f of rule.fields){
      const target=mapping[f.key];
      if(topKeys.includes(target))continue;
      const val=target&&Object.prototype.hasOwnProperty.call(labels,target)?(ps.fields[target]||ps.values[f.key]||""):(ps.values[f.key]||"");
      const inp=makeField(pinnedGrid,"目录规则 · "+f.label,val,{req:!!f.required});
      inp.dataset.ruleField=f.key;
      inp.oninput=()=>{
       ps.values[f.key]=inp.value;
       if(target&&Object.prototype.hasOwnProperty.call(labels,target)&&moreInputs[target]){
        ps.fields[target]=inp.value;moreInputs[target].value=inp.value;
       }
       syncMappedValues();
      };
      extraRuleInputs[f.key]=inp;
     }
    }
    pinnedBox.append(pinnedGrid,namePreview);
    formStack.append(pinnedBox);

    const moreDetails=el("details","ic-more-fields");
    moreDetails.append(el("summary","","展开编辑完整票面字段（票种、发票代码、校验码、不含税金额、税额、购销方等）"));
    const moreGrid=el("div","iv-fields iv-fields-2col");
    const moreInputs={};
    for(const k of moreKeys){
     const inp=makeField(moreGrid,labels[k]||k,ps.fields[k]||"",{
      choices:k==="type"?data.types:null,
      full:fullWidth.has(k)
     });
     inp.dataset.invoiceField=k;
     const onChg=()=>{
      ps.fields[k]=inp.value;
      if(rule){
       for(const f of rule.fields){
        if(mapping[f.key]===k&&extraRuleInputs[f.key]){
         ps.values[f.key]=inp.value;extraRuleInputs[f.key].value=inp.value;
        }
       }
      }
      syncMappedValues();
     };
     inp.oninput=onChg;if(k==="type")inp.onchange=onChg;
     moreInputs[k]=inp;
    }
    moreDetails.append(moreGrid);
    formStack.append(moreDetails);
    layout.append(formStack);
    editorHost.append(layout);
    syncMappedValues();
   }

   renderTabs();
   renderActivePage();

   const optsBox=el("div","ic-options");
   let syncAttCheck=null,reverifyCheck=null;
   const linked=data.linked_attachments||[];
   if(linked.length){
    const lbl=el("label","ic-check-row");
    syncAttCheck=el("input");syncAttCheck.type="checkbox";syncAttCheck.checked=true;
    const sample=linked.slice(0,2).map(a=>a.filename).join("、")+(linked.length>2?" 等 "+linked.length+" 份":"");
    lbl.append(syncAttCheck,el("span","","同步更新关联附件的关联票号与文件名（"+sample+"）"));
    optsBox.append(lbl);
   }
   if(pageStates.some(p=>p.can_reverify)){
    const lbl=el("label","ic-check-row");
    reverifyCheck=el("input");reverifyCheck.type="checkbox";reverifyCheck.checked=false;
    lbl.append(reverifyCheck,el("span","","保存后立即重新验真（将调用百度验真接口，可能产生费用，默认不勾选）"));
    optsBox.append(lbl);
   }
   if(optsBox.childElementCount)body.append(optsBox);

   const reasonGroup=el("label","iv-field iv-field-full ic-reason-field");
   reasonGroup.append(el("span","","修改原因（选填）"));
   const reasonInput=el("input");reasonInput.type="text";reasonInput.maxLength=200;
   reasonInput.placeholder="选填，将记录到审计日志与发票处理历史";
   reasonGroup.append(reasonInput);
   body.append(reasonGroup);

   const footer=el("div","iv-modal-footer");
   const cancelBtn=el("button","iv-btn","取消");cancelBtn.type="button";cancelBtn.onclick=()=>dlg.close();
   const saveBtn=el("button","iv-btn iv-main","保存修改");saveBtn.type="button";
   footer.append(el("span","iv-footer-hint","修改票号或代码将自动按目录查重范围查重，撞号将拦截保存。"),(() => {const r=el("div","iv-row");r.append(cancelBtn,saveBtn);return r})());
   body.append(footer);

   saveBtn.onclick=async()=>{
    alert.textContent="";saveBtn.disabled=true;saveBtn.textContent="保存中…";
    try{
     const res=await api.request("/api/invoices/correct_save/",{method:"POST",data:{
      mode:"ocr_invoice",
      doc_id:data.doc_id,
      pages:pageStates.filter(p=>p.kind==="invoice").map(p=>({id:p.id,fields:p.fields,values:p.values})),
      sync_attachments:syncAttCheck?syncAttCheck.checked:true,
      reverify:reverifyCheck?reverifyCheck.checked:false,
      reason:reasonInput.value.trim()
     },signal:controller.signal});
     if(!dlg.open)return;
     dlg.close();
     win.dispatchEvent(new win.Event("cabin-review-changed"));
     if(options.onSaved)await options.onSaved(res);
    }catch(err){
     if(!dlg.open)return;
     if(/未税|不含税|税额|代码|校验码|票种/.test(err.message||""))dlg.querySelectorAll(".ic-more-fields").forEach(d=>{d.open=true});
     alert.textContent=err.message||"保存失败";
     alert.scrollIntoView({block:"nearest"});
     saveBtn.disabled=false;saveBtn.textContent="保存修改";
    }
   };
   return;
  }

  if(data.mode==="manual_invoice"){
   titleEl.textContent="修改发票信息（手动上传）";
   const invFields={...(data.fields||{})};
   const ruleValues={...(data.values||{})};
   const pinnedBox=el("div","ic-pinned-box");
   pinnedBox.append(el("strong","ic-box-title","核心票面信息与目录命名字段"));
   const pinnedGrid=el("div","iv-fields iv-fields-2col");
   const namePreview=el("div","ic-name-preview");
   const namePreviewVal=el("strong","");
   namePreview.append(el("span","","保存后文件名预览："),namePreviewVal);
   const extraRuleInputs={};
   const moreInputs={};

   function syncManual(){
    if(rule){
     for(const f of rule.fields){
      const target=mapping[f.key];
      if(target&&Object.prototype.hasOwnProperty.call(labels,target)&&invFields[target]){
       ruleValues[f.key]=invFields[target];
      }
     }
    }
    namePreviewVal.textContent=previewFilename(rule,data.filename,ruleValues,false,"");
   }

   for(const k of topKeys){
    const mappedRule=rule?.fields?.find(f=>mapping[f.key]===k);
    const inp=makeField(pinnedGrid,k==="total"?"金额（价税合计）":(labels[k]||k),invFields[k]||"",{
     req:!!mappedRule?.required,
     placeholder:k==="date"?"YYYYMMDD":k==="total"?"例如 1280.50":""
    });
    inp.dataset.invoiceField=k;
    inp.oninput=()=>{invFields[k]=inp.value;syncManual()};
   }
   if(rule){
    for(const f of rule.fields){
     const target=mapping[f.key];
     if(topKeys.includes(target))continue;
     const val=target&&Object.prototype.hasOwnProperty.call(labels,target)?(invFields[target]||ruleValues[f.key]||""):(ruleValues[f.key]||"");
     const inp=makeField(pinnedGrid,"目录规则 · "+f.label,val,{req:!!f.required});
     inp.dataset.ruleField=f.key;
     inp.oninput=()=>{
      ruleValues[f.key]=inp.value;
      if(target&&Object.prototype.hasOwnProperty.call(labels,target)&&moreInputs[target]){
       invFields[target]=inp.value;moreInputs[target].value=inp.value;
      }
      syncManual();
     };
     extraRuleInputs[f.key]=inp;
    }
   }
   pinnedBox.append(pinnedGrid,namePreview,el("p","iv-note","修正后的金额与票面字段会一并保存在快照中（即使目录命名规则不含金额），供 Excel 批量导出与附件金额匹配读取。"));
   body.append(pinnedBox);

   const moreDetails=el("details","ic-more-fields");
   moreDetails.append(el("summary","","展开补填其他票面字段（票种、发票代码、校验码、不含税金额、税额、购销方等）"));
   const moreGrid=el("div","iv-fields iv-fields-2col");
   for(const k of moreKeys){
    const inp=makeField(moreGrid,labels[k]||k,invFields[k]||"",{
     choices:k==="type"?data.types:null,
     emptyLabel:k==="type"?"未选择":undefined,
     full:fullWidth.has(k)
    });
    inp.dataset.invoiceField=k;
    const onChg=()=>{
     invFields[k]=inp.value;
     if(rule){
      for(const f of rule.fields){
       if(mapping[f.key]===k&&extraRuleInputs[f.key]){
        ruleValues[f.key]=inp.value;extraRuleInputs[f.key].value=inp.value;
       }
      }
     }
     syncManual();
    };
    inp.oninput=onChg;if(k==="type")inp.onchange=onChg;
    moreInputs[k]=inp;
   }
   moreDetails.append(moreGrid);
   body.append(moreDetails);
   syncManual();

   let syncAttCheck=null;
   const linked=data.linked_attachments||[];
   if(linked.length){
    const optsBox=el("div","ic-options");
    const lbl=el("label","ic-check-row");
    syncAttCheck=el("input");syncAttCheck.type="checkbox";syncAttCheck.checked=true;
    const sample=linked.slice(0,2).map(a=>a.filename).join("、")+(linked.length>2?" 等 "+linked.length+" 份":"");
    lbl.append(syncAttCheck,el("span","","同步更新关联附件的关联票号与文件名（"+sample+"）"));
    optsBox.append(lbl);
    body.append(optsBox);
   }

   const reasonGroup=el("label","iv-field iv-field-full ic-reason-field");
   reasonGroup.append(el("span","","修改原因（选填）"));
   const reasonInput=el("input");reasonInput.type="text";reasonInput.maxLength=200;
   reasonInput.placeholder="选填，将记录到站点审计日志";
   reasonGroup.append(reasonInput);
   body.append(reasonGroup);

   const footer=el("div","iv-modal-footer");
   const cancelBtn=el("button","iv-btn","取消");cancelBtn.type="button";cancelBtn.onclick=()=>dlg.close();
   const saveBtn=el("button","iv-btn iv-main","保存修改");saveBtn.type="button";
   footer.append(el("span","iv-footer-hint","将按当前目录命名规则重命名文件并写回快照。"),(() => {const r=el("div","iv-row");r.append(cancelBtn,saveBtn);return r})());
   body.append(footer);

   saveBtn.onclick=async()=>{
    alert.textContent="";saveBtn.disabled=true;saveBtn.textContent="保存中…";
    try{
     const res=await api.request("/api/invoices/correct_save/",{method:"POST",data:{
      mode:"manual_invoice",
      target_type:data.target_type,
      target_id:data.target_id,
      fields:invFields,
      values:ruleValues,
      sync_attachments:syncAttCheck?syncAttCheck.checked:true,
      reason:reasonInput.value.trim()
     },signal:controller.signal});
     if(!dlg.open)return;
     dlg.close();
     win.dispatchEvent(new win.Event("cabin-review-changed"));
     if(options.onSaved)await options.onSaved(res);
    }catch(err){
     if(!dlg.open)return;
     if(/未税|不含税|税额|代码|校验码|票种/.test(err.message||""))dlg.querySelectorAll(".ic-more-fields").forEach(d=>{d.open=true});
     alert.textContent=err.message||"保存失败";
     alert.scrollIntoView({block:"nearest"});
     saveBtn.disabled=false;saveBtn.textContent="保存修改";
    }
   };
   return;
  }

  // mode === 'attachment'
  titleEl.textContent="修改关联附件信息";
  const attValues={...(data.values||{})};
  const layout=el("div",data.can_preview&&data.preview_url?"iv-grid ic-split-preview":"");
  if(data.can_preview&&data.preview_url){
   const img=el("img","iv-preview");img.src=data.preview_url;img.alt="附件预览";
   img.onclick=()=>img.classList.toggle("zoomed");
   const pBox=el("div","iv-box");pBox.append(img);
   layout.append(pBox);
  }
  const formStack=el("div","ic-form-stack");
  const pinnedBox=el("div","ic-pinned-box");
  pinnedBox.append(el("strong","ic-box-title","附件识别与关联信息"));
  const grid=el("div","iv-fields iv-fields-2col");
  const amtInput=makeField(grid,"识别金额",data.amount||"",{placeholder:"例如 154.70"});
  const dateInput=makeField(grid,"识别日期",data.date||"",{placeholder:"YYYYMMDD"});
  const tagInput=makeField(grid,"附件后缀标签",data.tag||"",{placeholder:"留空默认「行程单」"});
  const invChoices={};
  for(const inv of (data.folder_invoices||[])){
   invChoices[inv.id]=(inv.filename||inv.number)+" · 票号 "+(inv.number||"无")+" · ¥"+(inv.total||"—")+(inv.seller?" · "+inv.seller:"");
  }
  const invSelect=makeField(grid,"关联同目录主发票",data.matched_invoice_id||"",{choices:invChoices,emptyLabel:"不关联发票（作为独立附件）",full:true});
  const ruleInputs={};
  if(rule){
   for(const f of rule.fields){
    const inp=makeField(grid,"目录规则 · "+f.label,attValues[f.key]||"",{req:!!f.required});
    inp.dataset.ruleField=f.key;
    inp.oninput=()=>{attValues[f.key]=inp.value;syncAttPreview()};
    ruleInputs[f.key]=inp;
   }
  }
  const namePreview=el("div","ic-name-preview");
  const namePreviewVal=el("strong","");
  namePreview.append(el("span","","保存后附件文件名预览："),namePreviewVal);
  function syncAttPreview(){
   namePreviewVal.textContent=previewFilename(rule,data.filename,attValues,true,tagInput.value);
  }
  tagInput.oninput=syncAttPreview;
  invSelect.onchange=()=>{
   const inv=(data.folder_invoices||[]).find(x=>x.id===invSelect.value);
   if(inv&&rule){
    for(const f of rule.fields){
     const target=mapping[f.key]||"common";
     let val="";
     if(target!=="common"&&target!=="page"&&inv.fields&&inv.fields[target])val=String(inv.fields[target]);
     else if(inv.values&&inv.values[f.key])val=String(inv.values[f.key]);
     else if(target==="number"&&inv.number)val=inv.number;
     else if(target==="date"&&inv.date)val=inv.date;
     else if(target==="total"&&inv.total)val=inv.total;
     if(val){
      attValues[f.key]=val;
      if(ruleInputs[f.key])ruleInputs[f.key].value=val;
     }
    }
   }
   syncAttPreview();
  };
  pinnedBox.append(grid,namePreview);
  formStack.append(pinnedBox);
  layout.append(formStack);
  body.append(layout);
  syncAttPreview();

  const reasonGroup=el("label","iv-field iv-field-full ic-reason-field");
  reasonGroup.append(el("span","","修改原因（选填）"));
  const reasonInput=el("input");reasonInput.type="text";reasonInput.maxLength=200;
  reasonInput.placeholder="选填，将记录到审计日志与附件处理历史";
  reasonGroup.append(reasonInput);
  body.append(reasonGroup);

  const footer=el("div","iv-modal-footer");
  const cancelBtn=el("button","iv-btn","取消");cancelBtn.type="button";cancelBtn.onclick=()=>dlg.close();
  const saveBtn=el("button","iv-btn iv-main","保存修改");saveBtn.type="button";
  footer.append(el("span","iv-footer-hint","切换关联主发票将自动同步规则字段并重命名附件文件。"),(() => {const r=el("div","iv-row");r.append(cancelBtn,saveBtn);return r})());
  body.append(footer);

  saveBtn.onclick=async()=>{
   alert.textContent="";saveBtn.disabled=true;saveBtn.textContent="保存中…";
   try{
    const res=await api.request("/api/invoices/correct_save/",{method:"POST",data:{
     mode:"attachment",
     record_id:data.record_id,
     amount:amtInput.value.trim(),
     date:dateInput.value.trim(),
     tag:tagInput.value.trim(),
     matched_invoice_id:invSelect.value,
     values:attValues,
     reason:reasonInput.value.trim()
    },signal:controller.signal});
    if(!dlg.open)return;
    dlg.close();
    win.dispatchEvent(new win.Event("cabin-review-changed"));
    if(options.onSaved)await options.onSaved(res);
   }catch(err){
    if(!dlg.open)return;
    alert.textContent=err.message||"保存失败";
    alert.scrollIntoView({block:"nearest"});
    saveBtn.disabled=false;saveBtn.textContent="保存修改";
   }
  };
 }

 load();
}
