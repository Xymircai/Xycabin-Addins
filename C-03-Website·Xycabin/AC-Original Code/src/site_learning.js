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

function createCabinLearning(doc,win,api,openLogin,motion,T,resourceDownload,onResourceChange,transfers,access){
 "use strict";
 var $=function(id){return doc.getElementById("learning-"+id)},
     list=$("list"), search=$("search"), input=$("files"), status=$("status"),
     editor=$("edit"), editForm=$("edit-form"), name=$("name"), preview=$("preview"),
     endpoint="/api/learning/", library="learning", libraryTitle=T.nav_learning, userId=null, isAdmin=false, folder="", page=1, active=false,
     libraryRoute="#learning", busy=false, uploading=false, ready=false, revision=0, getTicket=0, searchTimer, editing;
 var groupAdd=$("group-add"), groupValue=$("group-value"), groupPanel=$("group-panel"), groupToggle=$("group-toggle"),
     grouping=[], groupOrders=new Map(), chosenGroup=null, librarySettings=new Map(),
     sortKey="index", direction="asc", headings=new Map(),
     columns=[["index","索引号"],["name","名称"],["modified","修改时间"],["type","文件类型"],["size","文件大小"],["owner","上传人"]];
 var groupNames=new Map(columns), resourceGroup=$("resource-group"), resourceGroupNames=new Map();
 resourceGroup.addEventListener("change",function(){load(1)});
 var selection=createCabinBatchSelection(doc,"批量删除",trashSelected,{canManage:function(item){return item.can_manage},download:downloadSelected});
 var uploadDialog=$("upload-dialog"), uploadForm=$("upload-form"), selectedUploads=[], uploadRules=null,
     activeRule=null, directPublish=false, availableRules=[], renameRuleEditor=null;
 var drag=null, dragDestination=null, dragFeedback=$("drag-feedback"), dragFrame=0, pendingMove=null;
 $("list-controls").append(selection.element);
 let readController=null,writeTicket=0,pendingReload=false,reloadFrame=0;
 function hasOpenModal(){
  if(!doc.querySelectorAll)return false;
  return Array.from(doc.querySelectorAll("dialog")).some(function(dlg){return !!dlg.open});
 }
 function settleAfterModal(){
  clearTransient();
  [doc.body,$("workspace"),$("listing"),list].forEach(function(el){
   if(el&&el.inert)el.inert=false;
  });
 }
 function flushReload(){
  if(!pendingReload||!active||!userId||hasOpenModal())return;
  pendingReload=false;
  if(reloadFrame)win.cancelAnimationFrame(reloadFrame);
  reloadFrame=win.requestAnimationFrame(function(){
   reloadFrame=0;
   if(!active||!userId||hasOpenModal()){pendingReload=true;return}
   settleAfterModal();
   load(page);
  });
 }
 function requestReload(){
  if(!active||!userId)return;
  pendingReload=true;
  if(!hasOpenModal())flushReload();
 }
 const bills=cabinInvoiceDesk(doc,win,api).setup(selection.element,$("list-controls"),requestReload,(files)=>showUploads(files,true));
 win.addEventListener("cabin-invoice-policy",requestReload);
 win.addEventListener("cabin-modal-closed",function(){
  if(!hasOpenModal()){settleAfterModal();flushReload()}
 });
 [editor,preview,uploadDialog].forEach(function(dlg){
  dlg.addEventListener("close",function(){
   if(!hasOpenModal()){settleAfterModal();flushReload()}
  });
 });
 function startWrite(){
  const id=++writeTicket;
  busy=true;buttons();
  return function(){
   if(id!==writeTicket)return;
   writeTicket++;busy=false;buttons();
  };
 }
 function clearTransient(){
  clearDrag();$("workspace").classList.remove("learning-file-drag");
 }
 win.addEventListener("blur",clearTransient);
 win.addEventListener("dragend",clearTransient);
 doc.addEventListener("visibilitychange",()=>{if(doc.hidden)clearTransient()});

 doc.body.append(dragFeedback);

 function node(tag,text,cls){
  var element=doc.createElement(tag);
  if(text)element.textContent=text;
  if(cls)element.className=cls;
  return element;
 }
 function route(id){return libraryRoute+(id?"/"+id:"")}
 function link(text,href,cls){var a=node("a",text,cls);a.href=href;return a}
 function action(text,run,cls){
  var control=node("button",text,cls||"text-link learning-link");
  control.type="button";
  control.addEventListener("click",run);
  return control;
 }
 var fileFamilies=new Map();
 var fileSymbols={
  folder:"M2.5 18.5V6a1 1 0 0 1 1-1H9l2 2h9.5a1 1 0 0 1 1 1v10.5a1 1 0 0 1-1 1h-17a1 1 0 0 1-1-1Z",
  document:"M8 10h2m-2 4h8m-8 3h8", sheet:"M8 11h8v6H8zM8 14h8m-4-3v6",
  pdf:"M8 17c4-4 5-8 3-8s-1 5 4 6c3 1 3-1 1-1-3-1-8 1-8 3Z",
  slides:"M8 10h8v6H8zM10 18h4", image:"m8 17 3-4 2 2 2-2 2 4H8Zm6-6h.01",
  video:"M9 10v7l6-3.5L9 10Z", audio:"M11 17v-6l5-1v6m-5 1a1.5 1.5 0 1 1-3 0 1.5 1.5 0 0 1 3 0Zm5-1a1.5 1.5 0 1 1-3 0 1.5 1.5 0 0 1 3 0Z",
  archive:"M11 10h2m-3 2h2m-1 2h2m-3 2h2m0 0v2",
  code:"m10 11-2.5 3 2.5 3m4-6 2.5 3-2.5 3", data:"M8 12c0-2 8-2 8 0v4c0 2-8 2-8 0Zm0 0c0 2 8 2 8 0",
  app:"M8 11h8v7H8zm0 2h8m-5 2 1 1 1-1", book:"M9 10v7m0-7h3l1 1 1-1h2v7h-2l-1 1-1-1H9",
  font:"m8 18 4-8 4 8m-6.5-3h5", design:"M8 16l4-6 4 6Zm1 2h6", file:"M8 14h8m-8 3h5"
 };
 [
  ["document","doc docx docm dotx rtf odt wps pages txt md log"],
  ["sheet","xls xlsx xlsm xlsb et ods csv tsv numbers"],
  ["pdf","pdf"],["slides","ppt pptx pptm dps odp key"],
  ["image","jpg jpeg png webp gif heic heif svg bmp tif tiff avif ico raw dng"],
  ["video","mp4 mov webm avi mkv m4v wmv mpeg mpg"],["audio","mp3 wav m4a flac ogg aac opus wma"],
  ["archive","zip rar 7z tar gz tgz bz2 xz zst cab"],["code","js ts jsx tsx py java c cpp h cs go rs css html htm xhtml xml json yaml yml toml sh bat ps1"],
  ["data","sql db sqlite sqlite3 mdb accdb parquet dbf"],["app","exe msi apk appx msix dmg pkg deb rpm appimage iso bin"],
  ["book","epub mobi azw azw3 chm"],["font","otf ttf woff woff2"],["design","psd ai eps fig dwg dxf blend stl obj sketch"]
 ].forEach(function(entry){entry[1].split(" ").forEach(function(ext){fileFamilies.set(ext,entry[0])})});
 function fileIcon(item){
  var family=item.kind==="folder"?"folder":fileFamilies.get((item.file_type||"").toLowerCase())||"file",
      frame=node("span","","learning-glyph glyph-"+family),
      svg=doc.createElementNS("http://www.w3.org/2000/svg","svg");
  svg.setAttribute("viewBox","0 0 24 24");svg.setAttribute("fill","none");
  svg.setAttribute("stroke","currentColor");svg.setAttribute("stroke-width","1.4");
  svg.setAttribute("stroke-linecap","round");svg.setAttribute("stroke-linejoin","round");
  function draw(data){var p=doc.createElementNS(svg.namespaceURI,"path");p.setAttribute("d",data);svg.append(p)}
  if(family!=="folder")draw("M6 3h8l5 5v12a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1Zm8 0v5h5");
  draw(fileSymbols[family]);frame.setAttribute("aria-hidden","true");frame.append(svg);
  return frame;
 }
 function option(value,label){
  var entry=node("option",label);entry.value=value;return entry;
 }
 function setSortIndicator(){
  headings.forEach(function(entry,key){
   var active=key===sortKey;
   entry.cell.setAttribute("aria-sort",active?(direction==="asc"?"ascending":"descending"):"none");
   entry.mark.textContent=active?(direction==="asc"?"↑":"↓"):"↕";
  });
 }
 var selectColumn=node("th","","learning-select-col");
 selectColumn.scope="col";selectColumn.setAttribute("aria-label","选择");$("columns").append(selectColumn);
 columns.forEach(function(column){
  var key=column[0],cell=node("th"),mark=node("span","","learning-sort-mark"),
      trigger=action(column[1],function(){
       direction=sortKey===key?(direction==="asc"?"desc":"asc"):key==="modified"?"desc":"asc";
       sortKey=key;setSortIndicator();load(1);
      },"learning-sort");
  cell.scope="col";cell.className="learning-col-"+key;mark.setAttribute("aria-hidden","true");
  trigger.append(mark);cell.append(trigger);headings.set(key,{cell:cell,mark:mark});
  $("columns").append(cell);
 });
 var operations=node("th","操作");operations.scope="col";$("columns").append(operations);
 setSortIndicator();
 function groupLabel(field,key){
  if(field==="size")return {"0":"文件夹","1":"小于 1 MB","2":"1 MB 至 100 MB 以下",
   "3":"100 MB 至 1 GB 以下","4":"1 GB 及以上","5":"大小未记录"}[key];
  if(field==="index"&&!key)return "未填写索引号";
  return key||"未分类";
 }
 function groupDirection(key){return groupOrders.get(key)||(key==="modified"?"desc":"asc")}
 function renderGrouping(){
  var fields=$("group-fields");
  fields.replaceChildren();
  grouping.forEach(function(key,index){
   var entry=node("li","","learning-group-field"), label=groupNames.get(key), picker=node("select"),
       directionControls=node("div","","learning-group-direction");
   picker.setAttribute("aria-label","第 "+(index+1)+" 级分组字段");
   columns.forEach(function(column){
    if(column[0]===key||!grouping.includes(column[0]))picker.append(option(column[0],column[1]));
   });
   picker.value=key;
   picker.addEventListener("change",function(){
    groupOrders.delete(key);grouping[index]=picker.value;groupingChanged();
   });
   directionControls.setAttribute("role","group");directionControls.setAttribute("aria-label",label+"分组顺序");
   [["asc","正序"],["desc","倒序"]].forEach(function(choice){
    var button=action(choice[1],function(){
     if(groupDirection(key)===choice[0])return;
     groupOrders.set(key,choice[0]);
     directionControls.querySelector('[aria-pressed="true"]').setAttribute("aria-pressed","false");
     button.setAttribute("aria-pressed","true");
     load(1);
    },"learning-group-order");
    button.setAttribute("aria-pressed",String(groupDirection(key)===choice[0]));directionControls.append(button);
   });
   var up=action("↑",function(){
    [grouping[index-1],grouping[index]]=[grouping[index],grouping[index-1]];
    groupingChanged();
   },"button btn sm"),remove=action("×",function(){
    grouping.splice(index,1);groupOrders.delete(key);groupingChanged();
   },"button btn sm");
   up.disabled=index===0;up.setAttribute("aria-label","上移 "+label);up.title="上移";
   remove.setAttribute("aria-label","移除 "+label);remove.title="移除";
   entry.append(picker,directionControls,up,remove);fields.append(entry);
  });
  var placeholder=option("","请选择分组条件");
  placeholder.disabled=placeholder.hidden=placeholder.selected=true;
  groupAdd.replaceChildren(placeholder);
  columns.filter(function(column){return !grouping.includes(column[0])}).forEach(function(column){
   groupAdd.append(option(column[0],column[1]));
  });
  groupAdd.disabled=grouping.length===columns.length;
  $("group-clear").hidden=!grouping.length;
  groupToggle.textContent=grouping.length?"分组（"+grouping.length+"）":"分组";
  $("group-menu").hidden=library!=="learning";
  $("group-filter").hidden=library!=="learning"||!grouping.length;
 }
 function groupingChanged(){
  chosenGroup=null;renderGrouping();
  if(!groupAdd.disabled)groupAdd.focus();
  else $("group-clear").focus();
  load(1);
 }
 function renderGroups(groups){
  var empty=option("","全部分组");
  groupValue.replaceChildren(empty);
  groups.forEach(function(item){groupValue.append(option(":"+item.group_key,groupLabel(grouping[0],item.group_key)+"（"+item.count+"）"))});
  groupValue.value=chosenGroup===null?"":":"+chosenGroup;
 }
 function closeGroupPanel(restoreFocus){
  if(groupPanel.hidden)return;
  groupPanel.hidden=true;groupToggle.setAttribute("aria-expanded","false");
  if(restoreFocus)groupToggle.focus({preventScroll:true});
 }
 groupToggle.addEventListener("click",function(){
  if(!groupPanel.hidden){closeGroupPanel(true);return}
  groupPanel.hidden=false;groupToggle.setAttribute("aria-expanded","true");
  (groupAdd.disabled?$("group-fields").querySelector("select"):groupAdd).focus({preventScroll:true});
 });
 doc.addEventListener("click",function(event){
  if(!$('group-menu').contains(event.target))closeGroupPanel(false);
 });
 doc.addEventListener("keydown",function(event){
  if(event.key==="Escape"&&!groupPanel.hidden){event.preventDefault();closeGroupPanel(true)}
 });
 groupAdd.addEventListener("change",function(){
  if(groupAdd.value){grouping.push(groupAdd.value);groupingChanged()}
 });
 $("group-clear").addEventListener("click",function(){grouping=[];groupOrders.clear();groupingChanged()});
 groupValue.addEventListener("change",function(){chosenGroup=groupValue.value?groupValue.value.slice(1):null;load(1)});
 renderGrouping();
 function tableMessage(message,cls){
  var row=node("tr"),cell=node("td",message,cls);cell.colSpan=columns.length+2;row.append(cell);
  return row;
 }
 function notice(value,error){
  status.textContent=value;
  status.hidden=!value;
  status.classList.toggle("submission-error",!!error);
 }
 function editError(value){$("edit-error").textContent=value;$("edit-error").hidden=!value}
 function buttons(){
  $("new").hidden=library!=="learning"&&!isAdmin;
  $("new").disabled=!ready||busy;
  $("upload").disabled=!canUpload();
  $("edit-save").disabled=busy;
  $("edit-cancel").disabled=busy;
  selection.busy(!ready||busy);
  $("transfer").hidden=!pendingMove;
  $("transfer-apply").disabled=!pendingMove||!ready||busy||folder===pendingMove.id||folder===pendingMove.parent;
 }
 function clearDrag(){
  if(dragFrame)win.cancelAnimationFrame(dragFrame);
  dragFrame=0;
  if(drag?.started)drag.source.classList.remove("learning-drag-source");
  if(dragDestination)dragDestination.classList.remove("learning-drop-target");
  drag=dragDestination=null;
  doc.documentElement.classList.remove("learning-drag-active");
  dragFeedback.hidden=true;dragFeedback.removeAttribute("data-valid");
 }
 async function move(item,destination){
  if(!ready||busy||item.id===destination||item.parent===destination)return;
  var stamp=revision;
  const release=startWrite();
  try{
   await api.request(endpoint+item.id+"/move/",{method:"POST",data:{parent:destination}});
   if(stamp===revision){
    pendingMove=null;notice("已移动 "+item.name);release();await load(page);
   }
  }catch(error){if(stamp===revision)notice(error.message,true)}
  finally{release()}
 }
 function dropTarget(element,destination,label){
  element.dataset.learningDropTarget=destination;
  element.dataset.learningDropLabel=label;
 }
 function destinationAt(x,y){
  var target=doc.elementFromPoint(x,y)?.closest("[data-learning-drop-target]");
  if(!target||!target.isConnected||busy||target.dataset.learningDropTarget===drag.item.id||target.dataset.learningDropTarget===drag.item.parent)return null;
  return target;
 }
 function showDragDestination(target,x,y){
  if(target!==dragDestination){
   if(dragDestination)dragDestination.classList.remove("learning-drop-target");
   dragDestination=target;
   if(target)target.classList.add("learning-drop-target");
  }
  var label=target?"移到 "+target.dataset.learningDropLabel:drag.item.name;
  if(dragFeedback.textContent!==label)dragFeedback.textContent=label;
  dragFeedback.toggleAttribute("data-valid",!!target);dragFeedback.hidden=false;
  var width=dragFeedback.offsetWidth,height=dragFeedback.offsetHeight;
  dragFeedback.style.left=Math.max(8,Math.min(x+16,win.innerWidth-width-8))+"px";
  dragFeedback.style.top=(y+height+14<=win.innerHeight?y+14:Math.max(8,y-height-12))+"px";
 }
 function dragScroll(){
  dragFrame=0;
  var x=drag.x,y=drag.y,top=doc.querySelector(".top").getBoundingClientRect().bottom,
      amount=y<top+32?-12:y>win.innerHeight-32?12:0;
  if(!amount)return;
  var previous=win.scrollY;
  win.scrollBy({top:amount,behavior:"instant"});
  if(previous===win.scrollY)return;
  showDragDestination(destinationAt(x,y),x,y);
  dragFrame=win.requestAnimationFrame(dragScroll);
 }
 function beginDrag(event,item,row){
  if(event.button!==0||event.pointerType==="touch"||event.target.closest("a,button,input,textarea,select,.learning-row-actions")||!ready||busy)return;
  drag={item:item,source:row,pointer:event.pointerId,x:event.clientX,y:event.clientY,started:false};
 }
 doc.addEventListener("pointermove",function(event){
  if(!drag||event.pointerId!==drag.pointer)return;
  if(!(event.buttons&1)||!drag.source.isConnected){clearDrag();return}
  var x=event.clientX,y=event.clientY;
  if(!drag.started){
   if(Math.hypot(x-drag.x,y-drag.y)<6)return;
   drag.started=true;closeGroupPanel(false);
   drag.source.classList.add("learning-drag-source");
   doc.documentElement.classList.add("learning-drag-active");
   win.getSelection()?.removeAllRanges();
  }
  event.preventDefault();
  drag.x=x;drag.y=y;
  showDragDestination(destinationAt(x,y),x,y);
  if(!dragFrame)dragFrame=win.requestAnimationFrame(dragScroll);
 });
 doc.addEventListener("pointerup",function(event){
  if(!drag||event.pointerId!==drag.pointer)return;
  var started=drag.started,item=drag.item,target=started?destinationAt(event.clientX,event.clientY):null;
  clearDrag();
  if(!started)return;
  event.preventDefault();
  function suppressClick(click){click.preventDefault();click.stopImmediatePropagation()}
  doc.addEventListener("click",suppressClick,{once:true,capture:true});
  win.setTimeout(function(){doc.removeEventListener("click",suppressClick,true)},0);
  if(target)move(item,target.dataset.learningDropTarget);
 });
 doc.addEventListener("pointercancel",clearDrag);
 doc.addEventListener("keydown",function(event){if(event.key==="Escape")clearDrag()});
 win.addEventListener("blur",clearDrag);
 function breadcrumbs(path){
  var current=[{id:"",name:libraryTitle}].concat(path);
  $("up").hidden=!path.length;
  if(path.length){
   var parent=current[current.length-2];
   $("up").href=route(parent.id);dropTarget($("up"),parent.id,parent.name);
  }
  $("trail").replaceChildren();
  current.forEach(function(item,index){
   if(index){var slash=node("span","/","breadcrumb-separator");slash.setAttribute("aria-hidden","true");$("trail").append(slash)}
   if(index===current.length-1){
    var label=node("span",item.name,"breadcrumb-current");label.setAttribute("aria-current","location");$("trail").append(label);
   }else {
    var parentLink=link(item.name,route(item.id),"breadcrumb-link");
    dropTarget(parentLink,item.id,item.name);$("trail").append(parentLink);
   }
  });
 }
 function showPreview(item){
  var media=node(item.preview==="video"?"video":"img");
  media.src=item.resource?"/media/catalog/"+item.resource:"/media/learning/"+item.id;
  if(item.preview==="video"){media.controls=true;media.playsInline=true;media.preload="metadata";media.setAttribute("aria-label",item.name)}
  else media.alt=item.name;
  $("preview-title").textContent=item.name;
  $("preview-content").replaceChildren(media);
  preview.showModal();
 }
 function showEditor(item,deleting){
  if(busy||!ready)return;
  editing={item:item,remove:deleting};
  renameRuleEditor=null;
  var ruleRenameWrap=$("rename-rule-fields"),newRuleLabel=$("new-rule-label"),newRuleSelect=$("new-rule"),newRuleHint=$("new-rule-hint");
  ruleRenameWrap.replaceChildren();ruleRenameWrap.hidden=true;
  var useRuleRename=!!(item&&!deleting&&item.kind==="file"&&activeRule);
  $("edit-title").textContent=deleting?T.learning_delete_title:item?T.learning_rename:T.learning_new_folder;
  $("edit-prompt").textContent=deleting?T.learning_delete_prompt.replace("{name}",function(){return item.name}):"";
  $("edit-prompt").hidden=!deleting;
  name.maxLength=item?.kind==="file"&&library!=="learning"?100:160;
  $("name-label").hidden=deleting||useRuleRename;
  name.disabled=deleting||useRuleRename;
  name.value=item&&!deleting?item.name:"";
  $("new-index-label").hidden=!!item;
  $("new-index").disabled=!!item;
  $("new-index").value="";
  var showRuleSelect=!item&&!deleting&&isAdmin;
  newRuleLabel.hidden=!showRuleSelect;
  newRuleSelect.disabled=!showRuleSelect;
  newRuleHint.hidden=true;
  if(showRuleSelect){
   cabinRuleHelpers.populateSelect(doc,newRuleSelect,availableRules,activeRule,"inherit","");
   if(!availableRules.length){
    newRuleHint.textContent="可在「管理页面 → 资源与管理 → 规则文件夹」中新增命名规则模板。";
    newRuleHint.hidden=false;
   }
  }
  if(useRuleRename){
   renameRuleEditor=cabinRuleHelpers.buildFieldEditor(doc,activeRule,item.filename||item.name,null,function(){editError("")});
   ruleRenameWrap.append(renameRuleEditor.element);
   ruleRenameWrap.hidden=false;
  }
  $("edit-save").textContent=deleting?T.learning_delete:T.learning_save;
  editError("");
  editor.showModal();
  if(deleting)$("edit-cancel").focus();
  else if(useRuleRename){var firstInput=ruleRenameWrap.querySelector("input");if(firstInput){firstInput.focus();firstInput.select()}}
  else {name.focus();name.select()}
 }
 function indexCell(item,row){
  var cell=node("td","","learning-col-index");
  if(!item.can_manage){cell.textContent=item.index_number;return cell}
  var trigger=action(item.index_number,function(event){
   if(event.detail===0||event.pointerType==="touch")edit();
  },"learning-index-button");
  trigger.dataset.indexId=item.id;
  trigger.title=item.index_number?item.index_number+" · 双击编辑索引号":"双击编辑索引号";
  trigger.setAttribute("aria-label","编辑 "+item.name+" 的索引号"+(item.index_number?" "+item.index_number:"，未填写"));
  trigger.addEventListener("dblclick",edit);
  function edit(){
   if(busy||!ready||!trigger.isConnected)return;
   var field=node("input","","learning-index-input"),stamp=revision,done=false;
   field.type="text";field.maxLength=64;field.value=item.index_number;
   field.setAttribute("aria-label",trigger.getAttribute("aria-label"));
   cell.replaceChildren(field);field.focus();field.select();
   field.addEventListener("blur",function(){finish(true,false)});
   field.addEventListener("keydown",function(event){
    if(event.isComposing||(event.key!=="Escape"&&event.key!=="Enter"))return;
    event.preventDefault();finish(event.key==="Enter",true);
   });
   async function finish(save,focus){
    if(done)return;
    done=true;
    var value=field.value.trim();
    cell.replaceChildren(trigger);
    if(focus)trigger.focus({preventScroll:true});
    if(!save||stamp!==revision||!cell.isConnected||value===item.index_number)return;
    const release=startWrite();
    try{
     var result=await api.request(endpoint+item.id+"/",{method:"PATCH",data:{index_number:value}});
     if(stamp!==revision)return;
     if(grouping[0]==="index"&&chosenGroup===item.index_number)chosenGroup=result.item.index_number;
     notice("索引号已保存");
     release();await load(page);
     if(focus)list.querySelector('[data-index-id="'+item.id+'"]')?.focus({preventScroll:true});
    }catch(error){if(stamp===revision)notice(error.message,true)}
    finally{release()}
   }
  }
  cell.append(trigger);
  return cell;
 }
 function renderResourceGroups(groups){
  var selected=resourceGroup.value;
  resourceGroupNames=new Map((groups||[]).map(function(group){return [group.id,group.name]}));
  $("resource-group-filter").hidden=!resourceGroupNames.size;
  resourceGroup.replaceChildren(option("","全部"),option("ungrouped","未分组"));
  resourceGroupNames.forEach(function(label,id){resourceGroup.append(option(String(id),label))});
  if(Array.from(resourceGroup.options).some(function(choice){return choice.value===selected}))resourceGroup.value=selected;
 }
 function renderItems(data){
  var items=data.items, counts=new Map(), previousPath=[];
  (data.groups||[]).forEach(function(group){counts.set(JSON.stringify([group.group_key]),group.count)});
  (data.group_counts||[]).forEach(function(group){counts.set(JSON.stringify(group.path),group.count)});
  selection.reset();
  list.replaceChildren();
  items.forEach(function(item){
   var path=item.group_path||[], shared=0;
   while(shared<path.length&&path[shared]===previousPath[shared])shared++;
   for(var depth=shared;depth<path.length;depth++){
    var field=grouping[depth],count=counts.get(JSON.stringify(path.slice(0,depth+1)))??1,
        divider=node("tr"),cell=node("th","","learning-group-heading"),caption=node("span","","learning-group-caption");
    cell.colSpan=columns.length+2;cell.scope="row";
    cell.style.setProperty("--group-depth",depth);
    caption.append(node("span",groupNames.get(field),"learning-group-label"),node("span",groupLabel(field,path[depth])),
     node("span",count+" 条","learning-group-count"));
    cell.append(caption);divider.append(cell);list.append(divider);
   }
   previousPath=path;
   var isFolder=item.kind==="folder", row=node("tr"),
       select=node("td","","learning-select-col"), first=node("td"),main=node("div","","learning-table-name"),
       glyph=fileIcon(item),
       title=node("div"), nameLine=node("span","","file-name-line"),
       controls=node("div","","learning-row-actions"), actions=node("td"),
       modified=node("time",new Date(item.updated_at).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Shanghai"}));
   glyph.setAttribute("aria-hidden","true");
   modified.dateTime=item.updated_at;
   var catalog=library!=="learning";
   if(isFolder)nameLine.append(link(item.name,route(item.id),"learning-title-link"));
   else if(catalog){
    nameLine.append(link(item.name,"#guide/"+item.resource+"/overview","learning-title-link"));
    if(item.filename&&item.filename!==item.name)title.append(node("small",item.filename,"upload-hint"));
    if(resourceGroupNames.has(item.group))title.append(node("small",resourceGroupNames.get(item.group),"upload-hint"));
   }else nameLine.append(node("span",item.name));
   nameLine.append(cabinPolicyBadges(doc,item));title.prepend(nameLine);
   if(item.version||item.description){
    var details=[item.version&&"v"+item.version,item.description].filter(Boolean).join(" · ");
    title.append(node("small",details,"upload-hint learning-file-description"));
   }
   if(!isFolder&&item.review_status&&item.review_status!=="approved")title.append(node("small",item.review_label,"upload-hint"));
   if(!isFolder){
    if(item.preview)controls.append(action(T.learning_preview,function(event){
     access.authorize(item.resource?"resource":"learning",item.resource||item.id,item.name,event.currentTarget,function(){showPreview(item)});
    }));
    if(catalog){
     var download=resourceDownload(item.resource,item.name);
     if(download)controls.append(download);
    }else{
     var file=link(T.learning_download,"/downloads/learning/"+item.id,"text-link button-quiet");
     file.download=item.name;controls.append(file);
    }
   }
   if(item.can_manage){
    item.parent=folder;row.classList.add("learning-draggable");
    row.addEventListener("pointerdown",function(event){beginDrag(event,item,row)});
    row.addEventListener("dragstart",function(event){event.preventDefault()});
    controls.append(action("移动",function(){
     pendingMove=item;$("transfer-label").textContent="选择目标文件夹，将「"+item.name+"」移到此处";buttons();
    }),action(T.learning_rename,function(){showEditor(item,false)}),
                    action(T.learning_delete,function(){showEditor(item,true)},"text-link learning-link learning-delete"));
   }
   if(isFolder){
    dropTarget(row,item.id,item.name);
    controls.prepend(action("下载文件夹",function(event){downloadArchive([item],event.currentTarget)}));
   }
   select.append(bills.watch(item,selection.add(item)));
   main.append(glyph,title);first.append(main);actions.append(controls);
   var date=node("td","","learning-col-modified");date.append(modified);
   row.append(select,indexCell(item,row),first,date,node("td",item.file_type||"无扩展名"),
    node("td",cabinFolderSizeLabel(item),"learning-col-size"),node("td",item.owner||"未记录"));
   row.append(actions);
   list.append(row);
  });
  if(!items.length)list.append(tableMessage(search.value.trim()||chosenGroup!==null||resourceGroup.value?T.learning_no_match:T.learning_empty,"learning-empty"));
  if(list.inert)list.inert=false;
  motion.enter(list);
 }
 async function load(number){
  var ticket=++getTicket;
  readController?.abort();readController=new win.AbortController();
  clearDrag();
  var params=new win.URLSearchParams({page:number,q:search.value.trim(),sort:sortKey,direction:direction});
  if(folder)params.set("parent",folder);
  grouping.forEach(function(field){params.append("group",field);params.append("group_order",groupDirection(field))});
  if(chosenGroup!==null)params.set("group_value",chosenGroup);
  if(library!=="learning"&&resourceGroup.value)params.set("resource_group",resourceGroup.value);
  list.setAttribute("aria-busy","true");
  try{
   var data=await api.request(endpoint+"?"+params,{signal:readController.signal});
   if(ticket!==getTicket)return;
   page=data.page;
   uploadRules=data.upload_rules||null;
   activeRule=data.active_rule||null;
   directPublish=!!data.direct_publish;
   bills.attach(data,folder,library,params);
   availableRules=data.available_rules||[];
   cabinRuleHelpers.renderBanner(doc,$("rule-banner"),activeRule);
   if(activeRule&&activeRule.allowed_extensions&&activeRule.allowed_extensions.length){
    input.accept=activeRule.allowed_extensions.map(function(ext){return "."+ext}).join(",");
   }else input.removeAttribute("accept");
   breadcrumbs(data.trail);
   if(library==="learning")renderGroups(data.groups);
   renderResourceGroups(data.resource_groups);
   renderItems(data);bills.sync();
   $("pager").hidden=data.pages<=1;
   $("page-count").textContent=page+" / "+data.pages;
   $("prev").disabled=page<=1;
   $("next").disabled=page>=data.pages;
   ready=true;
  }catch(error){
   if(ticket!==getTicket)return;
   if(ready&&list.querySelector("tr")&&![401,403,404].includes(error.status)){
    notice("列表刷新失败，已保留上次结果。"+error.message,true);
    status.append(" ",action("重新加载",()=>load(page),"text-link button-quiet"));
    return;
   }
   ready=false;
   var failure=node("p",error.message,"learning-empty submission-error");
   failure.append(" ",action("重新加载",function(){load(page)},"text-link button-quiet"));
   if(error.status===404&&folder)failure.append(" · ",link(libraryTitle,route(),"text-link button-quiet"));
   var failed=tableMessage("","learning-empty");failed.firstChild.append(failure);list.replaceChildren(failed);
   if(error.status===401)await api.refreshSession().catch(function(){});
  }finally{
   if(ticket===getTicket){list.setAttribute("aria-busy","false");buttons()}
  }
 }
 function sync(user,visible,scope,id,title,routePrefix){
  var identity=user?user.id:null, destination=id===undefined?folder:id, nextLibrary=scope||library;
  var switched=nextLibrary!==library;
  var reset=identity!==userId||visible!==active||destination!==folder||switched;
  if(identity!==userId||!visible||switched)pendingMove=null;
  if(identity!==userId||switched){
   resourceGroup.value="";
   renderResourceGroups();
  }
  if(switched){
   librarySettings.set(library,{sortKey:sortKey,direction:direction,grouping:grouping,orders:groupOrders});
   library=nextLibrary;
   var saved=librarySettings.get(library);
   sortKey=saved?.sortKey||"index";direction=saved?.direction||"asc";
   grouping=saved?.grouping||[];groupOrders=saved?.orders||new Map();
   chosenGroup=null;
   endpoint=library==="learning"?"/api/learning/":"/api/catalog/"+library+"/";
   setSortIndicator();renderGrouping();
  }
  libraryTitle=title||libraryTitle;
  libraryRoute=routePrefix||libraryRoute;
  $("title").textContent=libraryTitle;
  $("listing").setAttribute("aria-label",libraryTitle+"文件列表");
  isAdmin=!!user?.is_admin&&(!user.permissions||user.permissions.includes("resources"));
  userId=identity;active=visible;folder=destination;
  $("gate").hidden=!!userId;
  $("workspace").hidden=!userId;
  $("login").hidden=!api.isOnline();
  $("gate-text").textContent=api.isOnline()?T.learning_guest:T.learning_offline;
  if(reset){
   revision++;getTicket++;writeTicket++;
   pendingReload=false;
   if(reloadFrame){win.cancelAnimationFrame(reloadFrame);reloadFrame=0}
   readController?.abort();readController=null;bills.reset(identity);
   list.setAttribute("aria-busy","false");
   settleAfterModal();closeGroupPanel(false);
   win.clearTimeout(searchTimer);
   if(editor.open)editor.close();
   if(preview.open)preview.close();
   if(uploadDialog.open)uploadDialog.close();
   $("workspace").classList.remove("learning-file-drag");
   search.value="";input.value="";input.removeAttribute("accept");ready=false;busy=false;uploading=false;uploadRules=null;
   activeRule=null;availableRules=[];renameRuleEditor=null;cabinRuleHelpers.renderBanner(doc,$("rule-banner"),null);
   chosenGroup=null;
   selection.reset();
   $("trail").replaceChildren();$("pager").hidden=true;$("up").hidden=true;
   list.replaceChildren(tableMessage(T.learning_loading,"learning-empty"));
   notice("");buttons();
  }
  if(active&&userId&&reset)load(1);
 }
 function downloadSelected(items,source){downloadArchive(items,source)}
 function downloadArchive(items,source){
  if(!items.length||!ready)return;
  var path="/downloads/library/"+library+"/archive", params=new win.URLSearchParams(), stamp=revision;
  items.forEach(function(item){params.append(item.kind==="folder"?"folder":"item",item.id)});
  var url=path+"?"+params.toString();
  async function prepare(){
   if(stamp!==revision)return;
   try{
    var result=await api.request(url+"&inspect=1");
    if(stamp!==revision)return;
    if(result.lock){
     access.authorize(result.lock.kind,result.lock.id,result.lock.name,source,prepare);
     return;
    }
    notice(result.external.length?"下列资源由外部网站提供，请分别打开下载。":"");
    result.external.forEach(function(item){
     status.append(" ",link(item.name,item.url,"text-link"));
    });
    if(result.archive){
     var anchor=link("",url+"&transfer="+result.transfer);
     transfers.archive(result,api);
     anchor.download="";
     doc.body.append(anchor);anchor.click();anchor.remove();
    }
   }catch(error){if(stamp===revision)notice(error.message,true)}
  }
  prepare();
 }

 async function trashSelected(items){
  if(busy||!ready||!items.length||!win.confirm("将选中的 "+items.length+" 项移入回收站？"))return;
  var stamp=revision;
  const release=startWrite();
  try{
   var result=await api.request(endpoint+"batch-delete/",{method:"POST",data:{items:items.map(function(item){return item.id})}});
   if(stamp!==revision)return;
   if(library!=="learning")items.forEach(function(item){
    if(item.kind==="file"&&result.items.some(function(entry){return entry.id===item.id&&entry.ok}))onResourceChange(item.resource);
   });
   var feedback=cabinBatchResult(items,result.items,"已移入回收站");
   notice(feedback.message,feedback.failed);
   release();await load(page);
  }catch(error){if(stamp===revision)notice(error.message,true)}
  finally{release()}
 }
 $("login").addEventListener("click",function(){openLogin(this)});
 $("new").addEventListener("click",function(){showEditor(null,false)});
 $("upload").addEventListener("click",function(){input.click()});
 $("transfer-cancel").addEventListener("click",function(){pendingMove=null;buttons()});
 $("transfer-apply").addEventListener("click",function(){if(pendingMove)move(pendingMove,folder)});
 $("prev").addEventListener("click",function(){load(page-1)});
 $("next").addEventListener("click",function(){load(page+1)});
 search.addEventListener("input",function(){
  getTicket++;
  chosenGroup=null;
  selection.reset();
  win.clearTimeout(searchTimer);
  searchTimer=win.setTimeout(function(){load(1)},200);
 });
 $("preview-close").addEventListener("click",function(){preview.close()});
 preview.addEventListener("close",function(){
  var video=$("preview-content").querySelector("video");
  if(video)video.pause();
  $("preview-content").replaceChildren();
 });
 $("edit-cancel").addEventListener("click",function(){editor.close()});
 editor.addEventListener("cancel",function(event){if(busy)event.preventDefault()});
 editForm.addEventListener("submit",async function(event){
  event.preventDefault();
  if(busy||!ready)return;
  var stamp=revision, operation=editing, item=operation.item,
      url=endpoint+(item?item.id+"/":""),
      options=operation.remove?{method:"DELETE"}:{method:item?"PATCH":"POST",data:{name:name.value,parent:folder}};
  if(!item){
   options.data.index_number=$("new-index").value;
   if(isAdmin&&!$("new-rule-label").hidden)Object.assign(options.data,cabinRuleHelpers.parseSelect($("new-rule").value));
  }
  if(renameRuleEditor&&!operation.remove){
   var ruleError=renameRuleEditor.validate();
   if(ruleError){editError(ruleError);return}
   options.data={rule_values:renameRuleEditor.getValues()};
  }
  const release=startWrite();editError("");
  try{
   await api.request(url,options);
   if(stamp!==revision)return;
   editor.close();
   if(item?.kind==="file"&&library!=="learning"){
    var nextLabel=operation.remove?null:renameRuleEditor?cabinRuleHelpers.splitExt(renameRuleEditor.getComposedName(),activeRule.allowed_extensions).stem.slice(0,100):options.data.name.trim();
    onResourceChange(item.resource,nextLabel);
   }
   notice(operation.remove?T.learning_removed:T.learning_saved);
   if(!item)search.value="";
   release();await load(item?page:1);
  }catch(error){
   if(stamp===revision)editError(error.message);
  }finally{release()}
 });
 function uploadField(entry,label,tag,value,max,required){
  var field=node("label"), input=node(tag);
  input.value=value;input.maxLength=max;input.required=!!required;
  if(tag==="textarea")input.rows=2;
  field.append(node("span",label),input);entry.append(field);
  return input;
 }
 var uploadDetailExtensions=["exe","zip","md"];
 function uploadDetails(file){
  var match=String(file&&file.name||"").toLowerCase().match(/\.([a-z0-9]+)$/);
  return !!match&&uploadDetailExtensions.indexOf(match[1])>=0;
 }
 function canUpload(){
  return ready&&!uploading&&(library==="learning"||!!uploadRules);
 }
 function uploadTypeField(entry,file){
  var types=uploadRules.file_types===null?["*"]:uploadRules.file_types;
  var field=node("label"), select=node("select"), help=node("small","","upload-hint");
  var prompt=option("","请选择文件类型");
  prompt.disabled=true;prompt.selected=true;
  select.required=true;select.append(prompt);
  types.forEach(function(type){
   select.append(option(type,type==="*"?T.upload_any_type:type.toUpperCase()));
  });
  var autoMatch=types.find(function(type){return type!=="*"&&cabinUploadTypeMatches(file.name,type)})||(types.length===1?types[0]:"");
  if(autoMatch)select.value=autoMatch;
  var possible=types.some(function(type){return cabinUploadTypeMatches(file.name,type)});
  function validate(){
   var message="";
   if(!possible)message="当前分类不支持这个文件后缀。";
   else if(!file.size||file.size>uploadRules.max_file_size)
    message="请选择非空文件，单个文件上限为 "+cabinFileSize(uploadRules.max_file_size)+"。";
   else if(select.value&&!cabinUploadTypeMatches(file.name,select.value))
    message="所选文件类型与文件后缀不匹配。";
   select.setCustomValidity(message);
   help.textContent=message;help.hidden=!message;
   help.classList.toggle("submission-error",!!message);
  }
  field.append(node("span","文件类型"),select,help);entry.append(field);
  select.addEventListener("change",validate);
  validate();
  return select;
 }
 function showUploads(files,manual=false){
  if(!canUpload()||uploadDialog.open||!files.length)return;
  var fields=$("upload-fields"), catalog=library!=="learning", rule=activeRule;
  if(!manual&&bills.offer(files,rule,(next)=>showUploads(next&&next.length?next:files,true)))return;
  fields.replaceChildren();
  $("upload-location").textContent=$("trail").textContent.trim()||libraryTitle;
  if(rule){
   var banner=node("div","","learning-rule-banner");
   cabinRuleHelpers.renderBanner(doc,banner,rule);
   fields.append(banner);
  }
  selectedUploads=files.map(function(file){
   var entry=node("fieldset","","learning-upload-entry");
   entry.append(node("legend",file.name));
   var titleTouched=false, ruleEditor=null;
   var fileType=catalog?uploadTypeField(entry,file):null;
   var title=catalog?uploadField(entry,"资源名称","input",file.name.slice(0,100),100,true):null;
   if(title)title.addEventListener("input",function(){titleTouched=true});
   if(rule){
    ruleEditor=cabinRuleHelpers.buildFieldEditor(doc,rule,file.name,null,function(composed){
     if(title&&!titleTouched&&composed){
      title.value=cabinRuleHelpers.splitExt(composed,rule.allowed_extensions).stem.slice(0,100);
     }
    });
    entry.append(ruleEditor.element);
   }
   var details=uploadDetails(file);
   var version=details?uploadField(entry,"版本号","input","",40,true):null;
   if(version)version.placeholder="例如 1.0.5";
   var index=details?uploadField(entry,"索引号","input","",64,true):null;
   var description=details?uploadField(entry,"资源简介","textarea","",400,true):null;
   if(!details&&!rule)entry.append(node("small","该文件类型无需填写版本号、索引号或资源简介。","upload-hint"));
   fields.append(entry);
   return {file:file,title:title,version:version,index:index,description:description,fileType:fileType,details:details,ruleEditor:ruleEditor};
  });
  $("upload-review").hidden=false;
  $("upload-review").textContent=directPublish?"上传后直接发布，无需投稿审核。":"提交后进入投稿审核，通过后在当前目录显示。";
  uploadDialog.showModal();
 }
 input.addEventListener("change",function(){
  var files=Array.from(input.files);
  input.value="";
  showUploads(files);
 });
 $("upload-cancel").addEventListener("click",function(){uploadDialog.close()});
 uploadDialog.addEventListener("close",function(){
  if(!uploadDialog.open){selectedUploads=[];$("upload-fields").replaceChildren()}
 });
 var workspace=$("workspace");
 function fileDrag(event){return Array.from(event.dataTransfer?.types||[]).includes("Files")}
 ["dragenter","dragover"].forEach(function(type){
  workspace.addEventListener(type,function(event){
   if(!fileDrag(event))return;
   event.preventDefault();
   var available=canUpload()&&!uploadDialog.open;
   event.dataTransfer.dropEffect=available?"copy":"none";
   workspace.classList.toggle("learning-file-drag",available);
  });
 });
 workspace.addEventListener("dragleave",function(event){
  if(!workspace.contains(event.relatedTarget))workspace.classList.remove("learning-file-drag");
 });
 workspace.addEventListener("drop",function(event){
  workspace.classList.remove("learning-file-drag");
  if(!fileDrag(event))return;
  event.preventDefault();
  if(Array.from(event.dataTransfer.items||[]).some(function(item){return item.webkitGetAsEntry?.()?.isDirectory})){
   notice("拖拽上传支持文件，请打开本地文件夹后选择其中的文件。",true);
   return;
  }
  showUploads(Array.from(event.dataTransfer.files));
 });
 uploadForm.addEventListener("submit",async function(event){
  event.preventDefault();
  if(!canUpload()||!selectedUploads.length)return;
  for(var checkIndex=0;checkIndex<selectedUploads.length;checkIndex++){
   var editorRef=selectedUploads[checkIndex].ruleEditor;
   if(editorRef){
    var ruleErr=editorRef.validate();
    if(ruleErr){
     uploadForm.reportValidity();
     editorRef.element.scrollIntoView({block:"nearest"});
     return;
    }
   }
  }
  if(!uploadForm.reportValidity())return;
  var files=selectedUploads.map(function(entry){
   return {file:entry.file,title:entry.title?.value||"",version:entry.version?.value||"",
           index:entry.index?.value||"",description:entry.description?.value||"",fileType:entry.fileType?.value,
           details:entry.details,ruleValues:entry.ruleEditor?entry.ruleEditor.getValues():null};
  });
  var owner=userId, parent=folder, target=endpoint, stamp=revision, uploaded=0, published=0, failures=[], task=null;
  uploading=true;uploadDialog.close();buttons();
  try{
   task=transfers.start($("trail").textContent.trim()||libraryTitle,files.map(function(entry){return entry.file}));
   for(var index=0;index<files.length;index++){
    if(userId!==owner){failures.push("登录账号已变更，余下文件已停止上传");break}
    var item=files[index], file=item.file, form=new win.FormData();
     form.append("parent",parent);form.append("file",file);
     if(item.ruleValues)form.append("rule_values",JSON.stringify(item.ruleValues));
     if(item.details){
      form.append("version",item.version);form.append("index_number",item.index);
      form.append("description",item.description);
     }
     if(item.fileType){
     form.append("title",item.title);
     form.append("file_type",item.fileType);
    }
    try{
     const response=await api.request(target,{method:"POST",form:form,progress:task.file(file,index)});
     if((response.item.status||response.item.review_status)==="approved")published++;
     uploaded++;
    }catch(error){
     failures.push(file.name+" · "+error.message);
     if(error.status===401){await api.refreshSession().catch(function(){});break}
    }
   }
   var message=[published?"已发布 "+published+" 份"+(uploaded>published?"，待审核 "+(uploaded-published)+" 份":""):T.learning_uploaded.replace("{count}",uploaded)].concat(failures).join("\n");
   task.finish(message,!!failures.length);
   if(uploaded&&stamp===revision&&userId===owner&&active&&endpoint===target&&folder===parent)requestReload();
  }catch(error){
   if(task)task.finish(error.message,true);
   if(stamp===revision)notice(error.message,true);
  }
  finally{if(stamp===revision){uploading=false;buttons()}}
 });

 return {sync:sync};
}

// File selection is local to this signed-in browser tab. Export never changes ZIP/delete selection.
function cabinInvoiceDesk(doc,win,api){
 "use strict";
 const el=(tag,text,cls)=>{const a=doc.createElement(tag);if(text!==undefined)a.textContent=text;if(cls)a.className=cls;return a};
 const row=(...els)=>{const a=el('div','','iv-row');a.append(...els);return a};
 const box=(...els)=>{const a=el('div','','iv-box');a.append(...els);return a};
 const msg=(s,cls='')=>el('p',s,cls?'iv-note '+cls:'iv-note');
 const post=(op,data={})=>api.request('/api/invoices/'+op+'/',{method:'POST',data});
 const url=(kind,id,page)=>'/downloads/invoices/'+kind+'/'+id+'/'+(page?'?page='+page:'');
 const link=(label,href)=>{const a=el('a',label,'iv-link');a.href=href;return a};
 const formatBytes=(n)=>typeof cabinFileSize==='function'?cabinFileSize(n):((n||0)<1024?(n||0)+' B':((n||0)/1024).toFixed(1)+' KB');
 function btn(label,run,variant=false){
  const cls=variant===true?'iv-btn iv-main':typeof variant==='string'&&variant?'iv-btn '+variant:'iv-btn';
  const b=el('button',label,cls);b.type='button';
  b.onclick=async function(){
   const root=b.closest('.iv-scope'), alert=root?.querySelector('.iv-alert');
   if(alert)alert.textContent='';
   b.disabled=true;
   try{await run(b)}catch(e){if(alert){alert.textContent=e.message;alert.scrollIntoView({block:'nearest'})}else win.alert(e.message)}
   finally{if(b.isConnected&&b.dataset.lockDisabled!=='1')b.disabled=false}
  };return b;
 }
 function setFieldReq(input,required){
  const tag=input&&input._reqTag;
  if(!tag)return;
  tag.textContent=required?'必填':'选填';
  tag.className='iv-req-tag '+(required?'is-req':'is-opt');
 }
 function field(parent,label,value='',choices=null,type='text',opts=null){
  const group=el('label','','iv-field'+(opts?.full?' iv-field-full':'')),input=el(choices?'select':'input');
  if(choices)for(const [k,v] of Object.entries(choices)){const opt=el('option',v);opt.value=k;input.append(opt)}
  else input.type=type;
  if(type==='checkbox')input.checked=!!value;else input.value=value??'';
  if(opts?.placeholder)input.placeholder=opts.placeholder;
  input.setAttribute('aria-label',label);
  let head;
  if(opts&&typeof opts.req==='boolean'){
   head=el('span','','iv-field-head');
   const title=el('span',label,'iv-field-title');
   const tag=el('span',opts.req?'必填':'选填','iv-req-tag '+(opts.req?'is-req':'is-opt'));
   head.append(title,tag);
   input._reqTag=tag;
  }else{
   head=el('span',label);
  }
  input._fieldGroup=group;
  group.append(head,input);parent.append(group);return input;
 }
 function mount(host){
  const error=el('p','','iv-alert');error.setAttribute('role','alert');
  host.classList.add('iv-scope');host.replaceChildren(error);return host;
 }
 function popup(title,extraCls=''){
  const d=mount(el('dialog','','iv-modal'+(extraCls?' '+extraCls:'')));d.setAttribute('aria-label',title);
  const close=btn('关闭',()=>d.close());
  d.prepend(row(el('h2',title),close));
  d.addEventListener('close',()=>{
   d.remove();
   if(typeof win.Event==='function'&&win.dispatchEvent)win.dispatchEvent(new win.Event('cabin-modal-closed'));
  },{once:true});
  doc.body.append(d);d.showModal();return d;
 }
 const wait=ms=>new Promise(ok=>win.setTimeout(ok,ms));
 async function poll(d,id,onProgress){
  while(d.open){
   const job=await post('job',{job:id});
   if(typeof onProgress==='function')onProgress(job);
   else if(onProgress)onProgress.textContent=(job.message||'正在处理')+' · '+job.progress+'%';
   if(job.status==='done')return job;
   if(['failed','cancelled'].includes(job.status))throw Error(job.message||'任务已取消');
   await wait(650);
  }
  return null;
 }
 function setup(bar,controls,reload,ordinaryUpload){
  let info={},owner=null,policy=null,authorized=false;
  const selected=new Map(),local=new Map();
  const open=btn('批量导出',exportDialog,true),mine=btn('我的发票',()=>listing(popup('我的发票'),true));
  const batchUpload=btn('批量上传发票',()=>offer([],info.rule,ordinaryUpload),true);
  const config=btn('发票规则',async()=>settings(popup('发票规则'),info.folder));
  const download=Array.from(bar.querySelectorAll('button')).find(b=>b.textContent==='批量下载');
  download.after(open);controls.append(row(batchUpload,config,mine));open.hidden=mine.hidden=config.hidden=batchUpload.hidden=true;
  function sync(){
   open.textContent='批量导出'+(selected.size?' · '+selected.size:'');
   for(const [id,{input}] of local)input.title=selected.has(id)?'已加入导出清单':'';
  }
  function folders(add){
   for(const [id,{item,input}] of local){
    if(add===undefined?input.checked:add)selected.set(id,item);
    else selected.delete(id);
   }
   sync();
  }
  bar.querySelector('input').addEventListener('change',()=>{if(authorized)folders()});
  function watch(item,input){
   if(item.kind==='folder'){
    const ref={id:item.id,name:item.name,path:[...info.trail,item.name].join(' / ')};
    local.set(item.id,{input,item:ref});
    input.addEventListener('change',()=>{if(authorized){if(input.checked)selected.set(item.id,ref);else selected.delete(item.id);sync()}});
   }
   return input;
  }
  function reset(user){
   if(owner!==user){selected.clear();owner=user}
   policy=null;local.clear();
   doc.querySelectorAll('dialog.iv-modal[open]').forEach(d=>d.close());
  }
  function attach(data,folder,library,params){
   const u=api.getUser(),has=k=>u?.is_superuser||u?.permissions?.includes(k);
   info={folder,library,q:params.get('q'),filter:params.toString(),trail:data.trail.map(x=>x.name),rule:data.active_rule||null};
   policy=data.invoice_policy;
   authorized=has('folder_export');open.hidden=!authorized;
   mine.hidden=!u;
   batchUpload.hidden=!policy||!folder;
   config.hidden=!folder||!((has('rules')&&has('review'))||['invoice_ocr','invoice_verify','invoice_cost'].some(has));
   local.clear();sync();
  }
  function exportDialog(){
   const d=popup('批量导出'),left=box(),right=box(),panels=row(left,right);
   panels.className='iv-grid';d.append(panels);
   const mode=field(left,'工作表排版','tree',{tree:'层级分组式 · 可折叠',flat:'标准明细式 · 可筛选'});
   const empty=field(left,'保留空文件夹',true,null,'checkbox'),list=el('div','','iv-list');
   const counter=el('strong'),preview=el('div'),status=msg('');
   let options=null,seq=0,current=null;
   const start=btn('确认导出',async()=>{
    if(!options)return;
    const job=await post('export',options);current=job.job;
    const cancel=btn('取消任务',async()=>{await post('cancel',{job:job.job});cancel.remove()});
    right.append(cancel);
    try{
     const data=await poll(d,job.job,status);
     if(data){status.textContent='工作簿已生成 · ';status.append(link('下载 Excel',url('export',job.job)))}
    }finally{cancel.remove();current=null}
   },true);
   const invalidate=()=>{options=null;seq++;preview.replaceChildren(msg('确认导出范围后，预览工作表和文件明细。'));start.disabled=true};
   function refresh(){
    invalidate();sync();counter.textContent='导出清单 · '+selected.size+' 个目录';
    list.replaceChildren();
    selected.forEach((v,k)=>list.append(row(el('span',v.path||v.name),btn('移除',()=>{selected.delete(k);refresh()}))));
   }
   mode.onchange=empty.onchange=invalidate;
   left.append(row(btn('添加本页目录',()=>{folders(true);refresh()}),btn('全选筛选结果',async()=>{
    const r=await post('select',info);if(!d.open)return;
    for(const item of r.items)selected.set(item.id,item);refresh();
   }),btn('清空',()=>{selected.clear();refresh()})),counter,list);
   right.append(el('h3','范围预览'),preview,row(btn('预览并检查权限',async()=>{
    const ticket=++seq;
    const payload={ids:[...selected.keys()],flat:mode.value==='flat',empty:empty.checked};
    const r=await post('preview',payload);
    if(ticket!==seq)return;
    options={...payload,stamp:r.stamp};
    preview.replaceChildren(el('h3',r.sheets.length+' 张表 · '+r.rows+' 条明细'),
      msg(r.folders+' 个目录，'+r.pending+' 条待核对'),msg(r.sheets.join(' / ')),
      msg(r.excluded?'已排除无导出权限的可见内容，仅统计授权范围。':'已检查目录权限，父子重叠项已合并。'));
    start.disabled=false;
   }),start),status);
   d.addEventListener('close',()=>{if(current)post('cancel',{job:current}).catch(()=>{})});
   refresh();
  }
  function offer(initialFiles,rule,ordinary){
   if(!policy)return false;
   const cfg=policy,folder=info.folder,ruleFields=rule?.fields||[];
   const acceptedExts=new Set(['.pdf','.ofd','.png','.jpg','.jpeg','.bmp']);
   const d=popup('发票智能 OCR 识别','iv-modal-compact');
   const activeJobs=new Set();
   let submittedAny=false;
   d.addEventListener('close',()=>{
    activeJobs.forEach(id=>post('cancel',{job:id}).catch(()=>{}));
    if(submittedAny)reload();
   });
   const fileList=[];
   const fileKey=f=>[f.name,f.size,f.lastModified].join(':');
   const appendFiles=(incoming)=>{
    let added=0,rejected=0;
    const seen=new Set(fileList.map(fileKey));
    for(const f of incoming||[]){
     const dot=f.name.lastIndexOf('.');
     const ext=dot>0?f.name.slice(dot).toLowerCase():'';
     if(!acceptedExts.has(ext)){rejected++;continue}
     if(seen.has(fileKey(f)))continue;
     seen.add(fileKey(f));fileList.push(f);added++;
    }
    if(rejected){
     const alert=d.querySelector('.iv-alert');
     if(alert)alert.textContent='已忽略 '+rejected+' 个不支持的文件（仅支持 PDF、OFD、PNG、JPG、BMP 发票原件）';
    }
    return added;
   };
   appendFiles(initialFiles);

   // Phase 1: Compact, clean thematic confirmation & batch file selector
   const stage=el('div','','iv-ocr-intro');
   const hero=el('div','','iv-hero');
   const badge=el('span','发票专用 OCR 识别','iv-hero-badge');
   const lead=el('p','系统将针对发票原件自动提取票号、开票日期、价税合计与购销方税号，并按当前目录策略完成命名与入库。','iv-hero-lead');
   const tags=el('div','','iv-policy-tags');
   tags.append(
    el('span',cfg.verify?'强制逐页识别与验真':'支持智能识别自动回填','iv-pill '+(cfg.verify?'iv-pill-accent':'iv-pill-ok')),
    el('span',cfg.cloud?'本地识别 + 百度云端补充':'仅本地离线识别','iv-pill'),
    el('span',rule?'规则自动命名 · '+rule.name:'保留原始文件名','iv-pill')
   );
   hero.append(badge,lead,tags);

   const picker=el('input');picker.type='file';picker.multiple=true;picker.accept='.pdf,.ofd,.png,.jpg,.jpeg,.bmp';picker.hidden=true;
   const dropzone=el('div','','iv-dropzone');
   const dropTitle=el('strong','点击选择或拖拽多份发票文件到此处');
   const dropHint=el('span','支持批量上传 PDF、OFD 及常见图片格式，单份不超过 32 MB','iv-dropzone-hint');
   dropzone.append(dropTitle,dropHint,picker);
   dropzone.tabIndex=0;dropzone.setAttribute('role','button');
   dropzone.onclick=()=>picker.click();
   dropzone.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();picker.click()}};
   ['dragenter','dragover'].forEach(ev=>dropzone.addEventListener(ev,e=>{e.preventDefault();dropzone.classList.add('active')}));
   ['dragleave','drop'].forEach(ev=>dropzone.addEventListener(ev,()=>dropzone.classList.remove('active')));
   dropzone.addEventListener('drop',e=>{
    e.preventDefault();
    if(e.dataTransfer?.files?.length){appendFiles(Array.from(e.dataTransfer.files));renderPreQueue()}
   });
   picker.onchange=()=>{if(picker.files?.length){appendFiles(Array.from(picker.files));picker.value='';renderPreQueue()}};

   const queueHeader=el('div','','iv-file-list-head');
   const queueCount=el('strong','');
   const clearAllBtn=el('button','清空清单','iv-link-btn');clearAllBtn.type='button';
   clearAllBtn.onclick=()=>{fileList.length=0;renderPreQueue()};
   queueHeader.append(queueCount,clearAllBtn);
   const preList=el('div','','iv-file-list');

   const toggleCard=el('label','','iv-toggle-card');
   const toggleText=el('div','','iv-toggle-copy');
   toggleText.append(el('strong','启用发票 OCR 智能识别与自动填报'),
     el('span',cfg.verify?'当前文件夹已开启强制发票核验，必须通过 OCR 识别核对后提交。':'取消勾选可改用普通手工上传方式填写。'));
   const enable=el('input');enable.type='checkbox';enable.checked=true;enable.disabled=cfg.verify;
   toggleCard.append(toggleText,enable);

   const footer=el('div','','iv-modal-footer');
   const footHint=el('span','支持多页 PDF 自动逐页拆分，批量识别后可统一校对并一键提交','iv-footer-hint');
   const cancelBtn=btn('取消',()=>d.close());
   const startBtn=btn('开始发票识别',async()=>{
    if(!enable.checked){
     if(ordinary&&fileList.length){const chosen=[...fileList];d.close();ordinary(chosen);return}
     d.close();return;
    }
    if(!fileList.length){
     const alert=d.querySelector('.iv-alert');
     if(alert)alert.textContent='请先添加至少一份发票文件';
     return;
    }
    stage.remove();
    startBatchWorkbench([...fileList]);
   },true);
   const footActions=row(cancelBtn,startBtn);
   footer.append(footHint,footActions);

   function updateStartLabel(){
    const n=fileList.length;
    if(!enable.checked){
     startBtn.textContent='改用普通上传';
     startBtn.disabled=!n||!ordinary;
    }else{
     startBtn.textContent=n>1?'开始批量识别（共 '+n+' 份）':n===1?'开始发票识别':'请先添加发票文件';
     startBtn.disabled=!n;
    }
   }
   enable.onchange=updateStartLabel;
   function renderPreQueue(){
    const totalBytes=fileList.reduce((s,f)=>s+(f.size||0),0);
    queueCount.textContent=fileList.length?'已选 '+fileList.length+' 份发票文件 · 共 '+formatBytes(totalBytes):'暂未选择文件';
    clearAllBtn.hidden=!fileList.length;
    preList.hidden=!fileList.length;
    preList.replaceChildren();
    fileList.forEach((f,idx)=>{
     const item=el('div','','iv-file-row');
     const ext=(f.name.split('.').pop()||'').toUpperCase();
     const meta=el('div','','iv-file-meta');
     meta.append(el('span',ext,'iv-ext-tag'),el('span',f.name,'iv-file-name'),el('small',formatBytes(f.size),'iv-file-size'));
     const rm=el('button','移除','iv-link-btn');rm.type='button';
     rm.onclick=()=>{fileList.splice(idx,1);renderPreQueue()};
     item.append(meta,rm);preList.append(item);
    });
    updateStartLabel();
   }
   stage.append(hero,dropzone,queueHeader,preList,toggleCard,footer);
   d.append(stage);
   renderPreQueue();

   // Phase 2: Full-featured Batch OCR & Unified Review Workbench
   function startBatchWorkbench(initialBatch){
    d.classList.remove('iv-modal-compact');
    d.classList.add('iv-modal-batch');
    const titleEl=d.querySelector('h2');
    if(titleEl)titleEl.textContent='批量发票识别与核对工作台';
    const wb=el('div','','iv-batch-wb');
    d.append(wb);

    const commonFields=ruleFields.filter(f=>cfg.mapping[f.key]==='common');
    const globalCommon={};
    let commonBox=null,commonStatusPill=null;
    if(commonFields.length){
     commonBox=el('div','','iv-batch-common');
     const headLeft=el('div','','iv-common-head-left');
     headLeft.append(el('strong','全局公共信息（所有发票默认共用）'));
     commonStatusPill=el('span','','iv-pill');
     headLeft.append(commonStatusPill);
     const head=el('div','','iv-common-head');
     head.append(headLeft);
     const inputsWrap=el('div','','iv-fields iv-common-fields');
     for(const f of commonFields){
      const inp=field(inputsWrap,f.label,'',null,'text',{req:!!f.required,placeholder:'自动应用到未单独修改的发票'});
      inp.oninput=()=>{
       inp.classList.remove('iv-focus-pulse');
       const alert=d.querySelector('.iv-alert');
       if(alert&&alert.dataset.kind==='missing-common')alert.textContent='';
       refreshAllStates();
      };
      globalCommon[f.key]=inp;
     }
     commonBox.append(head,inputsWrap);
    }

    const progBar=el('div','','iv-batch-progress');
    const progText=el('div','','iv-progress-text');
    const progTrack=el('div','','iv-progress-track'),progFill=el('div','','iv-progress-fill');
    progTrack.append(progFill);
    const moreInput=el('input');moreInput.type='file';moreInput.multiple=true;moreInput.accept='.pdf,.ofd,.png,.jpg,.jpeg,.bmp';moreInput.hidden=true;
    const addMoreBtn=btn('+ 追加发票',()=>moreInput.click());
    const retryFailedBtn=btn('重试失败项',()=>retryFailed());retryFailedBtn.hidden=true;
    const progActions=row(addMoreBtn,retryFailedBtn,moreInput);
    progBar.append(row(progText,progActions),progTrack);

    const split=el('div','','iv-batch-layout');
    const leftCol=el('div','','iv-batch-queue'),rightCol=el('div','','iv-batch-detail');
    const filterBar=el('div','','iv-queue-filters'),queueList=el('div','','iv-queue-list');
    leftCol.append(filterBar,queueList);
    split.append(leftCol,rightCol);

    const bottomBar=el('div','','iv-batch-footer');
    const summaryText=el('div','','iv-batch-summary');
    const myBtn=btn('查看我的发票',()=>{d.close();listing(popup('我的发票'),true)});myBtn.hidden=true;
    const submitAllBtn=btn('一键批量上传',()=>submitBatch(),true);
    const doneBtn=btn('完成关闭',()=>d.close());doneBtn.hidden=true;
    const footerActions=el('div','','iv-batch-actions');
    footerActions.append(myBtn,doneBtn,submitAllBtn);
    bottomBar.append(summaryText,footerActions);

    if(commonBox)wb.append(progBar,commonBox,split,bottomBar);
    else wb.append(progBar,split,bottomBar);

    const items=[];
    let nextId=1,selectedId=null,activeFilter='all',submittingBatch=false,runningScans=0;
    let detailSubtitleEl=null,detailRenderedKey='';
    const MAX_CONCURRENCY=2;
    const FULL_WIDTH_KEYS=new Set(['buyer','seller']);
    const PREFERRED_ORDER=['number','date','total','type','buyer','seller','buyer_tax','seller_tax','net','tax','code','check'];

    function orderedLabelKeys(){
     const known=Object.keys(cfg.labels||{});
     const out=PREFERRED_ORDER.filter(k=>known.includes(k));
     for(const k of known)if(!out.includes(k))out.push(k);
     return out;
    }
    function requiredInvoiceKeys(invoiceType){
     const req=new Set(['number','date','total','type']);
     const digital=String(invoiceType||'').startsWith('elec_invoice_');
     if(!digital){
      req.add('code');
      if(invoiceType==='special')req.add('net');
      else req.add('check');
     }
     for(const f of ruleFields){
      const mapped=cfg.mapping[f.key];
      if(f.required&&mapped&&mapped!=='common'&&mapped!=='page'&&Object.prototype.hasOwnProperty.call(cfg.labels||{},mapped)){
       req.add(mapped);
      }
     }
     return req;
    }
    function pulseInput(inp){
     if(!inp)return;
     inp.scrollIntoView({block:'nearest',behavior:'smooth'});
     inp.focus();
     inp.classList.remove('iv-focus-pulse');
     void inp.offsetWidth;
     inp.classList.add('iv-focus-pulse');
    }
    function setAlert(text,kind=''){
     const alert=d.querySelector('.iv-alert');
     if(!alert)return;
     alert.textContent=text||'';
     alert.dataset.kind=kind||'';
     if(text)alert.scrollIntoView({block:'nearest'});
    }
    function createEntry(file){
     return {id:nextId++,file,status:'queued',progress:0,message:'',doc:null,job:null,types:{},editors:[],pageIndex:0,submitResult:null,
      missingCommon:[],missingPageRule:[],missingOcr:[]};
    }
    function evaluateEntry(entry){
     if(['queued','scanning','error','submitting','submitted'].includes(entry.status))return entry.status;
     let hasSplit=false,hasOcrIssue=false;
     const missCommon=new Set(),missPageRule=new Set(),missOcr=new Set();
     for(const ed of entry.editors){
      const payload=ed.read();
      if(ed.p.kind==='split'||payload.kind==='split'){hasSplit=true;continue}
      if(payload.kind==='unknown'){hasOcrIssue=true;missOcr.add('第 '+ed.p.page+' 页类型');continue}
      if(payload.kind==='invoice'){
       const data=payload.data,reqKeys=requiredInvoiceKeys(data.type);
       for(const k of reqKeys){
        if(!String(data[k]||'').trim()){hasOcrIssue=true;missOcr.add(cfg.labels[k]||k)}
       }
       for(const f of ruleFields){
        if(!f.required)continue;
        const target=cfg.mapping[f.key];
        if(target==='common'&&!payload.values[f.key])missCommon.add(f.label);
        if(target==='page'&&!payload.values[f.key])missPageRule.add(f.label);
       }
      }
     }
     entry.missingCommon=[...missCommon];
     entry.missingPageRule=[...missPageRule];
     entry.missingOcr=[...missOcr];
     entry.status=hasSplit?'split':hasOcrIssue?'check':(entry.missingCommon.length||entry.missingPageRule.length)?'missing':'ready';
     return entry.status;
    }
    function entryAmount(entry){
     return entry.editors.reduce((sum,ed)=>{
      const p=ed.read();
      if(p.kind!=='invoice')return sum;
      const n=Number(String(p.data.total||'').replace(/,/g,''));
      return sum+(Number.isFinite(n)?n:0);
     },0);
    }
    function entryInvoiceCount(entry){
     return entry.editors.filter(ed=>ed.read().kind==='invoice').length;
    }
    function detailHintText(item){
     if(item.message)return item.message;
     const prefix='共 '+item.editors.length+' 页 · ';
     if(item.status==='split')return prefix+'检测到同页多张发票，请先拆分为单页后重新上传';
     if(item.status==='missing'){
      const reqNames=[...item.missingCommon,...item.missingPageRule];
      return prefix+'票面已识别完整，请补填必填项：'+reqNames.join('、')+'（点击预览图可放大）';
     }
     if(item.status==='check'){
      const parts=[];
      if(item.missingOcr.length)parts.push('需核对票面字段：'+item.missingOcr.join('、'));
      const reqNames=[...item.missingCommon,...item.missingPageRule];
      if(reqNames.length)parts.push('另缺必填项：'+reqNames.join('、'));
      return prefix+(parts.length?parts.join('；'):'请核对高亮字段')+'（点击预览图可放大）';
     }
     return prefix+'票面与必填项已就绪，可直接上传（点击预览图可放大）';
    }
    function renderCommonStatus(){
     if(!commonBox)return;
     const pending=items.filter(x=>!['submitted','error'].includes(x.status));
     const missingLabels=[];
     for(const f of commonFields){
      const inp=globalCommon[f.key];
      const empty=!inp.value.trim();
      const needed=!!f.required&&empty&&(!pending.length||pending.some(x=>!x.editors.length||x.missingCommon.includes(f.label)));
      inp.classList.toggle('iv-missing-input',needed);
      if(needed)missingLabels.push(f.label);
     }
     commonBox.classList.toggle('has-missing',missingLabels.length>0);
     if(commonStatusPill){
      if(missingLabels.length){
       commonStatusPill.textContent='待填必填项：'+missingLabels.join('、');
       commonStatusPill.className='iv-pill iv-pill-req';
      }else if(commonFields.some(f=>f.required)){
       commonStatusPill.textContent='全局必填项已就绪';
       commonStatusPill.className='iv-pill iv-pill-ok';
      }else{
       commonStatusPill.textContent='全部为选填项';
       commonStatusPill.className='iv-pill iv-pill-accent';
      }
     }
    }
    function buildEditors(entry,found){
     entry.types=found.types||{};
     entry.editors=[];
     const labelKeys=orderedLabelKeys();
     for(const p of found.pages){
      const panel=el('div','','iv-page-editor');
      const kindWrap=el('div','','iv-page-kind-row');
      const kind=field(kindWrap,'第 '+p.page+' 页类型',p.kind,{'invoice':'发票',attachment:'附件',unknown:'待分类',split:'同页多票，请拆分'},'text',{req:true});
      panel.append(kindWrap);
      if(p.kind==='split')kind.disabled=true;
      const section=el('div','','iv-fields iv-fields-2col'),inputs={},values={};
      if(p.message)panel.append(msg(p.message));
      const initialReq=requiredInvoiceKeys(p.data.type);
      for(const k of labelKeys){
       const label=cfg.labels[k];
       inputs[k]=field(section,label,p.data[k]||'',k==='type'?found.types:null,'text',{req:initialReq.has(k),full:FULL_WIDTH_KEYS.has(k)});
      }
      const pageRuleInputs=[];
      for(const f of ruleFields){
       const target=cfg.mapping[f.key];
       if(target==='page'||target==='common'){
        const isPage=target==='page';
        const inp=field(section,f.label+(isPage?'':'（本页覆盖）'),'',null,'text',{
         req:isPage?!!f.required:false,
         placeholder:isPage?'请填写'+f.label:'留空沿用顶部全局「'+f.label+'」'
        });
        values[f.key]=inp;
        if(isPage&&f.required)pageRuleInputs.push(inp);
       }
      }
      function syncFieldStates(){
       const reqKeys=requiredInvoiceKeys(inputs.type?.value||p.data.type);
       for(const k of labelKeys){
        const inp=inputs[k];
        const isReq=reqKeys.has(k);
        setFieldReq(inp,isReq);
        inp.classList.toggle('iv-check',isReq&&!String(inp.value||'').trim());
       }
       for(const inp of pageRuleInputs){
        inp.classList.toggle('iv-missing-input',!inp.value.trim());
       }
      }
      for(const k of labelKeys){
       const onChange=()=>{syncFieldStates();refreshAllStates()};
       inputs[k].oninput=onChange;
       if(k==='type')inputs[k].onchange=onChange;
      }
      for(const inp of Object.values(values)){
       inp.oninput=()=>{syncFieldStates();refreshAllStates()};
      }
      panel.append(section);
      kind.onchange=()=>{
       section.hidden=kind.value!=='invoice';
       kind.classList.toggle('iv-check',kind.value==='unknown');
       syncFieldStates();
       refreshAllStates();
      };
      section.hidden=kind.value!=='invoice';
      kind.classList.toggle('iv-check',kind.value==='unknown');
      syncFieldStates();
      entry.editors.push({
       p,panel,
       read:()=>({
        kind:kind.value,
        data:Object.fromEntries(Object.entries(inputs).map(([k,v])=>[k,v.value])),
        values:Object.fromEntries(Object.entries(values).map(([k,v])=>[k,v.value.trim()||globalCommon[k]?.value.trim()||'']))
       }),
       firstMissingInput:()=>{
        if(kind.value==='unknown')return kind;
        if(kind.value==='invoice'){
         const reqKeys=requiredInvoiceKeys(inputs.type?.value||p.data.type);
         for(const k of labelKeys)if(reqKeys.has(k)&&!String(inputs[k].value||'').trim())return inputs[k];
         for(const inp of pageRuleInputs)if(!inp.value.trim())return inp;
        }
        return null;
       }
      });
     }
     entry.pageIndex=0;
     entry.status='ready';
     evaluateEntry(entry);
    }
    async function scanEntry(entry){
     if(!d.open||entry.removed)return;
     entry.status='scanning';entry.progress=5;entry.message='正在上传原件…';
     renderAll();
     const form=new win.FormData();
     form.append('file',entry.file);form.append('folder',folder);form.append('token',win.crypto.randomUUID());
     try{
      const job=await api.request('/api/invoices/scan/',{method:'POST',form});
      if(!d.open||entry.removed){await post('cancel',{job:job.job}).catch(()=>{});return}
      entry.job=job.job;entry.doc=job.doc;activeJobs.add(job.job);
      const found=await poll(d,job.job,j=>{
       entry.progress=j.progress||0;entry.message=j.message||'正在识别票面…';
       renderQueue();renderProgress();
       if(selectedId===entry.id)renderDetail();
      });
      activeJobs.delete(job.job);
      if(!found||!d.open||entry.removed)return;
      entry.progress=100;entry.message='';
      buildEditors(entry,found);
      if(!selectedId)selectedId=entry.id;
      renderAll();
     }catch(e){
      if(entry.job)activeJobs.delete(entry.job);
      entry.status='error';entry.message=e.message||'识别失败';
      renderAll();
     }
    }
    function pumpScans(){
     while(runningScans<MAX_CONCURRENCY){
      const next=items.find(x=>x.status==='queued');
      if(!next)break;
      runningScans++;
      scanEntry(next).finally(()=>{runningScans--;if(d.open)pumpScans()});
     }
    }
    function retryFailed(){
     for(const item of items){
      if(item.status==='error'||item.status==='submit_error'){
       if(item.status==='error'){item.status='queued';item.progress=0;item.message=''}
       else{item.message='';evaluateEntry(item)}
      }
     }
     renderAll();pumpScans();
    }
    function focusFirstMissingCommon(entries){
     const missing=[];
     let firstInp=null;
     for(const f of commonFields){
      if(!f.required)continue;
      if(entries.some(x=>x.missingCommon.includes(f.label))){
       missing.push(f.label);
       if(!firstInp)firstInp=globalCommon[f.key];
      }
     }
     if(!missing.length)return false;
     setAlert('请先填写顶部全局必填项：'+missing.join('、')+'（填完后即可直接上传）','missing-common');
     pulseInput(firstInp);
     return true;
    }
    function focusEntryIssue(entry){
     if(!entry)return;
     selectedId=entry.id;
     for(let i=0;i<entry.editors.length;i++){
      if(entry.editors[i].firstMissingInput()){entry.pageIndex=i;break}
     }
     renderCommonStatus();renderProgress();renderQueue();renderDetail(true);
     const target=entry.editors[entry.pageIndex]?.firstMissingInput();
     if(target)pulseInput(target);
    }
    async function submitSingle(entry,interactive=false){
     if(!entry.doc||!entry.editors.length)return false;
     if(interactive){
      evaluateEntry(entry);
      if(entry.status==='missing'&&entry.missingCommon.length&&focusFirstMissingCommon([entry])){
       renderCommonStatus();
       return false;
      }
      if(entry.status==='missing'||entry.status==='check'){
       const labels=[...entry.missingOcr,...entry.missingCommon,...entry.missingPageRule];
       setAlert('当前发票仍有待补填或核对项：'+(labels.join('、')||'请检查高亮字段'));
       focusEntryIssue(entry);
       return false;
      }
      if(entry.status==='split'){
       setAlert('检测到同页多张发票，请先拆分为单页后重新上传');
       return false;
      }
     }
     entry.status='submitting';entry.message='正在上传入库…';
     renderAll();
     try{
      const res=await post('submit',{doc:entry.doc,pages:entry.editors.map(e=>e.read())});
      entry.status='submitted';entry.submitResult=res;
      entry.message=res.state==='released'?'已入库 · '+res.name:'已提交待核验/审核 · '+res.name;
      submittedAny=true;
      renderAll();
      return true;
     }catch(e){
      entry.status='submit_error';entry.message=e.message||'上传失败';
      renderAll();
      return false;
     }
    }
    async function submitBatch(){
     if(submittingBatch)return;
     for(const item of items)if(['ready','missing','check','split','submit_error'].includes(item.status))evaluateEntry(item);
     renderCommonStatus();
     const readyTargets=items.filter(x=>x.status==='ready'&&x.doc);
     const unresolved=items.filter(x=>['missing','check','split','submit_error'].includes(x.status)&&x.doc);
     if(!readyTargets.length){
      if(!unresolved.length)return;
      if(focusFirstMissingCommon(unresolved))return;
      const first=unresolved.find(x=>x.status==='missing')||unresolved.find(x=>x.status==='check')||unresolved[0];
      const labels=[...(first.missingOcr||[]),...(first.missingCommon||[]),...(first.missingPageRule||[])];
      setAlert('暂无可直接上传的发票，请先完善「'+first.file.name+'」'+(labels.length?'（缺：'+labels.join('、')+'）':''));
      focusEntryIssue(first);
      return;
     }
     submittingBatch=true;
     renderProgress();
     let ok=0,fail=0;
     for(const entry of readyTargets){
      if(!d.open)break;
      const passed=await submitSingle(entry,false);
      if(passed)ok++;else fail++;
     }
     submittingBatch=false;
     const leftUnresolved=items.filter(x=>['missing','check','split','submit_error'].includes(x.status)&&x.doc);
     if(fail){
      setAlert('已完成批量上传：成功 '+ok+' 份，失败 '+fail+' 份（请点击左侧红标项修正后重新上传）');
     }else if(leftUnresolved.length){
      setAlert('已成功上传 '+ok+' 份可提交发票；另有 '+leftUnresolved.length+' 份待填必填项或需核对，已为您定位。');
      selectedId=leftUnresolved[0].id;
     }else{
      setAlert('');
     }
     if(ok)reload();
     renderAll();
    }
    function updateDetailHeader(){
     const item=items.find(x=>x.id===selectedId);
     if(!item||!detailSubtitleEl||!detailSubtitleEl.isConnected)return;
     detailSubtitleEl.textContent=detailHintText(item);
     detailSubtitleEl.className='iv-note'+(item.status==='missing'?' iv-missing-text':item.status==='check'?' iv-warn-text':item.status==='submit_error'?' iv-err-text':'');
    }
    function refreshAllStates(){
     for(const item of items)if(['ready','missing','check','split','submit_error'].includes(item.status))evaluateEntry(item);
     renderCommonStatus();
     renderProgress();
     renderQueue();
     updateDetailHeader();
    }
    const statusLabel={queued:'排队中',scanning:'识别中',ready:'可提交',missing:'待填必填项',check:'需核对',split:'待拆分',error:'识别失败',submitting:'上传中',submitted:'已提交',submit_error:'上传失败'};
    function counts(){
     const c={all:items.length,missing:0,check:0,ready:0,submitted:0,failed:0,scanning:0};
     for(const x of items){
      if(x.status==='missing')c.missing++;
      else if(x.status==='check'||x.status==='split')c.check++;
      else if(x.status==='ready')c.ready++;
      else if(x.status==='submitted')c.submitted++;
      else if(x.status==='error'||x.status==='submit_error')c.failed++;
      else if(x.status==='queued'||x.status==='scanning'||x.status==='submitting')c.scanning++;
     }
     return c;
    }
    function renderProgress(){
     const c=counts(),done=items.length-c.scanning;
     const pct=items.length?Math.round(done*100/items.length):0;
     progFill.style.width=pct+'%';
     progText.textContent='共 '+items.length+' 份发票 · 识别完成 '+done+'/'+items.length+
      '（可提交 '+c.ready+(c.missing?' · 待填必填项 '+c.missing:'')+' · 需核对 '+c.check+' · 已提交 '+c.submitted+(c.failed?' · 失败 '+c.failed:'')+'）';
     retryFailedBtn.hidden=!c.failed;
     const totalInv=items.reduce((s,x)=>s+entryInvoiceCount(x),0);
     const totalAmt=items.reduce((s,x)=>s+entryAmount(x),0);
     const readyCount=items.filter(x=>x.status==='ready'&&x.doc).length;
     const pendingCount=items.filter(x=>['ready','missing','check','submit_error'].includes(x.status)&&x.doc).length;
     const parts=['已识别 '+totalInv+' 张发票','票面合计 ¥'+totalAmt.toFixed(2),'可提交 '+readyCount+' 份'];
     if(c.missing)parts.push('待填必填项 '+c.missing+' 份');
     if(c.check)parts.push('需核对 '+c.check+' 份');
     summaryText.textContent=parts.join(' · ');
     if(submittingBatch){
      submitAllBtn.textContent='正在批量上传…';
     }else if(c.scanning>0){
      submitAllBtn.textContent='正在识别（'+done+'/'+items.length+'）…';
     }else if(readyCount>0){
      submitAllBtn.textContent='一键批量上传（'+readyCount+' 份）';
     }else if(c.missing>0){
      submitAllBtn.textContent='一键批量上传（待填必填 '+c.missing+' 份）';
     }else if(pendingCount>0){
      submitAllBtn.textContent='一键批量上传（需核对 '+pendingCount+' 份）';
     }else{
      submitAllBtn.textContent='暂无待上传发票';
     }
     const shouldDisable=submittingBatch||!pendingCount||c.scanning>0;
     submitAllBtn.dataset.lockDisabled=shouldDisable?'1':'';
     submitAllBtn.disabled=shouldDisable;
     myBtn.hidden=!submittedAny;
     doneBtn.hidden=!submittedAny;
    }
    function renderQueue(){
     const c=counts();
     filterBar.replaceChildren();
     [['all','全部',c.all],['missing','待填必填项',c.missing],['check','需核对',c.check],['ready','可提交',c.ready],['submitted','已提交',c.submitted],['failed','失败',c.failed]].forEach(([k,label,n])=>{
      const pill=el('button',label+' '+n,'iv-qfilter'+(activeFilter===k?' active':''));pill.type='button';
      pill.onclick=()=>{activeFilter=k;renderQueue()};
      filterBar.append(pill);
     });
     const filtered=items.filter(x=>{
      if(activeFilter==='all')return true;
      if(activeFilter==='missing')return x.status==='missing';
      if(activeFilter==='check')return x.status==='check'||x.status==='split';
      if(activeFilter==='ready')return x.status==='ready';
      if(activeFilter==='submitted')return x.status==='submitted';
      if(activeFilter==='failed')return x.status==='error'||x.status==='submit_error';
      return true;
     });
     queueList.replaceChildren();
     if(!filtered.length){queueList.append(msg('当前筛选下无文件'));return}
     filtered.forEach(item=>{
      const card=el('div','','iv-queue-item st-'+item.status+(item.id===selectedId?' active':''));
      card.onclick=()=>{selectedId=item.id;renderQueue();renderDetail()};
      const top=el('div','','iv-qi-top');
      top.append(el('span',item.file.name,'iv-qi-name'),el('span',statusLabel[item.status]+(item.status==='scanning'?' '+item.progress+'%':''),'iv-qi-badge'));
      const sub=el('div','','iv-qi-sub');
      if(item.editors.length){
       const amt=entryAmount(item),cnt=entryInvoiceCount(item);
       const base=item.editors.length+' 页 · '+cnt+' 张发票 · ¥'+amt.toFixed(2);
       if(item.message){
        sub.textContent=item.message;
       }else if(item.status==='missing'){
        const reqNames=[...item.missingCommon,...item.missingPageRule];
        sub.textContent=base+' · 缺：'+reqNames.join('、');
       }else if(item.status==='check'){
        const issues=[...item.missingOcr,...item.missingCommon,...item.missingPageRule];
        sub.textContent=issues.length?base+' · 核对：'+issues.join('、'):base;
       }else{
        sub.textContent=base;
       }
      }else{
       sub.textContent=item.message||formatBytes(item.file.size);
      }
      const ops=el('div','','iv-qi-ops');
      if(item.status==='error'){
       const rBtn=el('button','重试','iv-link-btn');rBtn.type='button';
       rBtn.onclick=e=>{e.stopPropagation();item.status='queued';item.progress=0;item.message='';renderAll();pumpScans()};
       ops.append(rBtn);
      }
      if(item.status!=='submitted'&&item.status!=='submitting'){
       const rm=el('button','移除','iv-link-btn');rm.type='button';
       rm.onclick=e=>{
        e.stopPropagation();item.removed=true;
        if(item.job){post('cancel',{job:item.job}).catch(()=>{});activeJobs.delete(item.job)}
        const idx=items.indexOf(item);if(idx>=0)items.splice(idx,1);
        if(selectedId===item.id)selectedId=items[0]?.id||null;
        renderAll();
       };
       ops.append(rm);
      }
      card.append(top,sub);if(ops.childElementCount)card.append(ops);
      queueList.append(card);
     });
    }
    function renderDetail(force=false){
     const item=items.find(x=>x.id===selectedId);
     if(!item){
      detailSubtitleEl=null;detailRenderedKey='';
      rightCol.replaceChildren(box(msg('请在左侧选择一份发票查看识别结果与原件预览。')));
      return;
     }
     if(item.status==='queued'||item.status==='scanning'){
      detailSubtitleEl=null;detailRenderedKey='';
      rightCol.replaceChildren(box(el('h3',item.file.name),msg((item.message||'正在排队等待识别…')+' · '+item.progress+'%')));
      return;
     }
     if(item.status==='error'){
      detailSubtitleEl=null;detailRenderedKey='';
      const b=box(el('h3',item.file.name),msg(item.message||'识别失败','iv-err-text'),
       btn('重新识别此文件',()=>{item.status='queued';item.progress=0;item.message='';renderAll();pumpScans()},true));
      rightCol.replaceChildren(b);return;
     }
     const nextKey=item.id+':'+item.doc+':'+(item.status==='submitted'||item.status==='submitting'?'ro':'rw');
     if(!force&&detailRenderedKey===nextKey&&detailSubtitleEl&&detailSubtitleEl.isConnected){
      updateDetailHeader();
      return;
     }
     const header=el('div','','iv-detail-head');
     const titleWrap=el('div','','iv-detail-title');
     detailSubtitleEl=msg(detailHintText(item));
     titleWrap.append(el('h3',item.file.name),detailSubtitleEl);
     updateDetailHeader();
     const actions=row();
     if(item.status!=='submitted'&&item.status!=='submitting'){
      actions.append(btn('重新识别',async()=>{
       if(item.job){await post('cancel',{job:item.job}).catch(()=>{});activeJobs.delete(item.job)}
       item.editors=[];item.doc=null;item.status='queued';item.progress=0;item.message='';
       renderAll();pumpScans();
      }),btn('单独提交此份',()=>submitSingle(item,true),true));
     }
     header.append(titleWrap,actions);
     const splitPreview=el('div','','iv-grid iv-batch-grid');
     const img=el('img','','iv-preview');
     img.alt='原件预览';img.onerror=()=>{img.alt='此格式暂不支持在线预览，请对照本地原件'};
     img.onclick=()=>img.classList.toggle('zoomed');
     const previewBox=box(img);previewBox.classList.add('iv-preview-box');
     const editorHost=box();editorHost.classList.add('iv-editor-box');
     splitPreview.append(previewBox,editorHost);
     const pager=el('div','','iv-detail-pager');
     const indicator=el('strong');
     function showPage(j){
      item.pageIndex=Math.min(item.editors.length-1,Math.max(0,j));
      indicator.textContent='第 '+(item.pageIndex+1)+' / '+item.editors.length+' 页';
      img.src=url('page',item.doc,item.pageIndex+1)+'&preview=1';
      editorHost.replaceChildren(item.editors[item.pageIndex].panel);
     }
     if(item.editors.length>1){
      pager.append(btn('上一页',()=>showPage(item.pageIndex-1)),indicator,btn('下一页',()=>showPage(item.pageIndex+1)));
     }
     detailRenderedKey=nextKey;
     rightCol.replaceChildren(header,splitPreview);
     if(pager.childElementCount)rightCol.append(pager);
     showPage(item.pageIndex);
    }
    function renderAll(){renderCommonStatus();renderProgress();renderQueue();renderDetail()}
    moreInput.onchange=()=>{
     const incoming=Array.from(moreInput.files||[]);moreInput.value='';
     const seen=new Set(items.map(x=>fileKey(x.file)));
     for(const f of incoming){
      const dot=f.name.lastIndexOf('.'),ext=dot>0?f.name.slice(dot).toLowerCase():'';
      if(!acceptedExts.has(ext)||seen.has(fileKey(f)))continue;
      seen.add(fileKey(f));items.push(createEntry(f));
     }
     if(!selectedId&&items.length)selectedId=items[0].id;
     renderAll();pumpScans();
    };
    for(const f of initialBatch)items.push(createEntry(f));
    if(items.length)selectedId=items[0].id;
    renderAll();pumpScans();
   }
   return true;
  }
  return {attach,watch,reset,offer,sync};
 }


 async function settings(host,id,all){
  all=all||await post('folders');
  const folder=all.folders.find(f=>f.id===id);
  if(!folder)throw Error('当前目录尚未授权');
  const data=await post('policy',{folder:id}),o=data.options,fields={},wrap=box(el('h3',folder.path));
  host.append(wrap);
  const publishBox=box(el('h3','投稿、资料与演示文件'));
  const publication=data.can_publish?field(publishBox,'普通用户上传后',data.publication,{inherit:'继承上级（'+(data.inherited_publication==='direct'?'直接发布':'需要审核')+'）',manual:'需要投稿审核',direct:'免审核 · 直接发布'}):null;
  if(publication){
   const status=msg('');
   const save=btn('保存发布规则',async()=>{
    const res=await post('policy',{folder:id,publication:publication.value});
    status.textContent=res.effective==='direct'?'已保存，新上传的文件直接发布。':'已保存，新上传的文件需要审核。';
    win.dispatchEvent(new win.Event('cabin-invoice-policy'));
   },true);
   publishBox.append(msg('管理员上传后直接发布。免审不改变目录访问权限、文件类型限制和发票核验。子目录默认继承。'),row(save,status));
   wrap.append(publishBox);
  }
  if(!folder.caps.some(k=>['invoice_ocr','invoice_cost','invoice_verify'].includes(k)))return;

  const invHeader=el('div','','iv-rule-intro');
  invHeader.append(el('h3','发票识别与核验'),
   msg((data.inherited?'当前规则继承自上级目录。':'当前目录已独立配置发票规则。')+'子目录默认继承，修改后点击底部「保存规则」生效。'));
  wrap.append(invHeader);

  const canOcr=folder.caps.includes('invoice_ocr');
  const canVerify=folder.caps.includes('invoice_verify');
  const canCost=folder.caps.includes('invoice_cost');

  // Group 1: Checkboxes (toggles) grouped together
  if(canOcr||canVerify){
   const toggleGroup=el('section','','iv-rule-group');
   toggleGroup.append(el('h4','功能开关（勾选控制）'),msg('集中控制识别、百度云端补充、强制核验与投稿审核开关。'));
   const toggleGrid=el('div','','iv-toggle-grid');
   const addToggle=(k,label)=>{fields[k]=field(toggleGrid,label,o[k],null,'checkbox')};
   if(canOcr){
    addToggle('ocr','允许识别填写');
    addToggle('cloud','允许百度云端补充');
   }
   if(canVerify){
    addToggle('verify','强制 OCR 与核验');
    addToggle('manual','发票遵循目录投稿审核（关闭则验真后自动入库）');
   }
   toggleGroup.append(toggleGrid);
   wrap.append(toggleGroup);
  }

  // Group 2: Strategy dropdowns grouped together (removed 关联目录; scope only site/folder)
  if(canOcr||canVerify){
   const selectGroup=el('section','','iv-rule-group');
   selectGroup.append(el('h4','识别与核验策略（下拉选择）'),msg('统一配置上传范围、核验严格度、查重与异常票据处理策略。'));
   const selectGrid=el('div','','iv-fields');
   const addSelect=(k,label,choices)=>{fields[k]=field(selectGrid,label,o[k],choices)};
   if(canOcr){
    addSelect('material','上传范围',{only:'仅发票',mixed:'发票与附件混合',any:'另允许独立附件'});
   }
   if(canVerify){
    addSelect('mode','核验策略',{smart:'智能',strict:'严格',loose:'宽松'});
    addSelect('duplicate','重复处理',{review:'人工复核',block:'禁止重复',link:'关联留档'});
    addSelect('scope','查重范围',{site:'全站',folder:'当前目录'});
    addSelect('void','作废或全额红冲',{hold:'异常复核',reject:'拒绝入库'});
    addSelect('partial','部分红冲',{hold:'异常复核',reject:'拒绝入库'});
   }
   selectGroup.append(selectGrid);
   wrap.append(selectGroup);
  }

  // Group 3: Naming rule field mappings (dropdowns)
  const maps={};
  if(canOcr&&data.fields.length){
   const mapGroup=el('section','','iv-rule-group');
   mapGroup.append(el('h4','命名规则字段映射（下拉选择）'),msg('指定文件夹命名规则中的各字段由哪一项票面信息自动填充。'));
   const mapGrid=el('div','','iv-fields');
   for(const f of data.fields)maps[f.key]=field(mapGrid,'字段 · '+f.label,o.mapping[f.key]||'auto',
    {auto:'自动匹配',common:'公共信息',page:'逐页手填',...data.labels});
   mapGroup.append(mapGrid);
   wrap.append(mapGroup);
  }

  // Group 4: Templates & numeric thresholds (inputs)
  const numGroup=el('section','','iv-rule-group');
  numGroup.append(el('h4','模板与数值限额（文本 / 数值输入）'),msg('限额填 0 表示不额外限制该目录的云端调用次数或费用。'));
  const numGrid=el('div','','iv-fields');
  const addInput=(k,label,type='text')=>{fields[k]=field(numGrid,label,o[k],null,type)};
  if(canOcr)addInput('template','多票汇总模板 · {公共字段} {张数} {合计}');
  if(canVerify){
   addInput('interval','复验间隔（天，0 关闭）','number');
   addInput('retention','未提交原件保留天数','number');
  }
  if(canCost){
   addInput('daily','每日云端调用上限（0 不限）','number');
   addInput('budget','每月估算上限（元，0 不限）','number');
  }
  numGroup.append(numGrid);
  if(canCost){
   const u=await post('usage',{folder:id});
   numGroup.append(msg('本目录本月已调用 '+u.used.calls+' 次 · 估算 ¥'+u.used.estimate+(u.alert?' · 已达到 '+u.alert+'% 预警线':'')));
  }
  wrap.append(numGroup);

  const grants=JSON.parse(JSON.stringify(data.grants));
  if(api.getUser().is_superuser&&all.staff.length){
   const area=box(el('h3','目录级授权')),choice=field(area,'管理员',all.staff[0].id,Object.fromEntries(all.staff.map(a=>[a.id,a.username]))),group=el('div','','iv-fields');
   area.append(msg('需先在用户管理中授予相应功能。此处限定授权目录，可覆盖父目录设置。'),group);wrap.append(area);
   choice.onchange=()=>{
    group.replaceChildren();const rights=grants[choice.value]||(grants[choice.value]={});
    for(const [k,label] of Object.entries(all.caps)){
     const input=field(group,label,String(rights[k]??''),{'':'继承',true:'允许',false:'禁止'});
     input.onchange=()=>{if(input.value==='')delete rights[k];else rights[k]=input.value==='true'};
    }
   };choice.onchange();
  }
  const note=msg('');
  const actionRow=row(btn('保存规则',async()=>{
   const options={};
   for(const [k,v] of Object.entries(fields))options[k]=v.type==='checkbox'?v.checked:v.type==='number'?Number(v.value):v.value;
   if(canOcr)options.mapping=Object.fromEntries(Object.entries(maps).filter(([,v])=>v.value!=='auto').map(([k,v])=>[k,v.value]));
   await post('policy',{folder:id,...(Object.keys(options).length?{options}:{}),...(publication?{publication:publication.value}:{}),...(api.getUser().is_superuser?{grants:Object.fromEntries(Object.entries(grants).filter(([,v])=>Object.keys(v).length))}:{})});
   note.textContent='设置已保存';
   win.dispatchEvent(new win.Event('cabin-invoice-policy'));
  },true));
  if(api.getUser().is_superuser)actionRow.append(btn('恢复继承',async()=>{
   await post('policy',{folder:id,inherit:true});wrap.remove();await settings(host,id,all);
   win.dispatchEvent(new win.Event('cabin-invoice-policy'));
  }));
  actionRow.append(note);
  wrap.append(actionRow);
 }

 async function runForegroundVerify(targets,title,onFinished){
  if(!targets||!targets.length)return;
  const d=popup(title||'发票真伪核验进度','iv-modal-compact');
  const wrap=el('div','','iv-verify-modal');
  const summaryBox=el('div','','iv-verify-summary');
  const statusLine=el('div','准备开始核验，共 '+targets.length+' 张发票…','iv-progress-text');
  const track=el('div','','iv-progress-track'),fill=el('div','','iv-progress-fill');
  track.append(fill);
  const logList=el('div','','iv-verify-log');
  let stopped=false,passed=0,abnormal=0,failed=0,done=0;
  const stopBtn=btn('停止剩余验真',()=>{stopped=true;stopBtn.disabled=true;stopBtn.textContent='正在停止…'});
  const okBtn=btn('知道了',()=>d.close(),true);okBtn.hidden=true;
  const footer=el('div','','iv-modal-footer');
  const footNote=el('span','请勿关闭窗口，系统正在逐张调用百度发票验真接口…','iv-footer-hint');
  footer.append(footNote,row(stopBtn,okBtn));
  wrap.append(summaryBox,statusLine,track,logList,footer);
  d.append(wrap);
  const rows=new Map();
  targets.forEach(item=>{
   const itemRow=el('div','','iv-verify-item');
   const head=el('div','','iv-vi-head');
   const nameText=(item.name||('发票 #'+item.id))+(item.page?' · P'+item.page:'');
   const numText=item.number||'';
   head.append(el('span',nameText+(numText?'（'+numText+'）':''),'iv-vi-name'),el('span','等待中','iv-pill'));
   const detail=el('div','','iv-vi-msg');
   itemRow.append(head,detail);logList.append(itemRow);
   rows.set(item.id,{row:itemRow,pill:head.lastChild,detail});
  });
  function updateSummary(finished){
   const pct=Math.round(done*100/targets.length);
   fill.style.width=pct+'%';
   summaryBox.replaceChildren(
    ...[
     ['总计',String(targets.length)],
     ['已完成',done+' / '+targets.length],
     ['核验通过',String(passed)],
     ['检出异常',String(abnormal)],
     ['调用失败',String(failed)]
    ].map(([k,v])=>{const c=el('div');c.append(el('small',k),el('strong',v));return c})
   );
   if(finished){
    statusLine.textContent=(stopped?'已停止剩余验真：':'全部验真已完成：')+
     '核验通过 '+passed+' 张 · 检出异常 '+abnormal+' 张 · 调用失败 '+failed+' 张';
    footNote.textContent=failed?'部分发票调用百度接口失败，请对照下方具体报错检查百度控制台权限或票面参数。':'已实时同步最新核验状态与核验日期。';
    stopBtn.hidden=true;okBtn.hidden=false;
   }
  }
  updateSummary(false);
  for(let i=0;i<targets.length;i++){
   if(!d.open||stopped)break;
   const item=targets[i],ui=rows.get(item.id);
   statusLine.textContent='正在核验第 '+(i+1)+' / '+targets.length+' 张：'+(item.name||'')+(item.number?'（'+item.number+'）':'');
   ui.pill.textContent='验真中…';ui.pill.className='iv-pill iv-pill-accent';
   ui.row.scrollIntoView({block:'nearest'});
   try{
    const reply=await post('verify',{id:item.id});
    done++;
    if(reply.state==='accepted'){
     passed++;
     ui.pill.textContent=reply.state_label||'核验通过';ui.pill.className='iv-pill iv-pill-ok';
     ui.detail.textContent=reply.reason||'核验通过';
    }else{
     abnormal++;
     ui.pill.textContent=reply.state_label||reply.state;ui.pill.className='iv-pill iv-pill-warn';
     ui.detail.textContent=reply.reason||'核验状态异常';
    }
   }catch(e){
    done++;failed++;
    ui.pill.textContent='调用失败';ui.pill.className='iv-pill iv-pill-warn';
    ui.detail.textContent=e.message||'百度接口调用失败';
    ui.detail.classList.add('iv-err-text');
   }
   updateSummary(false);
  }
  updateSummary(true);
  if(onFinished){try{await onFinished()}catch(_){}}
 }

 async function listing(host,mine=false,all=null,initial='',mode='overview'){
  const pane=box(),subtabs=el('div','','iv-subtabs'),filters=el('div','','iv-fields'),body=el('div','','iv-scroll'),summary=el('div','','iv-summary'),pager=row();
  const feedback=msg('','iv-feedback'),bulkBar=el('div','','iv-bulk-bar');bulkBar.hidden=true;
  host.append(pane);
  const subDefs=[
   ['issues','全部异常与待处理'],
   ['approval','待投稿审核'],
   ['abnormal','异常复核'],
   ['duplicate_all','重复发票'],
   ['retry','暂存与重试'],
   ['history','历史复验']
  ];
  const subBtns=new Map();
  if(!mine&&mode==='review'){
   subDefs.forEach(([k,label])=>{
    const b=el('button','','iv-subtab');b.type='button';
    const textSpan=el('span',label),badge=el('span','0','iv-badge');
    b.append(textSpan,badge);
    b.onclick=()=>{state.value=k;page=1;syncSubtabs();load()};
    subBtns.set(k,{btn:b,badge});subtabs.append(b);
   });
  }
  const q=field(filters,'查找票据或项目'),state=field(filters,'处理状态','',{'':'全部记录'}),limit=field(filters,'每页条数',30,{30:30,50:50,100:100,200:200});
  q.placeholder='票号、购销双方、税号、上传人';
  const extra=el('details'),more=el('div','','iv-fields'),opts={};
  extra.append(el('summary','高级查询'),more);
  for(const [k,v] of Object.entries({from:'开票起始',to:'开票截止',uploadFrom:'上传起始',uploadTo:'上传截止',min:'最低金额',max:'最高金额'}))
   opts[k]=field(more,v,'',null,['min','max'].includes(k)?'number':'date');
  if(all)opts.folder=field(more,'所在目录','',{'':'全部授权目录',...Object.fromEntries(all.folders.map(f=>[f.id,f.path]))});
  let page=1,seq=0,first=true;
  const selectedRows=new Map();
  const bulkCount=el('strong','');
  const bulkVerifyBtn=btn('批量验真',async()=>{
   const verifiable=Array.from(selectedRows.values()).filter(x=>x.can_verify);
   if(!verifiable.length)return;
   if(!win.confirm('确认对选中的 '+verifiable.length+' 条发票逐一调用百度发票验真 API？'))return;
   selectedRows.clear();updateBulk();
   await runForegroundVerify(verifiable,'批量发票验真进度',load);
  },true);
  const bulkClearBtn=btn('取消勾选',()=>{selectedRows.clear();updateBulk();body.querySelectorAll('input[type=checkbox]').forEach(c=>{c.checked=false;c.indeterminate=false})});
  bulkBar.append(bulkCount,bulkVerifyBtn,bulkClearBtn);
  const batchDeleteBtn=btn('批量删除',async()=>{
   const deletable=Array.from(selectedRows.values()).filter(x=>x.can_delete);
   if(!deletable.length)return;
   const docMap=new Map();
   deletable.forEach(r=>{if(!docMap.has(r.doc))docMap.set(r.doc,r)});
   let pubCount=0,unpubCount=0;
   docMap.forEach(r=>{if(r.published)pubCount++;else unpubCount++});
   const detailParts=[];
   if(pubCount)detailParts.push(pubCount+' 份已发布文件将同步从对应文件夹与发票管理中移入回收站');
   if(unpubCount)detailParts.push(unpubCount+' 份未入库异常/重复记录将被彻底清理');
   if(!win.confirm('确认批量删除选中的 '+docMap.size+' 份发票文件（涉及 '+deletable.length+' 条勾选明细）？\n\n'+detailParts.join('；')+'。'))return;
   const res=await post('delete',{ids:deletable.map(r=>r.id)});
   selectedRows.clear();updateBulk();
   const msgs=[];
   if(res.trashed)msgs.push('移入回收站 '+res.trashed+' 份');
   if(res.deleted)msgs.push('彻底清理 '+res.deleted+' 份');
   feedback.textContent='批量删除完成：共处理 '+res.total_docs+' 份文件（'+(msgs.join('，')||'0 份')+'）。';
   await load();
  },'iv-danger');
  batchDeleteBtn.disabled=true;
  function updateBulk(){
   const total=selectedRows.size;
   const verifiableCount=Array.from(selectedRows.values()).filter(x=>x.can_verify).length;
   const deletableCount=Array.from(selectedRows.values()).filter(x=>x.can_delete).length;
   bulkBar.hidden=!verifiableCount;
   bulkCount.textContent='已勾选 '+total+' 条（其中可验真 '+verifiableCount+' 条）';
   bulkVerifyBtn.textContent='批量验真（'+verifiableCount+' 条）';
   batchDeleteBtn.disabled=!deletableCount;
   batchDeleteBtn.textContent=deletableCount?'批量删除（'+deletableCount+'）':'批量删除';
  }
  function syncSubtabs(){
   const current=first?initial:state.value;
   subBtns.forEach(({btn:b},k)=>b.classList.toggle('active',current===k));
  }
  const search=()=>{page=1;selectedRows.clear();updateBulk();return load()};
  const actionRow=row(btn('查询',search,true),btn('刷新',()=>load()),btn('清空条件',()=>{
   q.value='';state.value=mode==='review'?'issues':'';Object.values(opts).forEach(x=>x.value='');syncSubtabs();return search();
  }));
  if(!mine)actionRow.append(batchDeleteBtn);
  if(!mine&&mode==='review')pane.append(subtabs);
  pane.append(summary,filters,extra,actionRow,bulkBar,feedback,body,pager);
  state.onchange=()=>syncSubtabs();
  q.onkeydown=e=>{if(e.key==='Enter')pane.querySelector('.iv-main').click()};
  async function load(){
   const ticket=++seq;
   const activeState=first?initial:state.value;
   const res=await post('list',{mine,page,limit:limit.value,q:q.value,state:activeState,
    ...Object.fromEntries(Object.entries(opts).map(([k,v])=>[k,v.value]))});
   if(ticket!==seq)return;
   if(first){
    for(const [k,v] of Object.entries({issues:'全部异常与待处理',abnormal:'异常复核',duplicate_all:'重复发票',unverified:'已入库 · 未验真',history:'有查验记录',...res.states})){
     const opt=el('option',v);opt.value=k;state.append(opt)
    }
    first=false;state.value=initial;
   }
   syncSubtabs();
   if(res.tab_counts){
    const tc=res.tab_counts;
    const map={issues:tc.issues,approval:tc.approval,abnormal:tc.abnormal,duplicate_all:tc.duplicate,retry:tc.retry,history:tc.history};
    subBtns.forEach(({badge},k)=>{badge.textContent=String(map[k]??0)});
   }
   page=res.page;
   const s=res.stats;
   summary.replaceChildren(...Object.entries({明细:s.total,已入库:s.ok,待处理:s.waiting,重复:s.duplicate,异常:s.abnormal,有效金额:'¥'+Number(s.amount||0).toFixed(2)})
    .map(([k,v])=>{const a=el('div');a.append(el('small',k),el('strong',v));return a}));
   const showCheck=!mine&&res.items.some(r=>r.can_verify||r.can_delete);
   const table=el('table','','iv-table'),thead=el('thead'),head=el('tr'),tbody=el('tbody');
   let selectAll=null;
   if(showCheck){
    const th=el('th','','iv-col-check');
    selectAll=el('input');selectAll.type='checkbox';selectAll.setAttribute('aria-label','全选本页发票');
    th.append(selectAll);head.append(th);
   }
   for(const label of ['原件与页码','票号 / 开票日期','上传人','状态','票面 / 有效金额','最近核验','操作'])head.append(el('th',label));
   thead.append(head);table.append(thead,tbody);
   const pageSelectable=[];
   function syncSelectAll(){
    if(!selectAll)return;
    const hit=pageSelectable.filter(item=>selectedRows.has(item.id)).length;
    selectAll.checked=!!hit&&hit===pageSelectable.length;
    selectAll.indeterminate=!!hit&&hit<pageSelectable.length;
   }
   for(const r of res.items){
    const tr=el('tr'),cell=(value,hint,cls='')=>{const td=el('td',value,cls);if(hint)td.append(el('small',hint));tr.append(td);return td};
    const rowMeta={id:r.id,doc:r.doc,name:r.name,page:r.page,pages:r.pages,published:r.published,number:r.fields?.number||'',folder:r.folder,can_verify:r.can_verify,can_delete:r.can_delete};
    if(showCheck){
     const td=el('td','','iv-col-check');
     if(r.can_verify||r.can_delete){
      pageSelectable.push(rowMeta);
      if(selectedRows.has(r.id))selectedRows.set(r.id,rowMeta);
      const cb=el('input');cb.type='checkbox';cb.checked=selectedRows.has(r.id);cb.setAttribute('aria-label','选择 '+r.name);
      cb.onchange=()=>{if(cb.checked)selectedRows.set(r.id,rowMeta);else selectedRows.delete(r.id);updateBulk();syncSelectAll()};
      td.append(cb);
     }
     tr.append(td);
    }
    cell(r.name+' · P'+r.page,r.folder,'iv-col-left');
    cell(r.fields.number||'附件',r.fields.date);
    cell(r.owner,new Date(r.created).toLocaleDateString());
    cell(res.states[r.state],r.reason,'iv-status '+r.state);
    cell(r.amount??'—',r.effective??'未计入');
    cell(r.checked?new Date(r.checked).toLocaleDateString():'—',r.due?'复验 '+new Date(r.due).toLocaleDateString():'');
    const a=cell('','','iv-col-ops'),ops=el('div','','iv-ops-wrap');a.append(ops);
    if(!mine&&r.detail)ops.append(btn('详情',async()=>detail(r,res,load)));
    if(!mine&&r.can_verify)ops.append(btn(r.checked?'复验':'验真',async()=>{
     await runForegroundVerify([rowMeta],'发票真伪核验',load);
    }));
    if(r.original||mine&&['accepted','linked'].includes(r.state))ops.append(link('单页',url('page',r.doc,r.page)));
    if(r.original||mine&&r.stage==='released')ops.append(link('原件',url('original',r.doc)));
    if(!mine&&r.can_delete)ops.append(btn('删除',async()=>{
     const multiNote=r.pages>1?'（该文件共 '+r.pages+' 页，整份原件及全部页明细将一并移除）':'';
     const prompt=r.published
      ?'确认删除「'+r.name+'」'+multiNote+'？\n\n该文件将同步从所在目录「'+r.folder+'」与发票管理中移入回收站，恢复前不再计入统计与重复查重。'
      :'确认删除未入库记录「'+r.name+'」'+multiNote+'？\n\n该异常/重复记录及暂存原件将被彻底移除。';
     if(!win.confirm(prompt))return;
     const reply=await post('delete',{id:r.id});
     selectedRows.delete(r.id);updateBulk();
     feedback.textContent=reply.mode==='trashed'
      ?'已将「'+reply.name+'」移入回收站，并同步从所在文件夹与发票管理中移除。'
      :'已彻底删除未入库记录「'+reply.name+'」。';
     await load();
    },'iv-danger'));
    tbody.append(tr);
   }
   if(selectAll){
    selectAll.onchange=()=>{
     pageSelectable.forEach(item=>selectAll.checked?selectedRows.set(item.id,item):selectedRows.delete(item.id));
     tbody.querySelectorAll('td.iv-col-check input[type=checkbox]').forEach(c=>c.checked=selectAll.checked);
     updateBulk();syncSelectAll();
    };
    syncSelectAll();
   }
   updateBulk();
   body.replaceChildren(res.items.length?table:msg('当前范围暂无符合条件的记录'));
   const prev=btn('上一页',()=>{page--;return load()}),next=btn('下一页',()=>{page++;return load()});
   prev.disabled=page<=1;next.disabled=page>=res.pages;
   pager.replaceChildren(prev,msg(page+' / '+res.pages),next);
  }
  await load();
 }

 async function detail(r,res,reload){
  const data=await post('detail',{id:r.id}),d=popup('发票明细 · 第 '+r.page+' 页'),parts=el('div','','iv-grid');
  const info=box(el('h3',r.name),msg('初次入库 '+(r.booked??'—')+'　当前有效 '+(r.effective??'—')));
  if(r.original){
   const img=el('img','','iv-preview');img.src=url('page',r.doc,r.page)+'&preview=1';img.alt='原件请通过下载查看';
   img.onclick=()=>img.classList.toggle('zoomed');parts.append(box(img,link('下载原件',url('original',r.doc))));
  }else parts.className='';
  parts.append(info);d.append(parts);
  const table=el('table','','iv-table'),thead=el('thead'),head=el('tr'),tbody=el('tbody');
  for(const t of ['字段','OCR 初始值','提交值'])head.append(el('th',t));
  thead.append(head);table.append(thead,tbody);
  for(const [k,v] of Object.entries(res.labels)){
   const a=data.initial.data[k]||'',b=r.fields[k]||'';
   const tr=el('tr');tr.append(el('td',v),el('td',a,'iv-col-left'),el('td',b,'iv-col-left'+(a!==b?' iv-check':'')));tbody.append(tr);
  }
  info.append(table,el('h3','处理历史'));
  for(const e of data.events)info.append(msg(new Date(e.created).toLocaleString()+' · '+(e.actor__username||'系统')+' · '+e.note+
    (e.details.provider?' · '+e.details.provider.code+' '+e.details.provider.sign+' '+e.details.provider.message:'')+(e.details.offset?' · 冲红 '+e.details.offset:'')));
  if(r.review||r.can_verify||r.can_delete){
   const tools=box(),note=field(tools,'复核依据 / 人工查验记录（严格模式放行至少六字，立即验真可留空）'),offset=r.state==='partial'?field(tools,'已确认冲红金额'):null;
   const go=link('税务总局查验平台 ↗','https://inv-veri.chinatax.gov.cn/fpcygzfw/national-invoice-check');go.target='_blank';go.rel='noopener noreferrer';
   const actions=row(go);tools.append(actions);d.append(tools);
   if(r.can_verify){
    actions.append(btn(r.checked?'立即复验（百度API）':'立即验真（百度API）',async()=>{
     await post('verify',{id:r.id});d.close();await reload();
    },true));
   }
   if(r.review){
    for(const [action,label] of Object.entries({link:'关联留档',reject:'拒绝入库',pass:'确认复核通过'})){
     if(action==='link'&&r.state!=='duplicate'||action==='pass'&&!['partial','review','approval','retry','missing','archived'].includes(r.state))continue;
     actions.append(btn(label,async()=>{
      await post('review',{id:r.id,action,note:note.value,offset:offset?.value||''});d.close();await reload();
     },action==='pass'&&!r.can_verify));
    }
   }
   if(r.can_delete){
    actions.append(btn('删除票据',async()=>{
     if(!win.confirm('确认删除「'+r.name+'」'+(r.published?'并同步移入回收站？':'？')))return;
     await post('delete',{id:r.id});d.close();await reload();
    },'iv-danger'));
   }
  }
 }

 async function apiPanel(host){
  const r=await post('usage');
  const b=r.baidu||{};
  const engines=b.ocr_engines||{
   vat_invoice:'增值税发票识别（结构化字段）',
   general_basic:'通用文字识别（标准版）',
   general:'通用文字识别（标准含位置版）',
   accurate_basic:'通用文字识别（高精度版）',
   accurate:'通用文字识别（高精度含位置版）'
  };

  // Card 1: Baidu OCR API Engine & Credentials
  const ocrCard=box();
  const ocrHead=row(el('h3','百度智能云 OCR 接口调用'));
  const consoleLink=link('前往百度智能云控制台 ↗','https://console.bce.baidu.com/ai-engine/ocr/overview/index');
  consoleLink.target='_blank';consoleLink.rel='noopener noreferrer';
  ocrHead.append(consoleLink);
  const statusLine=el('div','','iv-api-status');
  function renderStatus(cfg){
   statusLine.replaceChildren(
    el('span',cfg.configured?(cfg.has_credentials?'已配置页面凭证（'+cfg.ak_hint+'）':'使用服务器环境变量凭证'):'尚未配置百度凭证',
     'iv-pill '+(cfg.configured?'iv-pill-ok':'iv-pill-warn')),
    el('span','当前 OCR 接口：'+(engines[cfg.ocr_engine]||cfg.ocr_engine),'iv-pill'),
    el('span',cfg.verify_configured?'发票验真凭证已就绪':'发票验真凭证未就绪','iv-pill '+(cfg.verify_configured?'iv-pill-ok':'iv-pill-warn'))
   );
  }
  renderStatus(b);
  const ocrGrid=el('div','','iv-fields');
  const engineSel=field(ocrGrid,'百度 OCR 识别接口',b.ocr_engine||'vat_invoice',engines);
  const akInput=field(ocrGrid,'API Key','');
  akInput.placeholder=b.has_credentials?'已加密保存（'+b.ak_hint+'），留空保持不变':'请输入百度智能云 API Key';
  const skInput=field(ocrGrid,'Secret Key','',null,'password');
  skInput.placeholder=b.has_credentials?'已加密保存，留空保持不变':'请输入百度智能云 Secret Key';
  const clearWrap=el('div');
  const clearCred=field(clearWrap,'清除已保存的页面凭证（恢复仅读取环境变量）',false,null,'checkbox');
  clearWrap.hidden=!b.has_credentials;
  const ocrResult=msg('','iv-feedback');
  const saveOcrBtn=btn('保存 OCR 接口与凭证',async()=>{
   const reply=await post('baidu',{ocr_engine:engineSel.value,ak:akInput.value,sk:skInput.value,clear_credentials:clearCred.checked});
   akInput.value='';skInput.value='';clearCred.checked=false;
   clearWrap.hidden=!reply.baidu.has_credentials;
   akInput.placeholder=reply.baidu.has_credentials?'已加密保存（'+reply.baidu.ak_hint+'），留空保持不变':'请输入百度智能云 API Key';
   skInput.placeholder=reply.baidu.has_credentials?'已加密保存，留空保持不变':'请输入百度智能云 Secret Key';
   renderStatus(reply.baidu);
   ocrResult.textContent='百度 OCR 配置已加密保存（当前接口：'+(engines[reply.baidu.ocr_engine]||reply.baidu.ocr_engine)+'）。';
  },true);
  const testOcrBtn=btn('测试连通性',async()=>{
   const reply=await post('baidu_test',{service:'ocr',ak:akInput.value,sk:skInput.value});
   ocrResult.textContent=reply.message;
  });
  ocrCard.append(ocrHead,statusLine,
   msg('密钥在服务端加密存储，不回传明文。选用 4 款「通用文字识别」时将提取文本后自动解析票面字段；选用「增值税发票识别」将直接返回结构化发票字段。'),
   ocrGrid,clearWrap,row(saveOcrBtn,testOcrBtn),ocrResult);

  // Card 2: Baidu Invoice Verification (vat_invoice_verification) & Batch Trigger
  const verifyCard=box(el('h3','百度发票真伪核验（vat_invoice_verification）'));
  verifyCard.append(msg('系统内置百度智能云「增值税发票验真」接口。目录开启强制核验时上传后自动验真；对于已入库但标记为「仅识别，未验真」的发票，管理员可在总览明细单行点击「验真」/勾选「批量验真」，或在此一键发起全站补验。'));
  const unverifiedNote=el('div','','iv-summary');
  const unverifiedStrong=el('strong',String(r.unverified_count||0));
  const uBox=el('div');uBox.append(el('small','当前已入库但未验真发票'),unverifiedStrong);
  const apiModeBox=el('div');apiModeBox.append(el('small','验真接口'),el('strong','vat_invoice_verification'));
  unverifiedNote.append(uBox,apiModeBox);
  const sepWrap=el('div');
  const sepVerify=field(sepWrap,'为发票验真使用独立 API Key / Secret Key（默认与上方 OCR 共用同一组凭证）',!!b.separate_verify,null,'checkbox');
  const verifyGrid=el('div','','iv-fields');
  const vakInput=field(verifyGrid,'验真 API Key','');
  vakInput.placeholder=b.has_verify_credentials?'已加密保存（'+b.verify_ak_hint+'），留空保持不变':'请输入验真应用 API Key';
  const vskInput=field(verifyGrid,'验真 Secret Key','',null,'password');
  vskInput.placeholder=b.has_verify_credentials?'已加密保存，留空保持不变':'请输入验真应用 Secret Key';
  const clearVerifyWrap=el('div');
  const clearVerifyCred=field(clearVerifyWrap,'清除独立验真凭证',false,null,'checkbox');
  const toggleVerifyFields=()=>{
   verifyGrid.hidden=!sepVerify.checked;
   clearVerifyWrap.hidden=!sepVerify.checked||!b.has_verify_credentials;
  };
  sepVerify.onchange=toggleVerifyFields;toggleVerifyFields();
  const verifyResult=msg('','iv-feedback');
  const saveVerifyBtn=btn('保存验真凭证设置',async()=>{
   const reply=await post('baidu',{separate_verify:sepVerify.checked,verify_ak:vakInput.value,verify_sk:vskInput.value,clear_verify_credentials:clearVerifyCred.checked});
   vakInput.value='';vskInput.value='';clearVerifyCred.checked=false;
   b.has_verify_credentials=reply.baidu.has_verify_credentials;
   b.verify_ak_hint=reply.baidu.verify_ak_hint;
   vakInput.placeholder=reply.baidu.has_verify_credentials?'已加密保存（'+reply.baidu.verify_ak_hint+'），留空保持不变':'请输入验真应用 API Key';
   vskInput.placeholder=reply.baidu.has_verify_credentials?'已加密保存，留空保持不变':'请输入验真应用 Secret Key';
   renderStatus(reply.baidu);toggleVerifyFields();
   verifyResult.textContent='验真凭证配置已保存。';
  });
  const testVerifyBtn=btn('测试验真凭证连通性',async()=>{
   const reply=await post('baidu_test',{service:'verify',ak:sepVerify.checked?vakInput.value:akInput.value,sk:sepVerify.checked?vskInput.value:skInput.value});
   verifyResult.textContent=reply.message;
  });
  const verifyAllBtn=btn('一键核验全部未验真发票（'+(r.unverified_count||0)+' 张）',async()=>{
   const listed=await post('verify',{list_unverified:true});
   if(!listed.items||!listed.items.length){
    verifyResult.textContent='当前没有待验真的发票。';
    unverifiedStrong.textContent='0';verifyAllBtn.disabled=true;
    return;
   }
   if(!win.confirm('确认对当前 '+listed.items.length+' 张未验真发票逐一调用百度发票验真接口？'))return;
   await runForegroundVerify(listed.items,'全站未验真发票核验进度',async()=>{
    const latest=await post('usage');
    const n=latest.unverified_count||0;
    unverifiedStrong.textContent=String(n);
    verifyAllBtn.textContent='一键核验全部未验真发票（'+n+' 张）';
    verifyAllBtn.disabled=!(n>0);
    verifyResult.textContent='全站核验流程已结束，当前剩余未验真发票 '+n+' 张。';
   });
  },true);
  verifyAllBtn.disabled=!(r.unverified_count>0);
  verifyCard.append(unverifiedNote,sepWrap,verifyGrid,clearVerifyWrap,row(verifyAllBtn,saveVerifyBtn,testVerifyBtn),verifyResult);

  // Card 3: Cloud Usage Statistics, Local Tools & Flexible Quota Limits
  const quotaCard=box(el('h3','全站云端用量与限额控制'));
  const usageMetrics=el('div','','iv-summary');
  [['本月调用次数',String(r.used.calls)],['今日调用次数',String(r.used.today)],['本月预估费用','¥'+r.used.estimate],
   ['本地解析环境',Object.entries(r.tools).map(([k,v])=>k+(v?' ✓':' ✗')).join(' · ')]].forEach(([k,v])=>{
   const item=el('div');item.append(el('small',k),el('strong',v));usageMetrics.append(item);
  });
  const limitGrid=el('div','','iv-fields'),inputs={};
  for(const [k,v] of Object.entries({daily:'每日调用上限（0 不限）',budget:'每月费用上限（元，0 不限）',ocrPrice:'OCR 单次估价（元，免费填 0）',verifyPrice:'验真单次估价（元，免费填 0）'}))
   inputs[k]=field(limitGrid,v,r.limits[k],null,'number');
  const limitResult=msg('','iv-feedback');
  quotaCard.append(usageMetrics,
   msg('使用百度免费额度时，可将单价和每月费用上限保持为 0（不拦截调用）；填写正数上限后将自动按日次数或月预算限流预警。'+(r.alert?' 当前已触发 '+r.alert+'% 预警线。':'')),
   limitGrid,
   row(btn('保存限额设置',async()=>{
    await post('usage',{limits:Object.fromEntries(Object.entries(inputs).map(([k,x])=>[k,x.value]))});
    limitResult.textContent='限额设置已保存。';
   },true),limitResult));

  host.append(ocrCard,verifyCard,quotaCard);
 }

 async function admin(host,subview){
  mount(host);
  const all=await post('folders'),buttons=row(),body=el('div'),choices=all.folders.filter(f=>all.can_publish||f.caps.some(k=>['invoice_verify','invoice_cost','invoice_ocr'].includes(k)));
  host.append(buttons,body);
  let initial=null;
  function section(label,display){
   const item=btn(label,async b=>{
    for(const child of buttons.children)child.classList.toggle('iv-main',child===b);
    const next=el('div');body.replaceChildren(next);await display(next);
   });buttons.append(item);initial=initial||item;
   return item;
  }
  const canList=api.getUser().is_superuser||all.folders.some(f=>f.caps.some(k=>['invoice_review','invoice_stats','invoice_original'].includes(k)));
  if(canList){
   section('总览与明细',next=>listing(next,false,all,'','overview'));
   const reviewTab=section('异常与复核',next=>listing(next,false,all,subview==='approval'?'approval':'issues','review'));
   if(subview==='approval')initial=reviewTab;
  }
  if(choices.length)section('文件夹规则',async next=>{
   const bar=box();
   const id=field(bar,'选择目录',choices[0].id,Object.fromEntries(choices.map(f=>[f.id,f.path]))),area=el('div');
   const load=btn('打开配置',async()=>{area.replaceChildren();await settings(area,id.value,all)});
   bar.append(row(load));next.append(bar,area);id.onchange=()=>load.click();load.click();
  });
  if(api.getUser().is_superuser)section('调用API',next=>apiPanel(next));
  if(initial)initial.click();else body.append(msg('暂无获授权的发票目录。'));
 }
 return {admin,setup};
}
