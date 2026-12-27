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
