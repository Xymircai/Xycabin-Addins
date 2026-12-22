function cabinPolicyBadges(doc,item,badges=doc.createElement("span")){
 badges.className="file-policy-badges";
 badges.replaceChildren();
 [
  ["password",item.download_status&&"已加密"],
  ["visibility",{direct:"可见受限",inherited:"继承可见度"}[item.visibility_status]]
 ].forEach(function([kind,label]){
  if(!label)return;
  var badge=doc.createElement("span");
  badge.className="file-policy-badge "+kind;
  badge.textContent=label;
  badges.append(badge);
 });
 return badges;
}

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
 var uploadDialog=$("upload-dialog"), uploadForm=$("upload-form"), selectedUploads=[], uploadRules=null;
 var drag=null, dragDestination=null, dragFeedback=$("drag-feedback"), dragFrame=0, pendingMove=null;
 $("list-controls").append(selection.element);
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
  busy=true;buttons();
  try{
   await api.request(endpoint+item.id+"/move/",{method:"POST",data:{parent:destination}});
   if(stamp===revision){
    pendingMove=null;notice("已移动 "+item.name);await load(page);
   }
  }catch(error){if(stamp===revision)notice(error.message,true)}
  finally{busy=false;buttons()}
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
  if(event.button!==0||event.pointerType==="touch"||event.target.closest("button,input,textarea,select")||!ready||busy)return;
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
  $("edit-title").textContent=deleting?T.learning_delete_title:item?T.learning_rename:T.learning_new_folder;
  $("edit-prompt").textContent=deleting?T.learning_delete_prompt.replace("{name}",function(){return item.name}):"";
  $("edit-prompt").hidden=!deleting;
  name.maxLength=item?.kind==="file"&&library!=="learning"?100:160;
  $("name-label").hidden=deleting;
  name.disabled=deleting;
  name.value=item&&!deleting?item.name:"";
  $("new-index-label").hidden=!!item;
  $("new-index").disabled=!!item;
  $("new-index").value="";
  $("edit-save").textContent=deleting?T.learning_delete:T.learning_save;
  editError("");
  editor.showModal();
  if(deleting)$("edit-cancel").focus();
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
    busy=true;buttons();
    try{
     var result=await api.request(endpoint+item.id+"/",{method:"PATCH",data:{index_number:value}});
     if(stamp!==revision)return;
     if(grouping[0]==="index"&&chosenGroup===item.index_number)chosenGroup=result.item.index_number;
     notice("索引号已保存");
     await load(page);
     if(focus)list.querySelector('[data-index-id="'+item.id+'"]')?.focus({preventScroll:true});
    }catch(error){if(stamp===revision)notice(error.message,true)}
    finally{busy=false;buttons()}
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
   select.append(selection.add(item));
   main.append(glyph,title);first.append(main);actions.append(controls);
   var date=node("td","","learning-col-modified");date.append(modified);
   row.append(select,indexCell(item,row),first,date,node("td",item.file_type||"无扩展名"),
    node("td",cabinFolderSizeLabel(item),"learning-col-size"),node("td",item.owner||"未记录"));
   row.append(actions);
   list.append(row);
  });
  if(!items.length)list.append(tableMessage(search.value.trim()||chosenGroup!==null||resourceGroup.value?T.learning_no_match:T.learning_empty,"learning-empty"));
  motion.enter(list);
 }
 async function load(number){
  var ticket=++getTicket;
  selection.reset();
  var params=new win.URLSearchParams({page:number,q:search.value.trim(),sort:sortKey,direction:direction});
  if(folder)params.set("parent",folder);
  grouping.forEach(function(field){params.append("group",field);params.append("group_order",groupDirection(field))});
  if(chosenGroup!==null)params.set("group_value",chosenGroup);
  if(library!=="learning"&&resourceGroup.value)params.set("resource_group",resourceGroup.value);
  list.setAttribute("aria-busy","true");
  try{
   var data=await api.request(endpoint+"?"+params);
   if(ticket!==getTicket)return;
   page=data.page;
   uploadRules=data.upload_rules||null;
   ready=true;
   breadcrumbs(data.trail);
   if(library==="learning")renderGroups(data.groups);
   renderResourceGroups(data.resource_groups);
   renderItems(data);
   $("pager").hidden=data.pages<=1;
   $("page-count").textContent=page+" / "+data.pages;
   $("prev").disabled=page<=1;
   $("next").disabled=page>=data.pages;
  }catch(error){
   if(ticket!==getTicket)return;
   var failure=node("p",error.message,"learning-empty submission-error");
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
  isAdmin=!!user?.is_admin;
  userId=identity;active=visible;folder=destination;
  $("gate").hidden=!!userId;
  $("workspace").hidden=!userId;
  $("login").hidden=!api.isOnline();
  $("gate-text").textContent=api.isOnline()?T.learning_guest:T.learning_offline;
  if(reset){
   revision++;getTicket++;
   clearDrag();closeGroupPanel(false);
   win.clearTimeout(searchTimer);
   if(editor.open)editor.close();
   if(preview.open)preview.close();
   if(uploadDialog.open)uploadDialog.close();
   $("workspace").classList.remove("learning-file-drag");
   search.value="";input.value="";ready=false;uploadRules=null;chosenGroup=null;
   selection.reset();
   $("trail").replaceChildren();$("pager").hidden=true;$("up").hidden=true;
   list.replaceChildren(tableMessage(T.learning_loading,"learning-empty"));
   notice("");buttons();
  }
  if(active&&userId&&reset)load(1);
 }
 function downloadSelected(items,source){downloadArchive(items,source)}
 function downloadArchive(items,source){
  if(!items.length||busy||!ready)return;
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
  busy=true;buttons();
  try{
   var result=await api.request(endpoint+"batch-delete/",{method:"POST",data:{items:items.map(function(item){return item.id})}});
   if(stamp!==revision)return;
   if(library!=="learning")items.forEach(function(item){
    if(item.kind==="file"&&result.items.some(function(entry){return entry.id===item.id&&entry.ok}))onResourceChange(item.resource);
   });
   var feedback=cabinBatchResult(items,result.items,"已移入回收站");
   notice(feedback.message,feedback.failed);
   await load(page);
  }catch(error){if(stamp===revision)notice(error.message,true)}
  finally{busy=false;buttons()}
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
  if(!item)options.data.index_number=$("new-index").value;
  busy=true;buttons();editError("");
  try{
   await api.request(url,options);
   if(stamp!==revision)return;
   editor.close();
   if(item?.kind==="file"&&library!=="learning")onResourceChange(item.resource,operation.remove?null:options.data.name.trim());
   notice(operation.remove?T.learning_removed:T.learning_saved);
   if(!item)search.value="";
   await load(item?page:1);
  }catch(error){
   if(stamp===revision)editError(error.message);
  }finally{busy=false;buttons()}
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
  return ready&&!busy&&!uploading&&(library==="learning"||!!uploadRules);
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
 function showUploads(files){
  if(!canUpload()||uploadDialog.open||!files.length)return;
  var fields=$("upload-fields"), catalog=library!=="learning";
  fields.replaceChildren();
  $("upload-location").textContent=$("trail").textContent.trim()||libraryTitle;
  selectedUploads=files.map(function(file){
   var entry=node("fieldset","","learning-upload-entry");
   entry.append(node("legend",file.name));
   var fileType=catalog?uploadTypeField(entry,file):null;
   var title=catalog?uploadField(entry,"资源名称","input",file.name.slice(0,100),100,true):null;
   var details=uploadDetails(file);
   var version=details?uploadField(entry,"版本号","input","",40,true):null;
   if(version)version.placeholder="例如 1.0.5";
   var index=details?uploadField(entry,"索引号","input","",64,true):null;
   var description=details?uploadField(entry,"资源简介","textarea","",400,true):null;
   if(!details)entry.append(node("small","该文件类型无需填写版本号、索引号或资源简介。","upload-hint"));
   fields.append(entry);
   return {file:file,title:title,version:version,index:index,description:description,fileType:fileType,details:details};
  });
  $("upload-review").hidden=library==="learning"&&isAdmin;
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
  if(!canUpload()||!selectedUploads.length||!uploadForm.reportValidity())return;
  var files=selectedUploads.map(function(entry){
   return {file:entry.file,title:entry.title?.value||"",version:entry.version?.value||"",
           index:entry.index?.value||"",description:entry.description?.value||"",fileType:entry.fileType?.value,
           details:entry.details};
  });
  var owner=userId, parent=folder, target=endpoint, uploaded=0, failures=[];
  uploading=true;uploadDialog.close();buttons();
  var task=transfers.start($("trail").textContent.trim()||libraryTitle,files.map(function(entry){return entry.file}));
  try{
   for(var index=0;index<files.length;index++){
    if(userId!==owner){failures.push("登录账号已变更，余下文件已停止上传");break}
    var item=files[index], file=item.file, form=new win.FormData();
     form.append("parent",parent);form.append("file",file);
     if(item.details){
      form.append("version",item.version);form.append("index_number",item.index);
      form.append("description",item.description);
     }
     if(item.fileType){
     form.append("title",item.title);
     form.append("file_type",item.fileType);
    }
    try{
     await api.request(target,{method:"POST",form:form,progress:task.file(file,index)});
     uploaded++;
    }catch(error){
     failures.push(file.name+" · "+error.message);
     if(error.status===401){await api.refreshSession().catch(function(){});break}
    }
   }
   var message=[T.learning_uploaded.replace("{count}",uploaded)].concat(failures).join("\\n");
   task.finish(message,!!failures.length);
   if(uploaded&&userId===owner&&active&&endpoint===target&&folder===parent)await load(page);
  }catch(error){task.finish(error.message,true)}
  finally{uploading=false;buttons()}
 });

 return {sync:sync};
}
