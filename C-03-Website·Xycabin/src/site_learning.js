function createCabinLearning(doc,win,api,openLogin,motion,T){
 "use strict";
 var $=function(id){return doc.getElementById("learning-"+id)},
     list=$("list"), search=$("search"), input=$("files"), status=$("status"),
     editor=$("edit"), editForm=$("edit-form"), name=$("name"), preview=$("preview"),
     endpoint="/api/learning/", userId=null, folder="", page=1, active=false,
     busy=false, ready=false, revision=0, getTicket=0, searchTimer, editing;
 var groupAdd=$("group-add"), groupValue=$("group-value"), grouping=[], chosenGroup=null,
     sortKey="name", direction="asc", headings=new Map(),
     columns=[["index","索引号"],["name","名称"],["modified","修改时间"],["type","文件类型"],["size","文件大小"],["owner","上传人"]];
 var groupNames=new Map(columns);
 var selection=createCabinBatchSelection(doc,"批量删除",trashSelected);
 var dragItem=null, pendingMove=null;
 $("list-controls").append(selection.element);

 function node(tag,text,cls){
  var element=doc.createElement(tag);
  if(text)element.textContent=text;
  if(cls)element.className=cls;
  return element;
 }
 function route(id){return "#learning"+(id?"/"+id:"")}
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
   "3":"100 MB 至 1 GB 以下","4":"1 GB 及以上"}[key];
  if(field==="index"&&!key)return "未填写索引号";
  return key||"未分类";
 }
 function renderGrouping(){
  var fields=$("group-fields");
  fields.replaceChildren();
  grouping.forEach(function(key,index){
   var entry=node("li","","learning-group-field"), label=groupNames.get(key);
   var up=action("↑",function(){
    [grouping[index-1],grouping[index]]=[grouping[index],grouping[index-1]];
    groupingChanged();
   },"button btn sm"),remove=action("×",function(){
    grouping.splice(index,1);groupingChanged();
   },"button btn sm");
   up.disabled=index===0;up.setAttribute("aria-label","上移 "+label);up.title="上移";
   remove.setAttribute("aria-label","移除 "+label);remove.title="移除";
   entry.append(node("span",label),up,remove);fields.append(entry);
  });
  groupAdd.replaceChildren(option("","添加分组条件"));
  columns.filter(function(column){return !grouping.includes(column[0])}).forEach(function(column){
   groupAdd.append(option(column[0],column[1]));
  });
  groupAdd.disabled=grouping.length===columns.length;
  $("group-clear").hidden=!grouping.length;
  $("group-toggle").textContent=grouping.length?"分组（"+grouping.length+"）":"分组";
  $("group-filter").hidden=!grouping.length;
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
 $("group-toggle").addEventListener("click",function(){
  var panel=$("group-panel");panel.hidden=!panel.hidden;
  this.setAttribute("aria-expanded",String(!panel.hidden));
 });
 groupAdd.addEventListener("change",function(){
  if(groupAdd.value){grouping.push(groupAdd.value);groupingChanged()}
 });
 $("group-clear").addEventListener("click",function(){grouping=[];groupingChanged()});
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
  $("new").disabled=!ready||busy;
  $("upload").disabled=!ready||busy;
  $("edit-save").disabled=busy;
  $("edit-cancel").disabled=busy;
  selection.busy(!ready||busy);
  $("transfer").hidden=!pendingMove;
  $("transfer-apply").disabled=!pendingMove||!ready||busy||folder===pendingMove.id||folder===pendingMove.parent;
 }
 function clearDrag(){
  dragItem=null;
  $("workspace").querySelectorAll(".learning-drop-target").forEach(function(target){target.classList.remove("learning-drop-target")});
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
 function dropTarget(element,destination){
  function canDrop(){return dragItem&&!busy&&dragItem.id!==destination&&dragItem.parent!==destination}
  element.addEventListener("dragover",function(event){
   if(!canDrop())return;
   event.preventDefault();event.dataTransfer.dropEffect="move";element.classList.add("learning-drop-target");
  });
  element.addEventListener("dragleave",function(event){
   if(!element.contains(event.relatedTarget))element.classList.remove("learning-drop-target");
  });
  element.addEventListener("drop",function(event){
   if(!canDrop())return;
   event.preventDefault();event.stopPropagation();
   var item=dragItem;clearDrag();move(item,destination);
  });
 }
 function breadcrumbs(path){
  var current=[{id:"",name:T.learning_root}].concat(path);
  $("up").hidden=!path.length;
  if(path.length)$("up").href=route(current[current.length-2].id);
  $("trail").replaceChildren();
  current.forEach(function(item,index){
   if(index){var slash=node("span","/","breadcrumb-separator");slash.setAttribute("aria-hidden","true");$("trail").append(slash)}
   if(index===current.length-1){
    var label=node("span",item.name,"breadcrumb-current");label.setAttribute("aria-current","location");$("trail").append(label);
   }else {
    var parentLink=link(item.name,route(item.id),"breadcrumb-link");
    dropTarget(parentLink,item.id);$("trail").append(parentLink);
   }
  });
 }
 function showPreview(item){
  var media=node(item.preview==="video"?"video":"img");
  media.src="/media/learning/"+item.id;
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
   row.draggable=false;cell.replaceChildren(field);field.focus();field.select();
   field.addEventListener("blur",function(){finish(true,false)});
   field.addEventListener("keydown",function(event){
    if(event.isComposing||(event.key!=="Escape"&&event.key!=="Enter"))return;
    event.preventDefault();finish(event.key==="Enter",true);
   });
   async function finish(save,focus){
    if(done)return;
    done=true;
    var value=field.value.trim();
    cell.replaceChildren(trigger);row.draggable=true;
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
 function renderItems(data){
  var items=data.items, counts=new Map(), previousPath=[];
  data.groups.forEach(function(group){counts.set(JSON.stringify([group.group_key]),group.count)});
  data.group_counts.forEach(function(group){counts.set(JSON.stringify(group.path),group.count)});
  selection.reset();
  list.replaceChildren();
  items.forEach(function(item){
   var path=item.group_path, shared=0;
   while(shared<path.length&&path[shared]===previousPath[shared])shared++;
   for(var depth=shared;depth<path.length;depth++){
    var field=grouping[depth],count=counts.get(JSON.stringify(path.slice(0,depth+1)))??1,
        divider=node("tr"),cell=node("th","","learning-group-heading");
    cell.colSpan=columns.length+2;cell.scope="row";
    cell.style.setProperty("--group-depth",depth);
    cell.append(node("span",groupNames.get(field),"learning-group-label"),node("span",groupLabel(field,path[depth])),
     node("span",count+" 条","learning-group-count"));
    divider.append(cell);list.append(divider);
   }
   previousPath=path;
   var isFolder=item.kind==="folder", row=node("tr"),
       select=node("td","","learning-select-col"), first=node("td"),main=node("div","","learning-table-name"),
       glyph=fileIcon(item),
       title=node("div"), controls=node("div","","learning-row-actions"), actions=node("td"),
       modified=node("time",new Date(item.updated_at).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Shanghai"}));
   glyph.setAttribute("aria-hidden","true");
   modified.dateTime=item.updated_at;
   title.append(isFolder?link(item.name,route(item.id),"learning-title-link"):node("span",item.name));
   if(!isFolder&&item.review_status&&item.review_status!=="approved")title.append(node("small",item.review_label,"upload-hint"));
   if(!isFolder){
    if(item.preview)controls.append(action(T.learning_preview,function(){showPreview(item)}));
    var download=link(T.learning_download,"/downloads/learning/"+item.id,"text-link button-quiet");
    download.download=item.name;
    controls.append(download);
   }
   if(item.can_manage){
    item.parent=folder;row.draggable=true;row.classList.add("learning-draggable");
    row.addEventListener("dragstart",function(event){
     if(busy){event.preventDefault();return}
     dragItem=item;event.dataTransfer.setData("text/plain",item.id);event.dataTransfer.effectAllowed="move";
    });
    row.addEventListener("dragend",clearDrag);
    controls.append(action("移动",function(){
     pendingMove=item;$("transfer-label").textContent="选择目标文件夹，将「"+item.name+"」移到此处";buttons();
    }),action(T.learning_rename,function(){showEditor(item,false)}),
                    action(T.learning_delete,function(){showEditor(item,true)},"text-link learning-link learning-delete"));
   }
   if(isFolder)dropTarget(row,item.id);
   if(item.can_manage)select.append(selection.add(item));
   main.append(glyph,title);first.append(main);actions.append(controls);
   var date=node("td","","learning-col-modified");date.append(modified);
   row.append(select,indexCell(item,row),first,date,node("td",item.file_type||"无扩展名"),
    node("td",isFolder?"—":cabinFileSize(item.size),"learning-col-size"),node("td",item.owner||"未记录"),actions);
   list.append(row);
  });
  if(!items.length)list.append(tableMessage(search.value.trim()||chosenGroup!==null?T.learning_no_match:T.learning_empty,"learning-empty"));
  motion.enter(list);
 }
 async function load(number){
  var ticket=++getTicket;
  selection.reset();
  var params=new win.URLSearchParams({page:number,q:search.value.trim(),sort:sortKey,direction:direction});
  if(folder)params.set("parent",folder);
  grouping.forEach(function(field){params.append("group",field)});
  if(chosenGroup!==null)params.set("group_value",chosenGroup);
  list.setAttribute("aria-busy","true");
  try{
   var data=await api.request(endpoint+"?"+params);
   if(ticket!==getTicket)return;
   page=data.page;
   ready=true;
   breadcrumbs(data.trail);
   renderGroups(data.groups);
   renderItems(data);
   $("pager").hidden=data.pages<=1;
   $("page-count").textContent=page+" / "+data.pages;
   $("prev").disabled=page<=1;
   $("next").disabled=page>=data.pages;
  }catch(error){
   if(ticket!==getTicket)return;
   var failure=node("p",error.message,"learning-empty submission-error");
   if(error.status===404&&folder)failure.append(" · ",link(T.learning_root,route(),"text-link button-quiet"));
   var failed=tableMessage("","learning-empty");failed.firstChild.append(failure);list.replaceChildren(failed);
   if(error.status===401)await api.refreshSession().catch(function(){});
  }finally{
   if(ticket===getTicket){list.setAttribute("aria-busy","false");buttons()}
  }
 }
 function sync(user,visible,id){
  var identity=user?user.id:null, destination=id===undefined?folder:id;
  var reset=identity!==userId||visible!==active||destination!==folder;
  if(identity!==userId||!visible)pendingMove=null;
  userId=identity;active=visible;folder=destination;
  $("gate").hidden=!!userId;
  $("workspace").hidden=!userId;
  $("login").hidden=!api.isOnline();
  $("gate-text").textContent=api.isOnline()?T.learning_guest:T.learning_offline;
  if(reset){
   revision++;getTicket++;
   clearDrag();
   win.clearTimeout(searchTimer);
   if(editor.open)editor.close();
   if(preview.open)preview.close();
   search.value="";input.value="";ready=false;chosenGroup=null;
   selection.reset();
   $("trail").replaceChildren();$("pager").hidden=true;$("up").hidden=true;
   list.replaceChildren(tableMessage(T.learning_loading,"learning-empty"));
   notice("");buttons();
  }
  if(active&&userId&&reset)load(1);
 }
 async function trashSelected(items){
  if(busy||!ready||!items.length||!win.confirm("将选中的 "+items.length+" 项移入回收站？"))return;
  var stamp=revision;
  busy=true;buttons();
  try{
   var result=await api.request(endpoint+"batch-delete/",{method:"POST",data:{items:items.map(function(item){return item.id})}});
   if(stamp!==revision)return;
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
   notice(operation.remove?T.learning_removed:T.learning_saved);
   if(!item)search.value="";
   await load(item?page:1);
  }catch(error){
   if(stamp===revision)editError(error.message);
  }finally{busy=false;buttons()}
 });
 input.addEventListener("change",async function(){
  if(busy||!ready)return;
  var files=Array.from(input.files), stamp=revision, parent=folder, uploaded=0, failures=[];
  if(!files.length)return;
  busy=true;buttons();
  try{
   for(var index=0;index<files.length&&stamp===revision;index++){
    var file=files[index], form=new win.FormData();
    notice(T.learning_progress.replace("{current}",index+1).replace("{total}",files.length));
    form.append("parent",parent);form.append("file",file);
    try{
     await api.request(endpoint,{method:"POST",form:form});
     uploaded++;
    }catch(error){
     failures.push(file.name+" · "+error.message);
     if(error.status===401){await api.refreshSession().catch(function(){});break}
    }
   }
   if(stamp!==revision)return;
   notice([T.learning_uploaded.replace("{count}",uploaded)].concat(failures).join("\n"),!!failures.length);
   if(uploaded){search.value="";await load(1)}
  }catch(error){
   if(stamp===revision)notice(error.message,true);
  }finally{input.value="";busy=false;buttons()}
 });
 return {sync:sync};
}
