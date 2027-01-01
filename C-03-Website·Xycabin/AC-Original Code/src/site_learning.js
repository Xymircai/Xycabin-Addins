function createCabinLearning(doc,win,api,openLogin,motion,T,resourceDownload,onResourceChange,transfers,access){
 "use strict";
 var $=function(id){return doc.getElementById("learning-"+id)},
     list=$("list"), search=$("search"), input=$("files"), status=$("status"),
     editor=$("edit"), editForm=$("edit-form"), name=$("name"), preview=$("preview"),
     endpoint="/api/learning/", library="learning", libraryTitle=T.nav_learning, userId=null, isAdmin=false, folder="", page=1, active=false,
     libraryRoute="#learning", busy=false, uploading=false, ready=false, revision=0, getTicket=0, searchTimer, editing;
 var groupValue=$("group-value"), groupPanel=$("group-panel"), groupToggle=$("group-toggle"),
     grouping=[], groupOrders=new Map(), chosenGroup=null, librarySettings=new Map(),
     sortKey="index", direction="asc", headings=new Map(),
     columns=[["index","索引号"],["name","名称"],["modified","修改时间"],["type","文件类型"],["size","文件大小"],["owner","上传人"]];
 var groupNames=new Map(columns);
 function formatOwnerNotice(res){
  var parts=["已修改 "+res.updated+" 项上传人为 "+(res.owner||"目标账号")];
  if(res.synced_attachments)parts.push("同步关联附件 "+res.synced_attachments+" 份");
  if(res.synced_children)parts.push("同步子项 "+res.synced_children+" 个");
  if(res.failed)parts.push("失败 "+res.failed+" 项");
  return parts.join("，");
 }
 function openOwnerEditor(items){
  if(!items||!items.length||busy||!ready)return;
  cabinOwnerEditor(doc,win,api,{
   targets:items.map(function(item){
    return {
     type:item.resource?"resource":"learning",
     id:item.resource||item.id,
     name:item.name,
     kind:item.kind,
     owner:item.owner,
     person:item.person,
     has_invoice_doc:!!item.has_invoice_doc,
     invoice_kind:item.invoice_kind||"",
     in_invoice_folder:bills.hasPolicy()
    };
   }),
   access:access,
   onSaved:function(res){
    notice(formatOwnerNotice(res),!!res.failed);
    requestReload();
   }
  });
 }
 function openInvoiceCorrector(item){
  if(!item||item.kind==="folder"||busy||!ready)return;
  cabinInvoiceCorrector(doc,win,api,{
   target_type:item.resource?"resource":"learning",
   target_id:item.resource||item.id,
   record_id:item.invoice_record_id||undefined,
   access:access,
   lockKind:item.resource?"resource":"learning",
   lockId:item.resource||item.id,
   lockName:item.name,
   onSaved:function(res){
    if(item.resource&&library!=="learning"&&res.filename){
     var nextStem=activeRule?cabinRuleHelpers.splitExt(res.filename,activeRule.allowed_extensions).stem.slice(0,100):res.filename.slice(0,100);
     onResourceChange(item.resource,nextStem);
    }
    var parts=["发票信息已保存"];
    if(res.filename&&res.filename!==item.name)parts.push("文件名已更新为 "+res.filename);
    if(res.synced_attachments&&res.synced_attachments.length)parts.push("同步更新 "+res.synced_attachments.length+" 份关联附件");
    if(res.verify_warning)parts.push("重新验真提示："+res.verify_warning);
    else if(res.verify_results&&res.verify_results.length)parts.push("重新验真："+res.verify_results.map(function(v){return v.state_label||v.error||"已完成"}).join("、"));
    notice(parts.join("；"),!!res.verify_warning);
    requestReload();
   }
  });
 }
 var selection=createCabinBatchSelection(doc,"批量删除",trashSelected,{
  canManage:function(item){return item.can_manage},
  download:downloadSelected,
  extraActions:[{
   label:"批量修改上传人",
   className:"batch-owner-btn",
   visible:function(){return cabinCanCorrect(api)},
   enabled:function(items){return items.length>0},
   run:function(items){openOwnerEditor(items)}
  }]
 });
 var uploadDialog=$("upload-dialog"), uploadForm=$("upload-form"), selectedUploads=[], uploadRules=null,
     activeRule=null, directPublish=false, availableRules=[], renameRuleEditor=null;
 var uploadInvoiceBtn=node("button","上传发票","button btn"), uploadAttachmentBtn=node("button","上传附件","button btn");
 uploadInvoiceBtn.type="button";uploadInvoiceBtn.id="learning-upload-invoice";uploadInvoiceBtn.hidden=true;uploadInvoiceBtn.disabled=true;
 uploadAttachmentBtn.type="button";uploadAttachmentBtn.id="learning-upload-attachment";uploadAttachmentBtn.hidden=true;uploadAttachmentBtn.disabled=true;
 $("upload").after(uploadInvoiceBtn,uploadAttachmentBtn);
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
 function link(text,href,cls){var a=node("a",text,cls);return cabinLink(a,href)}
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
 function renderGrouping(focusField,focusControl){
  var fields=$("group-fields");
  fields.replaceChildren();
  var keys=grouping.concat(columns.map(column=>column[0]).filter(key=>!grouping.includes(key)));
  keys.forEach(function(key,index){
   var label=groupNames.get(key),selected=index<grouping.length,
       entry=node("li","","learning-group-field"),
       choice=action("",function(){
        if(selected){grouping.splice(index,1);groupOrders.delete(key)}
        else grouping.push(key);
        groupingChanged(key);
       },"learning-group-choice");
   choice.dataset.field=key;
   choice.setAttribute("aria-pressed",String(selected));
   choice.setAttribute("aria-label",selected?"移除第 "+(index+1)+" 级分组 "+label:"按"+label+"分组");
   if(selected)choice.append(node("span","①②③④⑤⑥"[index],"learning-group-rank"));
   choice.append(label);
   entry.append(choice);
   var focus=choice;
   if(selected){
    var asc=groupDirection(key)==="asc",
        toggle=action(asc?"↑ 正序":"↓ 倒序",function(){
         groupOrders.set(key,asc?"desc":"asc");
         renderGrouping(key,"order");load(1);
        },"learning-group-order");
    toggle.title=label+"当前"+(asc?"正序，切换为倒序":"倒序，切换为正序");
    toggle.setAttribute("aria-label",toggle.title);
    entry.append(toggle);
    if(focusControl==="order")focus=toggle;
    if(grouping.length>1)[-1,1].forEach(function(delta){
     var position=index+delta;
     var move=action(delta<0?"‹":"›",function(){
      [grouping[index],grouping[position]]=[grouping[position],grouping[index]];
      groupingChanged(key,delta);
     },"learning-group-shift");
     move.disabled=position<0||position>=grouping.length;
     move.title=(delta<0?"前移":"后移")+label+"分组";
     move.setAttribute("aria-label",move.title);
     if(focusControl===delta&&!move.disabled)focus=move;
     entry.append(move);
    });
   }
   fields.append(entry);
   if(focusField===key)focus.focus({preventScroll:true});
  });
  $("group-clear").disabled=!grouping.length;
  groupToggle.textContent="分组预览"+(grouping.length?" · "+grouping.length:"");
 }
 function groupingChanged(key,control){
  chosenGroup=null;collapsedGroups.clear();
  $("group-filter").hidden=true;
  renderGrouping(key,control);
  load(1);
 }
 function renderGroups(groups=[]){
  var filter=$("group-filter");
  filter.hidden=!grouping.length;
  if(filter.hidden)return;
  var restore=groupValue.contains(doc.activeElement), current, total=0;
  function addChip(key,label,count){
   var chip=action("",function(){
    if(key===chosenGroup)return;
    chosenGroup=key;collapsedGroups.clear();load(1);
   },"learning-group-chip");
   chip.append(node("span",label),node("b",String(count)));
   chip.title=label+" · "+count+" 条";
   chip.setAttribute("aria-pressed",String(key===chosenGroup));
   if(key===chosenGroup)current=chip;
   groupValue.append(chip);
  }
  groupValue.replaceChildren();
  groups.forEach(group=>{total+=group.count});
  addChip(null,"全部",total);
  groups.forEach(group=>addChip(group.group_key,groupLabel(grouping[0],group.group_key),group.count));
  // Last item removed from the chosen group. Keep the filter visible until the user resets it.
  if(!current)addChip(chosenGroup,groupLabel(grouping[0],chosenGroup),0);
  if(restore)current.focus({preventScroll:true});
  if(restore)current.scrollIntoView({block:"nearest",inline:"nearest"});
 }
 function closeGroupPanel(restoreFocus){
  if(groupPanel.hidden)return;
  groupPanel.hidden=true;groupToggle.setAttribute("aria-expanded","false");
  if(restoreFocus)groupToggle.focus({preventScroll:true});
 }
 groupToggle.addEventListener("click",function(){
  if(!groupPanel.hidden){closeGroupPanel(true);return}
  groupPanel.hidden=false;groupToggle.setAttribute("aria-expanded","true");
  $("group-fields").querySelector("button").focus({preventScroll:true});
 });
 doc.addEventListener("keydown",function(event){
  if(event.key==="Escape"&&!groupPanel.hidden&&(groupPanel.contains(event.target)||event.target===groupToggle)){
   event.preventDefault();closeGroupPanel(true);
  }
 });
 $("group-clear").addEventListener("click",function(){
  grouping=[];groupOrders.clear();groupingChanged(columns[0][0]);
 });
 var collapsedGroups=new Set(),groupRows=[],expandedFiles=new Set();
 function refreshGroupRows(){
  var anyOpen=false,anyClosed=false;
  groupRows.forEach(function(entry){
   // Parents precede their descendants. Keep the original controls, listeners and selections.
   entry.row.hidden=!!entry.parent&&(entry.parent.row.hidden||collapsedGroups.has(entry.parent.key));
   if(entry.extra)entry.extra.sync(entry.row.hidden);
   if(!entry.toggle)return;
   var folded=collapsedGroups.has(entry.key);
   entry.toggle.setAttribute("aria-expanded",String(!folded));
   if(folded)anyClosed=true;
   else anyOpen=true;
  });
  $("group-expand").disabled=!anyClosed;
  $("group-collapse").disabled=!anyOpen;
 }
 function groupSelection(){
  groupRows.forEach(function(entry){
   if(!entry.toggle)return;
   var count=entry.boxes.filter(box=>box.checked).length;
   entry.selected.hidden=!count;
   entry.selected.textContent=count?"已选 "+count:"";
  });
 }
 list.addEventListener("change",groupSelection);
 selection.element.addEventListener("change",groupSelection);
 $("group-expand").addEventListener("click",function(){collapsedGroups.clear();refreshGroupRows()});
 $("group-collapse").addEventListener("click",function(){
  groupRows.forEach(entry=>{if(entry.toggle)collapsedGroups.add(entry.key)});
  refreshGroupRows();
 });
 function groupHeading(path,depth,counts,parent){
  var field=grouping[depth],key=JSON.stringify(path.slice(0,depth+1)),count=counts.get(key)??1,
      row=node("tr"),cell=node("th","","learning-group-heading"),selected=node("span","","learning-group-selected");
  var toggle=action("",function(){
   if(collapsedGroups.has(key))collapsedGroups.delete(key);
   else collapsedGroups.add(key);
   refreshGroupRows();
  },"learning-group-caption");
  cell.colSpan=columns.length+2;cell.scope="row";
  cell.style.setProperty("--group-depth",depth);
  selected.hidden=true;
  toggle.append(node("span",groupNames.get(field),"learning-group-label"),
   node("span",groupLabel(field,path[depth]),"learning-group-name"),
   node("span",count+" 条","learning-group-count"),selected);
  cell.append(toggle);row.append(cell);
  var entry={row:row,key:key,parent:parent,toggle:toggle,selected:selected,boxes:[]};
  groupRows.push(entry);
  return entry;
 }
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
  var hasInvPolicy=bills.hasPolicy();
  $("new").hidden=userId==="guest"||library!=="learning"&&!isAdmin;
  $("new").disabled=!ready||busy;
  $("upload").hidden=hasInvPolicy;
  $("upload").disabled=userId==="guest"?!ready:!canUpload();
  uploadInvoiceBtn.hidden=!hasInvPolicy;
  uploadInvoiceBtn.disabled=!canUpload();
  uploadAttachmentBtn.hidden=!hasInvPolicy;
  uploadAttachmentBtn.disabled=!canUpload();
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
  if(!ready||busy||event.button!==0||event.pointerType==="touch"||event.ctrlKey||event.metaKey||event.altKey||event.shiftKey)return;
  const control=event.target.closest("a,button,input,textarea,select,.learning-row-actions");
  if(control&&!control.classList.contains("learning-title-link"))return;
  drag={item:item,source:row,pointer:event.pointerId,x:event.clientX,y:event.clientY,started:false};
 }
 // Releasing over the same title still emits a click, even when Escape cleared the drag.
 let draggedPointer=null;
 doc.addEventListener("pointerdown",()=>{draggedPointer=null},true);
 doc.addEventListener("click",function(event){
  if(draggedPointer===null||event.detail===0||(event.pointerId!=null&&event.pointerId!==draggedPointer))return;
  draggedPointer=null;
  event.preventDefault();event.stopImmediatePropagation();
 },true);
 doc.addEventListener("pointermove",function(event){
  if(!drag||event.pointerId!==drag.pointer)return;
  if(!(event.buttons&1)||!drag.source.isConnected){clearDrag();return}
  var x=event.clientX,y=event.clientY;
  if(!drag.started){
   if(Math.hypot(x-drag.x,y-drag.y)<6)return;
   drag.started=true;
   draggedPointer=event.pointerId;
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
   cabinLink($("up"),route(parent.id));dropTarget($("up"),parent.id,parent.name);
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
 function showEditor(item,deleting){
  if(busy||!ready)return;
  editing={item:item,remove:deleting};
  renameRuleEditor=null;
  var ruleRenameWrap=$("rename-rule-fields"),newRuleLabel=$("new-rule-label"),newRuleSelect=$("new-rule"),newRuleHint=$("new-rule-hint");
  ruleRenameWrap.replaceChildren();ruleRenameWrap.hidden=true;
  var useRuleRename=!!(item&&!deleting&&item.kind==="file"&&activeRule);
  $("edit-title").textContent=deleting?T.learning_delete_title:item?T.learning_rename:T.learning_new_folder;
  var delPrompt=deleting?T.learning_delete_prompt.replace("{name}",function(){return item.name}):"";
  if(deleting&&item&&item.kind==="file"&&item.channel_attachment_count)delPrompt+="（另含 "+item.channel_attachment_count+" 份关联发票附件，将一并移入回收站）";
  $("edit-prompt").textContent=delPrompt;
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
 function showBatchDelete(items){
  if(busy||!ready||!items.length)return;
  editing={items:items.slice(),remove:true,batch:true};
  renameRuleEditor=null;
  var ruleRenameWrap=$("rename-rule-fields"),newRuleLabel=$("new-rule-label"),newRuleSelect=$("new-rule"),newRuleHint=$("new-rule-hint");
  ruleRenameWrap.replaceChildren();ruleRenameWrap.hidden=true;
  $("edit-title").textContent="批量删除";
  var batchChCount=items.reduce(function(sum,entry){return sum+(entry.channel_attachment_count||0)},0);
  $("edit-prompt").textContent="将选中的 "+items.length+" 项移入回收站？"+(batchChCount?"（另含 "+batchChCount+" 份关联发票附件将一并移入回收站）":"");
  $("edit-prompt").hidden=false;
  $("name-label").hidden=true;
  name.disabled=true;
  name.value="";
  $("new-index-label").hidden=true;
  $("new-index").disabled=true;
  $("new-index").value="";
  newRuleLabel.hidden=true;
  newRuleSelect.disabled=true;
  newRuleHint.hidden=true;
  $("edit-save").textContent=T.learning_delete;
  editError("");
  editor.showModal();
  $("edit-cancel").focus();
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
 function projectEntry(publisher){
  const row=node("tr","","pm-entry"),name=node("td"),wrap=node("div","","learning-table-name");
  const mark=node("span","","pm-mark");
  mark.setAttribute("aria-hidden","true");
  mark.innerHTML='<svg viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" stroke-width="1.7"><rect x="2" y="9" width="6" height="6" rx="1.5"/><rect x="16" y="3" width="6" height="6" rx="1.5"/><rect x="16" y="15" width="6" height="6" rx="1.5"/><path d="M8 12h4m4-6h-4v12h4"/></svg>';
  const title=node("div"),href="#tools/projects";
  title.append(link("项目集成管理（内测中）",href,"learning-title-link"),node("small","任务导图 · AI 工作流","upload-hint"));
  wrap.append(mark,title);name.append(wrap);
  const open=node("td");open.append(link("打开导图",href,"text-link learning-link"));
  // Release metadata for the two dedicated, uncompressed UTF-8 interface files.
  const updated="2027-01-01T21:26:16+08:00",bytes=166667;
  const date=node("td","","learning-col-modified"),time=node("time",new Date(updated).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Shanghai"}));
  time.dateTime=updated;date.append(time);
  const size=node("td",cabinFileSize(bytes),"learning-col-size"),author=node("td");
  size.title="导图脚本与样式（未压缩） · "+bytes+" 字节";
  if(publisher?.person)author.append(cabinPerson(publisher,doc));
  else author.textContent=publisher?.owner||"向宇";
  row.append(node("td"),node("td","A-1","learning-col-index"),name,date,node("td","在线工具"),size,author,open);
  return row;
 }
 function renderItems(data){
  var items=data.items, counts=new Map(), previousPath=[], rows=[], ancestors=[];
  groupRows=[];
  (data.groups||[]).forEach(function(group){counts.set(JSON.stringify([group.group_key]),group.count)});
  (data.group_counts||[]).forEach(function(group){counts.set(JSON.stringify(group.path),group.count)});
  selection.reset(true);
  if(library==="tools"&&!folder&&page===1&&chosenGroup===null&&
    "a-1 项目集成管理（内测中） 任务导图 ai 工作流 在线工具 finaxis 向宇".includes(search.value.trim().toLowerCase()))rows.push(projectEntry(data.project_author));
  items.forEach(function(item){
   var path=item.group_path||[], shared=0;
   while(shared<path.length&&path[shared]===previousPath[shared])shared++;
   ancestors.length=shared;
   for(var depth=shared;depth<path.length;depth++){
    var heading=groupHeading(path,depth,counts,ancestors[depth-1]);
    ancestors.push(heading);rows.push(heading.row);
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
   }else nameLine.append(node("span",item.name));
   nameLine.append(cabinPolicyBadges(doc,item));title.prepend(nameLine);
   if(item.version||item.description){
    var details=[item.version&&"v"+item.version,item.description].filter(Boolean).join(" · ");
    title.append(node("small",details,"upload-hint learning-file-description"));
   }
   if(!isFolder&&item.review_status&&item.review_status!=="approved")title.append(node("small",item.review_label,"upload-hint"));
   const extra=cabinFileAttachments(doc,win,api,{
    item,title,access,library,transfers,refresh:requestReload,expanded:expandedFiles,
    archive:source=>downloadArchive([item],source)
   });
   const menu=[], open=nameLine.querySelector("a"),openFolder=isFolder?()=>open.click():null;
   if(isFolder){
    dropTarget(row,item.id,item.name);
    menu.push({label:"打开文件夹",run:openFolder},{label:"下载文件夹",run:extra.archive});
    controls.append(action("下载文件夹",event=>extra.archive(event.currentTarget)));
   }else{
    if(item.preview){
     controls.append(action(T.learning_preview,event=>extra.preview(event.currentTarget)));
     menu.push({label:T.learning_preview,run:extra.preview});
    }
    const mainHref=catalog?"/downloads/resources/"+encodeURIComponent(item.resource):"/downloads/learning/"+item.id;
    const authKind=item.resource?"resource":"learning",authId=item.resource||item.id;
    const triggerUrl=(href,filename)=>{
     const a=doc.createElement("a");a.href=href;if(filename)a.download=filename;
     doc.body.append(a);a.click();a.remove();
    };
    const downloadFiles=item.attachments||[];
    const openDownloadChoice=source=>{
     const files=Array.isArray(item.attachments)?item.attachments:[];
     if(!files.length){
      if(catalog)resourceDownload(item.resource,item.name).click();
      else triggerUrl(mainHref,item.name);
      return;
     }
     const isInv=!!item.invoice_bundle_doc;
     cabinDownloadChoiceDialog(doc,win,{
      name:item.name,count:files.length,invoice:isInv,fallback:!!item.bundle_fallback_hint,source,
      onMerge:()=>{
       if(isInv){
        access.authorize(authKind,authId,item.name,source,()=>{
         triggerUrl("/downloads/invoices/bundle/"+item.invoice_bundle_doc+"/","");
         notice(item.bundle_fallback_hint
          ?"部分附件格式（如 OFD / Office 等）无法直接合并为 PDF，已自动打包 ZIP（含已合并 PDF 与其余原件）开始下载。"
          :"正在下载合并 PDF：主文件与 "+files.length+" 份附件已合并为单个 PDF 文件。");
        });
       }else downloadArchive([item],source);
      },
      onOriginal:()=>{
       if(isInv){
        access.authorize(authKind,authId,item.name,source,()=>{
         triggerUrl("/downloads/invoices/original/"+item.invoice_bundle_doc+"/",item.name);
         notice("正在下载发票原件（不含附件）。");
        });
       }else if(catalog)access.authorize("resource",item.resource,item.name,source,()=>triggerUrl(mainHref,item.name));
       else triggerUrl(mainHref,item.name);
      }
     });
    };
    const download=catalog?node("button",T.learning_download,"text-link button-quiet"):link(T.learning_download,mainHref,"text-link button-quiet");
    if(catalog)download.type="button";
    else download.download=item.name;
    download.classList.add("dl-row-download");
    download.addEventListener("click",event=>{
     if(!catalog&&!(item.attachments&&item.attachments.length))return;
     event.preventDefault();event.stopPropagation();openDownloadChoice(download);
    });
    controls.append(download);
    menu.push({label:T.learning_download,run:source=>openDownloadChoice(source||download)});
    if(open)menu.push({label:"打开说明页",run:()=>open.click()});
    menu.push(...extra.actions);
   }
   const canEditOwner=!!(item.can_change_owner||cabinCanCorrect(api));
   const canEditInv=!isFolder&&canEditOwner&&(item.can_edit_invoice||bills.hasPolicy()||item.has_invoice_doc);
   if(canEditOwner){
    menu.push("-",{label:"修改上传人",run:()=>openOwnerEditor([item])});
    if(canEditInv)menu.push({label:"修改发票信息",run:()=>openInvoiceCorrector(item)});
   }
   if(item.can_manage){
    item.parent=folder;row.classList.add("learning-draggable");
    row.addEventListener("pointerdown",function(event){beginDrag(event,item,row)});
    row.addEventListener("dragstart",function(event){event.preventDefault()});
    menu.push("-",{label:T.learning_rename,rename:true,run:()=>showEditor(item,false)},
     {label:"移动",run:()=>{
      pendingMove=item;$("transfer-label").textContent="选择目标文件夹，将「"+item.name+"」移到此处";buttons();
     }},{label:T.learning_delete,danger:true,run:()=>showEditor(item,true)});
   }
   var checkbox=bills.watch(item,selection.add(item,true));
   controls.append(cabinRowMenu(doc,win).bind(row,menu,{checked:()=>checkbox.checked,openFolder}));
   select.append(checkbox);
   if(ancestors.length){
    ancestors.forEach(entry=>entry.boxes.push(checkbox));
    groupRows.push({row,extra,parent:ancestors[ancestors.length-1]});
   }
   main.append(glyph,title);first.append(main);actions.append(controls);
   var date=node("td","","learning-col-modified");date.append(modified);
   const author=node("td");
   if(canEditOwner)author.append(cabinOwnerButton(doc,item,()=>openOwnerEditor([item])));
   else if(item.person)author.append(cabinPerson(item,doc));
   else author.textContent=item.owner||"未记录";
   row.append(select,indexCell(item,row),first,date,node("td",item.file_type||"无扩展名"),
    node("td",cabinFolderSizeLabel(item),"learning-col-size"),author);
   row.append(actions);
   rows.push(row,...extra.rows);
  });
  refreshGroupRows();
  list.replaceChildren.apply(list,rows);
  if(!rows.length)list.append(tableMessage(search.value.trim()||chosenGroup!==null?T.learning_no_match:T.learning_empty,"learning-empty"));
  if(list.inert)list.inert=false;
  motion.cancel(list);
  selection.sync();
 }
 async function load(number){
  pendingReload=false;
  if(reloadFrame){win.cancelAnimationFrame(reloadFrame);reloadFrame=0}
  var ticket=++getTicket;
  readController?.abort();readController=new win.AbortController();
  clearDrag();
  var params=new win.URLSearchParams({page:number,q:search.value.trim(),sort:sortKey,direction:direction});
  if(folder)params.set("parent",folder);
  grouping.forEach(function(field){params.append("group",field);params.append("group_order",groupDirection(field))});
  if(chosenGroup!==null)params.set("group_value",chosenGroup);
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
   renderGroups(data.groups);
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
   groupRows=[];$("group-filter").hidden=true;groupValue.replaceChildren();
   var failed=tableMessage("","learning-empty");failed.firstChild.append(failure);list.replaceChildren(failed);
   if(error.status===401)await api.refreshSession().catch(function(){});
  }finally{
   if(ticket===getTicket){list.setAttribute("aria-busy","false");buttons()}
  }
 }
 let projectDesk;
 let railLookup="";
 function sync(user,visible,scope,id,title,routePrefix,lookup){
  var identity=user?user.id:api.isGuest?.()?"guest":null, destination=id===undefined?folder:id, nextLibrary=scope||library;
  const inProjects=visible&&nextLibrary==="tools"&&destination==="projects"&&user?.can_use_projects===true;
  if(inProjects){
   if(!projectDesk)projectDesk=createFinProjects(doc,win,api,$("workspace"));
   projectDesk.open(user);
   visible=false;
  }else projectDesk?.close(user?.can_use_projects?identity:null);
  var switched=nextLibrary!==library;
  const signingIn=userId==="guest"&&!!user&&visible&&!switched;
  const previousSearch=search.value;
  var reset=identity!==userId||visible!==active||destination!==folder||switched||lookup!==undefined&&lookup!==railLookup;
  if(lookup!==undefined)railLookup=lookup;
  if(identity!==userId||!visible||switched)pendingMove=null;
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
  $("gate").hidden=inProjects||!!userId;
  $("workspace").hidden=inProjects||!userId;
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
   chosenGroup=null;collapsedGroups.clear();expandedFiles.clear();groupRows=[];
   $("group-filter").hidden=true;groupValue.replaceChildren();
   selection.reset();
   $("trail").replaceChildren();$("pager").hidden=true;$("up").hidden=true;
   list.replaceChildren(tableMessage(T.learning_loading,"learning-empty"));
   notice("");buttons();
  }
  if(signingIn)search.value=previousSearch;
  else if(reset&&railLookup&&library==="learning"&&!folder)search.value=railLookup;
  if(active&&userId&&reset)api.libraryReady=load(signingIn?page:1);
 }
 function downloadSelected(items,source){downloadArchive(items,source)}
 function downloadArchive(items,source){
  if(!items.length||!ready)return;
  if(userId==="guest"){
   win.cabinRequireLogin(source,()=>downloadArchive(items,source));return;
  }
  const stamp=revision;
  cabinLibraryArchive(doc,win,api,{library,items,source,transfers,access,notify:notice,
   current:()=>revision===stamp,
   external:entries=>{
    notice(entries.length?"下列资源由外部网站提供，请分别打开下载。":"");
    entries.forEach(item=>status.append(" ",link(item.name,item.url,"text-link")));
   }
  });
 }

 function trashSelected(items){
  showBatchDelete(items);
 }
 $("login").addEventListener("click",function(){openLogin(this)});
 $("new").addEventListener("click",function(){showEditor(null,false)});
 $("upload").addEventListener("click",function(){
  if(userId==="guest"){win.cabinRequireLogin(this,()=>{
   if(bills.hasPolicy())uploadInvoiceBtn.click();else $("upload").click();
  });return}
  if(!canUpload()||uploadDialog.open)return;
  if(bills.hasPolicy()){bills.offerInvoice([],activeRule,(next)=>showUploads(next,true));return}
  input.click();
 });
 uploadInvoiceBtn.addEventListener("click",function(){
  if(!canUpload()||uploadDialog.open)return;
  bills.offerInvoice([],activeRule,(next)=>showUploads(next,true));
 });
 uploadAttachmentBtn.addEventListener("click",function(){
  if(!canUpload()||uploadDialog.open)return;
  bills.offerAttachment([],activeRule,(next)=>showUploads(next,true));
 });
 $("transfer-cancel").addEventListener("click",function(){pendingMove=null;buttons()});
 $("transfer-apply").addEventListener("click",function(){if(pendingMove)move(pendingMove,folder)});
 $("prev").addEventListener("click",function(){load(page-1)});
 $("next").addEventListener("click",function(){load(page+1)});
 search.addEventListener("input",function(){
  getTicket++;
  chosenGroup=null;collapsedGroups.clear();
  $("group-filter").hidden=true;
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
  var stamp=revision, operation=editing;
  if(operation&&operation.batch){
   var batchItems=operation.items||[];
   if(!batchItems.length){editor.close();return}
   const release=startWrite();editError("");
   try{
    var result=await api.request(endpoint+"batch-delete/",{method:"POST",data:{items:batchItems.map(function(entry){return entry.id})}});
    if(stamp!==revision)return;
    editor.close();
    if(library!=="learning")batchItems.forEach(function(entry){
     if(entry.kind==="file"&&result.items.some(function(res){return res.id===entry.id&&res.ok}))onResourceChange(entry.resource);
    });
    var feedback=cabinBatchResult(batchItems,result.items,"已移入回收站");
    notice(feedback.message,feedback.failed);
    release();await load(page);
   }catch(error){
    if(stamp===revision)editError(error.message);
   }finally{release()}
   return;
  }
  var item=operation.item,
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
  const dropped=Array.from(event.dataTransfer.files);
  if(userId==="guest"){win.cabinRequireLogin($("upload"),()=>showUploads(dropped));return}
  showUploads(dropped);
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
