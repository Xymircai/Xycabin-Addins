function cabinFileSize(bytes) {
 "use strict";
 if(bytes<1024)return bytes+" B";
 var unit=bytes<1048576?1024:1048576;
 return new Intl.NumberFormat("zh-CN",{maximumFractionDigits:1}).format(bytes/unit)+(unit===1024?" KB":" MB");
}

function createCabinUploads(doc,win,api,openLogin,categoryName,T){
 "use strict";
 var $=function(id){return doc.getElementById(id)},
     form=$("upload-form"),category=$("upload-category"),type=$("upload-type"),
     file=$("upload-file"),submit=$("upload-submit"),status=$("upload-status"),
     history=$("upload-history"),pager=$("upload-history-pages"),
     prev=$("upload-history-prev"),next=$("upload-history-next"),
     dialog=$("upload-guide-editor"),guideForm=$("upload-guide-form"),guideFields=$("upload-guide-fields"),
     guideSave=$("upload-guide-save"),guideClose=$("upload-guide-close"),
     editorData,editorRoute,guideEditor,guideBusy=false,guideTicket=0,
     userId=null,categories=[],limit=0,page=1,ticket=0,busy=false;

 function node(tag,text,cls){
  var el=doc.createElement(tag);
  if(text)el.textContent=text;
  if(cls)el.className=cls;
  return el;
 }
 function notice(text,error){
  status.textContent=text;
  status.classList.toggle("submission-error",!!error);
 }
 function syncButton(){submit.disabled=busy||!category.value||!type.value}
 function setAccept(){file.accept=type.value&&type.value!=="*"?"."+type.value:""}
 function syncTypes(){
  var selected=categories.find(function(item){return item.id===category.value}),previous=type.value;
  var types=selected?selected.file_types:[];
  type.replaceChildren();
  if(types===null)type.add(new Option(T.upload_any_type,"*"));
  else{
   types.forEach(function(kind){type.add(new Option(kind.toUpperCase(),kind))});
   if(types.includes(previous))type.value=previous;
  }
  setAccept();
  var supported=types===null?T.upload_any_type:types.map(function(kind){return "."+kind}).join("、");
  $("upload-file-hint").textContent=limit&&supported?
   T.upload_file_hint.replace("{size}",cabinFileSize(limit)).replace("{types}",supported):"";
  syncButton();
 }
 function button(text,cls,action){
  var item=node("button",text,cls);item.type="button";item.addEventListener("click",action);return item;
 }
 function guideStatus(message,error){
  var item=$("upload-guide-status");item.textContent=message;item.hidden=!message;
  item.classList.toggle("submission-error",!!error);
 }
 async function edit(action,progress,success){
  if(guideBusy||!dialog.open)return;
  var token=guideTicket;
  guideBusy=guideFields.disabled=guideSave.disabled=guideClose.disabled=true;
  guideStatus(progress||"");
  try{
   await action(token);
   if(token===guideTicket)guideStatus(success);
  }catch(error){if(token===guideTicket)guideStatus(error.message,true)}
  finally{
   guideBusy=guideFields.disabled=guideSave.disabled=guideClose.disabled=false;
  }
 }
 function guideMedia(guide,box){
  var media=node("div","","upload-guide-media"), assets=(guide.uploads||[]).slice();
  media.append(node("strong",T.upload_guide_media));
  if(!guide.id){
   media.append(node("p",T.upload_guide_media_after_save,"admin-hint"));box.append(media);return;
  }
  var list=node("ul","","upload-guide-assets"), route=editorRoute+guide.id+"/media/",
      fileInput=node("input");
  fileInput.type="file";fileInput.accept=".mp4,.webm,.gif,.webp";fileInput.hidden=true;
  function render(){
   list.replaceChildren();
   assets.forEach(function(asset){
    var li=node("li");
    var remove=button(T.upload_guide_media_delete,"admin-link-button danger",function(){
     edit(async function(token){
      await api.request(route+asset.id+"/",{method:"DELETE"});
      if(token===guideTicket){assets=assets.filter(function(entry){return entry.id!==asset.id});render()}
     },"",T.upload_guide_media_removed);
    });
    remove.setAttribute("aria-label",T.upload_guide_media_delete+" "+asset.filename);
    li.append(node("span",asset.filename+(asset.review_label?" · "+asset.review_label:"")),remove);list.append(li);
   });
  }
  fileInput.addEventListener("change",function(){
   var selected=fileInput.files[0];fileInput.value="";
   if(!selected)return;
   var data=new win.FormData();data.append("file",selected);
   edit(async function(token){
    var result=await api.request(route,{method:"POST",form:data});
    if(token===guideTicket){assets.push(result);render()}
   },T.upload_guide_media_sending,T.upload_guide_media_uploaded);
  });
  media.append(node("p",T.upload_guide_media_hint,"admin-hint"),list,
               button(T.upload_guide_media_add,"button btn sm",function(){fileInput.click()}),fileInput);
  box.append(media);render();
 }
 function renderGuide(data){
  editorData=data;
  $("upload-guide-resource").textContent=data.title;
  guideFields.replaceChildren();
  guideEditor=createCabinGuideEditor(doc,guideFields,data.guides,T,"upload-guide",guideMedia);
 }
 async function openGuide(item){
  if(guideBusy||dialog.open)return;
  var token=++guideTicket, route="/api/uploads/"+item.id+"/guide/";
  try{
   var data=await api.request(route);
   if(token!==guideTicket)return;
   editorRoute=route;
   renderGuide(data);
   guideStatus("");guideSave.disabled=false;
   dialog.showModal();
  }catch(error){if(token===guideTicket)notice(error.message,true)}
 }
 guideClose.addEventListener("click",function(){if(!guideBusy)dialog.close()});
 dialog.addEventListener("cancel",function(event){if(guideBusy)event.preventDefault()});
 guideForm.addEventListener("submit",function(event){
  event.preventDefault();
  if(!guideEditor)return;
  var request={revision:editorData.revision,guides:guideEditor.read()};
  edit(async function(token){
   var data=await api.request(editorRoute,{method:"PATCH",data:request});
   if(token===guideTicket)renderGuide(data);
  },"",T.upload_guide_saved);
 });
 function renderHistory(data){
  history.replaceChildren();
  data.items.forEach(function(item){
   var row=node("article","","submission-row"), heading=node("div","","submission-heading");
   var state=item.status==="approved"&&!item.published_slug?item.status_label+T.upload_unpublished:item.status_label;
   heading.append(node("h3",item.title),node("span",state,"submission-badge "+item.status));
   row.append(heading,node("p",item.category+" · "+item.filename+" · "+cabinFileSize(item.size),"upload-hint"));
   row.append(node("p",new Date(item.created_at).toLocaleString("zh-CN"),"upload-hint"));
   if(item.review_note)row.append(node("p",T.upload_review_note+item.review_note,"submission-note"));
   if(item.published_slug){
    var link=node("a",T.upload_public_link,"text-link button-quiet");
    link.href="#guide/"+item.published_slug+"/overview";
    link.addEventListener("click",function(event){
     if(event.ctrlKey||event.metaKey||event.shiftKey||event.altKey)return;
     event.preventDefault();win.location.hash=link.hash;win.location.reload();
    });
    row.append(link);
   }
   if(item.can_edit_guide)row.append(button(T.upload_edit_guide,"button btn sm",function(){openGuide(item)}));
   history.append(row);
  });
  if(!data.items.length)history.append(node("p",T.upload_history_empty,"upload-hint"));
  page=data.page;
  $("upload-history-page").textContent=page+" / "+data.pages;
  pager.hidden=data.pages===1;
  prev.disabled=page<=1;
  next.disabled=page>=data.pages;
 }
 async function load(number){
  var request=++ticket;
  try{
   var data=await api.request("/api/uploads/?page="+number);
   if(request!==ticket)return;
   var previous=category.value;
   categories=data.categories;
   limit=data.max_file_size;
   category.replaceChildren();
   categories.forEach(function(item){category.add(new Option(categoryName(item),item.id))});
   if(categories.some(function(item){return item.id===previous}))category.value=previous;
   syncTypes();
   if(!categories.length)notice(T.upload_no_categories,true);
   renderHistory(data);
  }catch(error){
   if(request!==ticket)return;
   history.replaceChildren(node("p",error.message,"submission-error"));
   if(error.status===401)await api.refreshSession().catch(function(){});
  }
 }
 function sync(user,visible){
  var identity=user?user.id:null;
  if(userId!==identity){
   ++ticket;
   ++guideTicket;
   if(dialog.open)dialog.close();
   userId=identity;
   categories=[];
   limit=0;
   form.reset();
   category.replaceChildren();
   syncTypes();
   history.replaceChildren();
   pager.hidden=true;
   notice("");
  }
  $("upload-gate").hidden=!!identity;
  $("upload-workspace").hidden=!identity;
  $("upload-login").hidden=!api.isOnline();
  $("upload-gate-text").textContent=api.isOnline()?T.upload_login_required:T.upload_offline;
  if(identity&&visible)load(1);
 }
 $("upload-login").addEventListener("click",function(){openLogin(this)});
 category.addEventListener("change",function(){file.value="";syncTypes()});
 type.addEventListener("change",function(){file.value="";setAccept()});
 prev.addEventListener("click",function(){load(page-1)});
 next.addEventListener("click",function(){load(page+1)});
 form.addEventListener("submit",async function(event){
  event.preventDefault();
  if(busy||!userId||submit.disabled)return;
  var selected=file.files[0],ext=type.value;
  if(!selected||selected.size===0||selected.size>limit||(ext!=="*"&&!selected.name.toLowerCase().endsWith("."+ext))){
   notice(T.upload_form_invalid,true);
   file.focus();
   return;
  }
  var owner=userId;
  busy=true;
  syncButton();
  notice(T.upload_sending);
  try{
   await api.request("/api/uploads/",{method:"POST",form:new win.FormData(form)});
   if(userId!==owner)return;
   form.reset();
   syncTypes();
   notice(T.upload_sent);
   await load(1);
  }catch(error){
   if(userId===owner)notice(error.message,true);
  }finally{
   busy=false;
   syncButton();
  }
 });
 return {sync:sync};
}
