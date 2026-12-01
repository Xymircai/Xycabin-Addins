function createCabinLearning(doc,win,api,openLogin,motion,T){
 "use strict";
 var $=function(id){return doc.getElementById("learning-"+id)},
     list=$("list"), search=$("search"), input=$("files"), status=$("status"),
     editor=$("edit"), editForm=$("edit-form"), name=$("name"), preview=$("preview"),
     endpoint="/api/learning/", userId=null, folder="", page=1, limit=0, active=false,
     busy=false, ready=false, revision=0, getTicket=0, searchTimer, editing;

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
 }
 function breadcrumbs(path){
  var current=[{id:"",name:T.learning_root}].concat(path);
  $("trail").replaceChildren();
  current.forEach(function(item,index){
   if(index){var slash=node("span","/","breadcrumb-separator");slash.setAttribute("aria-hidden","true");$("trail").append(slash)}
   if(index===current.length-1){
    var label=node("span",item.name,"breadcrumb-current");label.setAttribute("aria-current","location");$("trail").append(label);
   }else $("trail").append(link(item.name,route(item.id),"breadcrumb-link"));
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
  $("edit-save").textContent=deleting?T.learning_delete:T.learning_save;
  editError("");
  editor.showModal();
  if(deleting)$("edit-cancel").focus();
  else {name.focus();name.select()}
 }
 function renderItems(items){
  list.replaceChildren();
  items.forEach(function(item){
   var isFolder=item.kind==="folder", row=node("article","","learning-row"),
       main=node("div","","learning-main"),
       glyph=node("span","","learning-glyph "+item.kind),
       title=node("h2"), controls=node("div","","learning-row-actions"),
       info=[isFolder?T.learning_folder:cabinFileSize(item.size),item.owner,
             new Date(item.created_at).toLocaleDateString("zh-CN")].filter(Boolean);
   glyph.setAttribute("aria-hidden","true");
   if(!isFolder&&item.review_status&&item.review_status!=="approved")info.push(item.review_label);
   title.append(isFolder?link(item.name,route(item.id),"learning-title-link"):node("span",item.name));
   main.append(title,node("p",info.join(" · "),"upload-hint"));
   if(!isFolder){
    if(item.preview)controls.append(action(T.learning_preview,function(){showPreview(item)}));
    var download=link(T.learning_download,"/downloads/learning/"+item.id,"text-link");
    download.download=item.name;
    controls.append(download);
   }
   if(item.can_manage){
    controls.append(action(T.learning_rename,function(){showEditor(item,false)}),
                    action(T.learning_delete,function(){showEditor(item,true)},"text-link learning-link learning-delete"));
   }
   row.append(glyph,main,controls);
   list.append(row);
  });
  if(!items.length)list.append(node("p",search.value.trim()?T.learning_no_match:T.learning_empty,"learning-empty"));
  motion.enter(list);
 }
 async function load(number){
  var ticket=++getTicket;
  var params=new win.URLSearchParams({page:number,q:search.value.trim()});
  if(folder)params.set("parent",folder);
  list.setAttribute("aria-busy","true");
  try{
   var data=await api.request(endpoint+"?"+params);
   if(ticket!==getTicket)return;
   page=data.page;
   limit=data.max_file_size;
   ready=true;
   $("upload-hint").textContent=T.learning_upload_hint.replace("{size}",cabinFileSize(limit));
   breadcrumbs(data.trail);
   renderItems(data.items);
   $("pager").hidden=data.pages<=1;
   $("page-count").textContent=page+" / "+data.pages;
   $("prev").disabled=page<=1;
   $("next").disabled=page>=data.pages;
  }catch(error){
   if(ticket!==getTicket)return;
   var failure=node("p",error.message,"learning-empty submission-error");
   if(error.status===404&&folder)failure.append(" · ",link(T.learning_root,route(),"text-link"));
   list.replaceChildren(failure);
   if(error.status===401)await api.refreshSession().catch(function(){});
  }finally{
   if(ticket===getTicket){list.setAttribute("aria-busy","false");buttons()}
  }
 }
 function sync(user,visible,id){
  var identity=user?user.id:null, destination=id===undefined?folder:id;
  var reset=identity!==userId||visible!==active||destination!==folder;
  userId=identity;active=visible;folder=destination;
  $("gate").hidden=!!userId;
  $("workspace").hidden=!userId;
  $("login").hidden=!api.isOnline();
  $("gate-text").textContent=api.isOnline()?T.learning_guest:T.learning_offline;
  if(reset){
   revision++;getTicket++;
   win.clearTimeout(searchTimer);
   if(editor.open)editor.close();
   if(preview.open)preview.close();
   search.value="";input.value="";ready=false;
   $("trail").replaceChildren();$("pager").hidden=true;$("upload-hint").textContent="";
   list.replaceChildren(node("p",T.learning_loading,"learning-empty"));
   notice("");buttons();
  }
  if(active&&userId&&reset)load(1);
 }
 $("login").addEventListener("click",function(){openLogin(this)});
 $("new").addEventListener("click",function(){showEditor(null,false)});
 $("upload").addEventListener("click",function(){input.click()});
 $("prev").addEventListener("click",function(){load(page-1)});
 $("next").addEventListener("click",function(){load(page+1)});
 search.addEventListener("input",function(){
  getTicket++;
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
    if(!file.size||file.size>limit){failures.push(file.name+" · "+T.learning_invalid_file);continue}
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
  }finally{input.value="";busy=false;buttons()}
 });
 return {sync:sync};
}
