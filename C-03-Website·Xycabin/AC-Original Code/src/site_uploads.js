function cabinFileSize(bytes) {
 "use strict";
 if(bytes<1024)return bytes+" B";
 var unit=bytes<1048576?1024:1048576;
 return new Intl.NumberFormat("zh-CN",{maximumFractionDigits:1}).format(bytes/unit)+(unit===1024?" KB":" MB");
}


function createCabinTransfers(doc,win){
 "use strict";
 var panel=doc.getElementById("upload-transfers"), list=doc.getElementById("upload-transfer-list");
 function node(tag,text,cls){
  var element=doc.createElement(tag);
  if(text)element.textContent=text;
  if(cls)element.className=cls;
  return element;
 }
 function start(location,files){
  var card=node("article","","upload-transfer-card"), title=node("strong",location),
      status=node("p","","upload-transfer-status"), stats=node("div","","upload-transfer-stats"),
      quantity=node("span"), speed=node("span"), progress=node("progress"),
      chart=node("div","","upload-speed-chart"), header=node("div","","upload-transfer-header"),
      close=node("button","关闭","button btn sm"), total=files.reduce(function(sum,file){return sum+file.size},0),
      bytes=0, current=0, sampleAt=0, sampleBytes=0, samples=[], maximum=0;
  close.type="button";close.hidden=true;close.addEventListener("click",function(){card.remove();panel.hidden=!list.children.length});
  progress.max=100;progress.value=0;progress.setAttribute("aria-label",location+"上传进度");
  chart.setAttribute("aria-hidden","true");
  status.setAttribute("role","status");
  header.append(title,close);stats.append(quantity,speed);
  card.append(header,status,progress,stats,chart);list.prepend(card);panel.hidden=false;
  Array.from(list.querySelectorAll("[data-complete]")).slice(3).forEach(function(entry){entry.remove()});
  function graph(rate){
   samples.push(rate);
   if(samples.length>28)samples.shift();
   maximum=Math.max(...samples,1);
   chart.replaceChildren(...samples.map(function(value){
    var bar=node("span");bar.style.height=Math.max(3,Math.round(100*value/maximum))+"%";return bar;
   }));
  }
  function update(value,rate){
   progress.value=total?Math.min(100,Math.floor(100*value/total)):100;
   quantity.textContent=progress.value+"% · "+cabinFileSize(value)+" / "+cabinFileSize(total);
   speed.textContent=cabinFileSize(rate)+"/s";
  }
  update(0,0);
  return {
   file:function(file,index){
    bytes=current;sampleAt=win.performance.now();sampleBytes=bytes;
    status.textContent=(index+1)+" / "+files.length+" · "+file.name;
    var rate=0;
    return function(ratio){
     current=bytes+Math.round(ratio*file.size);
     var now=win.performance.now(),elapsed=now-sampleAt;
     if(elapsed>=180||ratio===1){
      if(current>sampleBytes&&elapsed>0){
       rate=Math.round((current-sampleBytes)*1000/elapsed);
       graph(rate);
      }
      sampleAt=now;sampleBytes=current;
     }
     update(current,rate);
     if(ratio===1)status.textContent="服务器处理中 · "+file.name;
    };
   },
   finish:function(message,error){
    status.textContent=message;status.classList.toggle("submission-error",!!error);
    if(!error){
     update(total,0);
     speed.textContent="已完成";
     chart.classList.add("is-complete");
     chart.replaceChildren(...Array.from({length:28},function(){
      var bar=node("span");bar.style.height="100%";return bar;
     }));
    }else{
     speed.textContent="";
    }
    close.hidden=false;card.dataset.complete="";
    if(!error&&win.setTimeout){
     win.setTimeout(function(){if(card.isConnected){card.remove();panel.hidden=!list.children.length}},2200);
    }
   }
  };
 }
 function archive(plan,api){
  var card=node("article","","upload-transfer-card archive-transfer"), title=node("strong",plan.filename),
      header=node("div","","upload-transfer-header"), close=node("button","×","audio-close"),
      progress=node("progress"), stats=node("div","","upload-transfer-stats"),
      quantity=node("span"), speed=node("span"), status=node("p","","upload-transfer-status"),
      began=win.performance.now(), lastChange=began, lastSent=0, timer;
  close.type="button";
  close.setAttribute("aria-label","关闭进度面板，下载将继续");
  close.addEventListener("click",function(){
   win.clearTimeout(timer);card.remove();panel.hidden=!list.children.length;
  });
  header.append(title,close);
  progress.max=plan.bytes;
  progress.value=0;
  progress.setAttribute("aria-label","ZIP 发送进度");
  stats.append(quantity,speed);
  quantity.textContent=plan.files+" 个文件 · "+cabinFileSize(plan.bytes);
  status.textContent="正在连接下载…";
  card.append(header,progress,stats,status);
  list.prepend(card);panel.hidden=false;
  Array.from(list.querySelectorAll("[data-complete]")).slice(3).forEach(function(entry){entry.remove()});
  function duration(seconds){
   var value=Math.ceil(seconds);
   return (value>=60?Math.floor(value/60)+" 分 ":"")+value%60+" 秒";
  }
  function finish(message){
   status.textContent=message;card.dataset.complete="";speed.textContent="";
  }
  async function poll(){
   if(!card.isConnected)return;
   try{
    var current=await api.request("/api/download-progress/"+plan.transfer+"/");
    if(!card.isConnected)return;
    var now=win.performance.now();
    if(current.state==="waiting"){
     if(now-began>15000)return finish("请在浏览器下载列表中确认进度");
    }else{
     var sent=current.sent,total=current.total;
     if(sent!==lastSent){lastSent=sent;lastChange=now}
     progress.max=total;progress.value=sent;
     quantity.textContent=Math.floor(sent/total*100)+"% · "+cabinFileSize(sent)+" / "+cabinFileSize(total);
     if(current.state==="sent")return finish("服务器已发送 · 用时 "+duration(current.elapsed)+"，保存状态见浏览器");
     if(current.state==="interrupted")return finish("传输中断，请重新下载");
     var rate=sent/Math.max(0.1,current.elapsed);
     if(now-lastChange>4000)rate=0;
     speed.textContent=rate?cabinFileSize(rate)+"/s":"";
     status.textContent="服务器发送中 · 已用 "+duration((now-began)/1000)+
      (rate?" · 预计剩余 "+duration((total-sent)/rate):" · 等待传输");
    }
   }catch(error){return finish("请在浏览器下载列表中查看进度")}
   timer=win.setTimeout(poll,1200);
  }
  timer=win.setTimeout(poll,450);
 }
 return {start:start,archive:archive};
}

function cabinUploadTypeMatches(filename,type){
 return type==="*"||!!type&&filename.toLowerCase().endsWith("."+type);
}

function createCabinUploads(doc,win,api,openLogin,categoryName,T,transfers){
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
   const byline=node("p","","upload-hint");
   if(item.person)byline.append(cabinPerson(item,doc)," · ");
   byline.append(new Date(item.created_at).toLocaleString("zh-CN"));
   row.append(byline);
   if(item.review_note)row.append(node("p",T.upload_review_note+item.review_note,"submission-note"));
   if(item.published_slug){
    var link=node("a",T.upload_public_link,"text-link button-quiet");
    cabinLink(link,"#guide/"+item.published_slug+"/overview");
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
 async function load(number,requestedCategory){
  var request=++ticket;
  try{
   var data=await api.request("/api/uploads/?page="+number);
   if(request!==ticket)return;
   var previous=requestedCategory||category.value;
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
 function sync(user,visible,requestedCategory){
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
  if(identity&&visible){
   load(1,requestedCategory);
   api.directory?.history($("upload-link-history"));
  }else if(!identity)$("upload-link-history")?.replaceChildren();
 }
 $("upload-login").addEventListener("click",function(){openLogin(this)});
 var dropZone=$("upload-drop-zone");
 ["dragenter","dragover"].forEach(function(eventName){
  dropZone.addEventListener(eventName,function(event){
   if(!Array.from(event.dataTransfer.types).includes("Files"))return;
   event.preventDefault();
   event.dataTransfer.dropEffect=busy||!type.value?"none":"copy";
   dropZone.classList.toggle("upload-drop-active",!busy&&!!type.value);
  });
 });
 dropZone.addEventListener("dragleave",function(event){
  if(!dropZone.contains(event.relatedTarget))dropZone.classList.remove("upload-drop-active");
 });
 dropZone.addEventListener("drop",function(event){
  dropZone.classList.remove("upload-drop-active");
  if(!Array.from(event.dataTransfer.types).includes("Files"))return;
  event.preventDefault();
  if(busy||!type.value)return;
  var selected=event.dataTransfer.files[0];
  if(event.dataTransfer.files.length!==1||event.dataTransfer.items[0]?.webkitGetAsEntry?.()?.isDirectory){
   notice("每次投稿请选择一个文件。",true);
   return;
  }
  var matching=Array.from(type.options).find(function(option){
   return cabinUploadTypeMatches(selected.name,option.value);
  });
  if(!matching){notice("当前资源分类不支持这个文件类型。",true);return}
  type.value=matching.value;setAccept();
  file.files=event.dataTransfer.files;
  var title=form.elements.namedItem("title");
  if(!title.value)title.value=selected.name.slice(0,100);
  notice("文件已选择，请填写投稿信息。");
  title.focus();
 });
 category.addEventListener("change",function(){file.value="";syncTypes()});
 type.addEventListener("change",function(){file.value="";setAccept()});
 prev.addEventListener("click",function(){load(page-1)});
 next.addEventListener("click",function(){load(page+1)});
 form.addEventListener("submit",async function(event){
  event.preventDefault();
  if(busy||!userId||submit.disabled)return;
  var selected=file.files[0],ext=type.value;
  if(!selected||selected.size===0||selected.size>limit||!cabinUploadTypeMatches(selected.name,ext)){
   notice(T.upload_form_invalid,true);
   file.focus();
   return;
  }
  var owner=userId, task=transfers.start(categoryName(categories.find(function(item){return item.id===category.value})),[selected]);
  busy=true;
  syncButton();
  notice(T.upload_sending);
  try{
   const response=await api.request("/api/uploads/",{method:"POST",form:new win.FormData(form),progress:task.file(selected,0)});
   const published=response.item?.status==="approved";
   task.finish(published?"已上传并发布":"已上传，等待审核");
   if(userId!==owner)return;
   form.reset();
   syncTypes();
   notice(published?"已上传并发布，所有可访问此目录的用户均可查看。":T.upload_sent);
   await load(1);
  }catch(error){
   task.finish(error.message,true);
   if(userId===owner)notice(error.message,true);
  }finally{
   busy=false;
   syncButton();
  }
 });
 return {sync:sync};
}
