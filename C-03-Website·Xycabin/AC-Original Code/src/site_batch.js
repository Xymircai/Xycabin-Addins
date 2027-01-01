function createCabinBatchSelection(doc, actionText, submit, options) {
 "use strict";
 options=options||{};
 var entries=[], busy=false, toolbar=doc.createElement("div"), label=doc.createElement("label"),
     all=doc.createElement("input"), action=actionText?doc.createElement("button"):null, counter=doc.createElement("output");
 toolbar.className="batch-toolbar";
 all.type="checkbox";
 label.append(all," 全选本页");
 if(action){
  action.type="button";action.className="button"+(/删除/.test(actionText)?" batch-delete-btn":"");action.textContent=actionText;
 }
 counter.setAttribute("aria-live","polite");
 var download;
 if(options.download){
  download=doc.createElement("button");
  download.type="button";download.className="button batch-download-btn";download.textContent="批量下载";
  download.addEventListener("click",function(){if(!busy)options.download(checked(),download)});
 }
 var extras=(options.extraActions||[]).map(function(spec){
  var button=doc.createElement("button");
  button.type="button";
  button.className="button"+(spec.className?" "+spec.className:"");
  button.textContent=spec.label;
  button.addEventListener("click",function(){if(!busy)spec.run(checked(),button)});
  return {spec:spec,button:button};
 });
 toolbar.append(label);
 if(action)toolbar.append(action);
 if(download)toolbar.append(download);
 extras.forEach(function(entry){toolbar.append(entry.button)});
 toolbar.append(counter);
 function checked(){return selected().map(function(entry){return entry.item})}
 function manageable(){return options.canManage?checked().filter(options.canManage):checked()}
 function selected(){return entries.filter(function(entry){return entry.box.checked})}
 function sync(){
  var picked=checked(), count=picked.length;
  toolbar.hidden=!entries.length;
  all.checked=!!entries.length&&count===entries.length;
  all.indeterminate=count>0&&!all.checked;
  all.disabled=busy;
  if(action){
   action.hidden=!!options.canManage&&!entries.some(function(entry){return options.canManage(entry.item)});
   action.disabled=busy||!manageable().length;
  }
  if(download)download.disabled=busy||!count;
  extras.forEach(function(entry){
   var shown=typeof entry.spec.visible==="function"?!!entry.spec.visible(entries):true;
   var enabled=typeof entry.spec.enabled==="function"?!!entry.spec.enabled(picked):count>0;
   entry.button.hidden=!shown;
   entry.button.disabled=busy||!enabled;
  });
  counter.textContent="已选 "+count+" 项";
  entries.forEach(function(entry){entry.box.disabled=busy});
 }
 all.addEventListener("change",function(){
  entries.forEach(function(entry){entry.box.checked=all.checked});sync();
 });
 if(action)action.addEventListener("click",function(){if(!busy&&submit)submit(manageable())});
 sync();
 return {element:toolbar,
  add:function(item,defer){
   var box=doc.createElement("input");box.type="checkbox";
   box.className="batch-row-checkbox";box.setAttribute("aria-label","选择 "+item.name);
   box.addEventListener("change",sync);entries.push({item:item,box:box});if(!defer)sync();
   return box;
  },
  checked:checked,
  sync:sync,
  reset:function(defer){entries=[];if(!defer)sync()},
  busy:function(value){busy=value;sync()}
 };
}

function cabinBatchResult(items, results, done) {
 "use strict";
 var names=new Map(items.map(function(item){return [item.id,item.name]}));
 var failures=results.filter(function(result){return !result.ok}).map(function(result){
  return (names.get(result.id)||result.id)+" · "+result.message;
 });
 var message=done+" "+(results.length-failures.length)+" 项。";
 if(failures.length)message+=" "+failures.length+" 项未完成。\n"+failures.join("\n");
 return {message:message,failed:!!failures.length};
}
