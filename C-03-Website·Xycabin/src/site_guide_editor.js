function createCabinGuideEditor(doc, container, guides, T, prefix, extra) {
 "use strict";
 var fields=[], key=0, current=0;
 function node(tag,cls,text){var el=doc.createElement(tag);if(cls)el.className=cls;if(text)el.textContent=text;return el}
 function button(text,cls,handler){
  var control=node("button",cls,text);control.type="button";control.addEventListener("click",handler);return control;
 }
 function field(box,id,label,value,lines,required,hint){
  var wrap=node("div","admin-field"), name=node("label","",label), control=node(lines?"textarea":"input");
  control.id=id;name.htmlFor=id;control.value=value||"";control.required=required;
  if(lines)control.rows=lines;
  wrap.append(name,control);
  if(hint)wrap.append(node("p","admin-hint",hint));
  box.append(wrap);
  return control;
 }
 function show(index){
  current=Math.max(0,Math.min(index,fields.length-1));
  fields.forEach(function(row,i){row.box.hidden=i!==current});
  previous.disabled=current===0;
  next.disabled=current>=fields.length-1;
  progress.textContent=fields.length?(current+1)+" / "+fields.length:"0 / 0";
 }
 function add(guide){
  var index=key++, box=node("fieldset","admin-guide-editor");
  box.append(node("legend","",T.guide_editor_legend));
  var row={id:guide.id,box:box,
   title:field(box,prefix+"-title-"+index,T.guide_editor_title,guide.title,0,true),
   summary:field(box,prefix+"-summary-"+index,T.guide_editor_summary,guide.summary,0,true),
   steps:field(box,prefix+"-steps-"+index,T.guide_editor_steps,(guide.steps||[]).join("\n"),3,true,T.guide_editor_steps_hint),
   note:field(box,prefix+"-note-"+index,T.guide_editor_note,guide.note,3,false)};
  fields.push(row);
  if(extra)extra(guide,box);
  box.append(button(T.guide_editor_remove,"admin-link-button danger",function(){
   fields=fields.filter(function(entry){return entry!==row});box.remove();show(current);
  }));
  list.append(box);
  return row;
 }
 var head=node("div","admin-toolbar"), list=node("div","admin-guide-editors");
 var navigation=node("div","guide-editor-pagination"),progress=node("output","num");
 progress.setAttribute("aria-live","polite");
 var previous=button("← "+T.guide_editor_prev,"button",function(){show(current-1)}),
     next=button(T.guide_editor_next+" →","button",function(){show(current+1)});
 navigation.append(previous,progress,next);
 head.append(node("h3","",T.guide_editor_heading),button(T.guide_editor_add,"button",function(){
  var added=add({});show(fields.length-1);added.title.focus();
 }));
 container.append(head,navigation,list);
 guides.forEach(add);
 show(0);
 var handlingInvalid=false;
 list.addEventListener("invalid",function(event){
  if(handlingInvalid)return;
  var index=fields.findIndex(function(row){return row.box.contains(event.target)});
  if(index<0)return;
  handlingInvalid=true;
  show(index);
  queueMicrotask(function(){handlingInvalid=false});
 },true);
 return {read:function(){return fields.map(function(row){
  return {id:row.id,title:row.title.value,summary:row.summary.value,note:row.note.value,
          steps:row.steps.value.split(/\r?\n/).map(function(step){return step.trim()}).filter(Boolean)};
 })}};
}
