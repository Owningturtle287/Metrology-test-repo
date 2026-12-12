"use strict";
const $=id=>document.getElementById(id);
const PPT=new Set("ppt pptx pptm pps ppsx ppsm pot potx potm".split(" "));
const XLS=new Set("xls xlsx xlsm xlsb xlt xltx xltm xlam xla".split(" "));
const labels={bubble:"Bubble Drawings",data:"Datasheets",projects:"Projects"};
const typeOf=name=>{const ext=name.split(".").pop().toLowerCase();return name.includes(".")?(PPT.has(ext)?"bubble":XLS.has(ext)?"data":"other"):"other"};
const uuid=()=>crypto.randomUUID();
let db,tab="bubble",folder=null,revision=0,busy=false,installEvent,toastTimer;
function request(req){return new Promise((resolve,reject)=>{req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error)})}
function openDB(){return new Promise((resolve,reject)=>{const r=indexedDB.open("metrology-workspace-web-v1",1);r.onupgradeneeded=()=>{const d=r.result;d.createObjectStore("files",{keyPath:"id"});const folders=d.createObjectStore("folders",{keyPath:"id"});folders.add({id:uuid(),name:"General Project",created:Date.now()})};r.onsuccess=()=>resolve(r.result);r.onerror=()=>reject(r.error);r.onblocked=()=>reject(new Error("Close other Metrology tabs and reload."))})}
async function all(store){return request(db.transaction(store,"readonly").objectStore(store).getAll())}
async function get(store,id){return request(db.transaction(store,"readonly").objectStore(store).get(id))}
function transaction(stores,work){return new Promise((resolve,reject)=>{const tx=db.transaction(stores,"readwrite");tx.oncomplete=()=>resolve();tx.onerror=e=>reject(e.target.error||tx.error||new Error("Storage operation failed"));tx.onabort=()=>reject(tx.error||new Error("Storage operation cancelled"));try{work(tx)}catch(e){tx.abort();reject(e)}})}
function put(store,row){return transaction([store],tx=>tx.objectStore(store).put(row))}
function remove(store,id){return transaction([store],tx=>tx.objectStore(store).delete(id))}
function node(tag,cls,text){const el=document.createElement(tag);if(cls)el.className=cls;if(text!==undefined)el.textContent=text;return el}
function button(text,cls,fn){const el=node("button",cls,text);el.type="button";el.addEventListener("click",fn);return el}
function notice(message){clearTimeout(toastTimer);$("toast").textContent=message;$("toast").hidden=false;toastTimer=setTimeout(()=>$("toast").hidden=true,4500)}
function fail(e){notice(e?.message||String(e))}
function safe(fn){return async (...args)=>{try{await fn(...args)}catch(e){fail(e)}}}
function size(n){return n<1024?n+" B":n<1048576?(n/1024).toFixed(1)+" KB":n<1073741824?(n/1048576).toFixed(1)+" MB":(n/1073741824).toFixed(1)+" GB"}
function formatDate(n){return new Intl.DateTimeFormat(undefined,{month:"short",day:"numeric",year:"numeric"}).format(n)}
function validate(name,location){if(location!=="projects"&&typeOf(name)!==location)throw new Error(labels[location]+" accepts only "+(location==="bubble"?"PowerPoint":"Excel")+" files.")}
function setBusy(v){busy=v;$("use-template").disabled=v;$("primary").disabled=v;$("grid").classList.toggle("busy",v)}
// Ship only this published inspection. Other project folders stay device-local.
// A project link or opening its card imports the originals into the normal stores.
const part18 = {
 name: "Part18",
 files: [
  ["Part18_Bubble_Drawing.pptx", "sha256-yE16G2PX7YAPdbMRLx2I82AYRZrZj2Ry29+eGR+QiyU="],
  ["Part18_Datasheet.xlsx", "sha256-aBymwRvj08SJg6FMMgwsJMINghaaM0O179goHNfIugg="],
  ["Part18_Original.jpeg", "sha256-JMg83HNoEhhz2pl1t/UlE127QLqtqrvQ+S+M970htlo="]
 ]
};
const installedPart18 = folders => folders.find(f=>f.bundle===part18.name);
const namedPart18 = folders => folders.find(f=>f.name.toLowerCase()===part18.name.toLowerCase());

async function readPart18([name,integrity]){
 const res=await fetch("./inspections/Part18/"+name,{integrity});
 if(!res.ok)throw Error("Missing project file");
 const blob=await res.blob();
 return {id:uuid(),name,size:blob.size,created:Date.now(),location:"projects",blob};
}

async function storePart18(docs){
 let id,added=0;
 // Recheck in one serialized transaction. Two tabs can finish fetching together.
 await transaction(["folders","files"],tx=>{
  const folders=tx.objectStore("folders"),files=tx.objectStore("files");
  const projects=folders.getAll(),items=files.getAll();
  items.onsuccess=()=>{
   const previous=installedPart18(projects.result);
   if(previous){id=previous.id;return}
   const target=namedPart18(projects.result)||{id:uuid(),name:part18.name,created:Date.now()};
   id=target.id;
   const taken=new Set(items.result.filter(f=>f.folder===id).map(f=>f.name.toLowerCase()));
   for(const doc of docs){
    // Keep same-named local copies, including unsynced measurements.
    if(taken.has(doc.name.toLowerCase()))continue;
    files.add({...doc,folder:id});
    added++;
   }
   // Track the folder, not its name. Keep renames, moves and removals on reopen.
   folders.put({...target,bundle:part18.name});
  };
 });
 return {id,added};
}

async function openPart18(){
 if(busy)return;
 setBusy(true);
 const origin=tab,sourceFolder=folder;
 try{
  const saved=installedPart18(await all("folders"));
  if(saved){await navigate("projects",saved.id);return}
  notice("Opening Part18…");
  const docs=await Promise.all(part18.files.map(readPart18));
  const {id,added}=await storePart18(docs);
  if(added&&navigator.storage?.persist)navigator.storage.persist().catch(()=>{});
  if(tab===origin&&folder===sourceFolder)await navigate("projects",id);
  else await render();
  notice(added?"Part18 saved on this device.":"Opened your existing Part18 files.");
 }catch(e){
  if(tab===origin&&folder===sourceFolder)await navigate("projects");
  notice(e.name==="QuotaExceededError"?"Free up device storage and open Part18 again.":
   "Could not save Part18. Check your connection and open the project again.");
 }finally{setBusy(false)}
}

const icons={
folder:'<svg viewBox="0 0 72 72" fill="none" aria-hidden="true"><path d="M6 18h22l8 8h30v33H6z" fill="currentColor" opacity=".24"/><path d="M6 18h22l8 8h30v33H6z" stroke="currentColor" stroke-width="3.5" stroke-linejoin="round"/><path d="M7 32h58" stroke="currentColor" stroke-width="3"/></svg>',
bubble:'<svg viewBox="0 0 72 72" fill="none" aria-hidden="true"><path d="M19 6h25l13 13v47H19z" fill="white" stroke="currentColor" stroke-width="2.5" stroke-linejoin="round"/><path d="M44 6v13h13" stroke="currentColor" stroke-width="2.5"/><rect x="25" y="28" width="26" height="20" rx="2" stroke="currentColor" stroke-width="2"/><circle cx="38" cy="38" r="6" fill="currentColor"/><path d="M25 55h25" stroke="currentColor" stroke-width="2.5"/></svg>',
data:'<svg viewBox="0 0 72 72" fill="none" aria-hidden="true"><path d="M19 6h25l13 13v47H19z" fill="white" stroke="currentColor" stroke-width="2.5" stroke-linejoin="round"/><path d="M44 6v13h13" stroke="currentColor" stroke-width="2.5"/><rect x="25" y="29" width="26" height="24" rx="1" stroke="currentColor" stroke-width="2"/><path d="M25 37h26M25 45h26M34 29v24M43 29v24" stroke="currentColor" stroke-width="1.5"/></svg>',
other:'<svg viewBox="0 0 72 72" fill="none" aria-hidden="true"><path d="M19 6h25l13 13v47H19z" fill="white" stroke="currentColor" stroke-width="2.5" stroke-linejoin="round"/><path d="M44 6v13h13M26 31h24M26 41h24M26 51h17" stroke="currentColor" stroke-width="2.5"/></svg>'};
const palette={folder:["#2459ce","#eaf0ff","PROJECT"],bubble:["#b85c28","#fff0e7","POWERPOINT"],data:["#18805b","#e8f5ef","EXCEL"],other:["#60758a","#edf1f6","FILE"]};
function card(row,isFolder){const k=isFolder?"folder":typeOf(row.name),[accent,tint,tag]=palette[k];const el=node("article","card");el.style.setProperty("--accent",accent);el.style.setProperty("--tint",tint);const open=safe(()=>row.available?openPart18():isFolder?navigate("projects",row.id):fileMenu(row,true));const art=button("","art",open);art.setAttribute("aria-label","Open "+row.name);art.innerHTML=icons[k];el.append(art);const body=node("div","card-body");body.append(node("span","tag",tag),node("h2","filename",row.name),node("p","detail",row.available?row.count+" files · Save on open":isFolder?row.count+" "+(row.count===1?"file":"files"):size(row.size)+" · "+formatDate(row.created)));const actions=node("div","card-actions");const more=button("⋯","icon-button",safe(()=>isFolder?folderMenu(row):fileMenu(row,false)));more.setAttribute("aria-label","Actions for "+row.name);actions.append(button("Open","button",open));if(!row.available)actions.append(more);body.append(actions);el.append(body);return el}
async function navigate(next,id=null){tab=next;folder=id;$("search").value="";document.querySelectorAll(".tab").forEach(el=>{const active=el.dataset.tab===next;el.classList.toggle("active",active);if(active)el.setAttribute("aria-current","page");else el.removeAttribute("aria-current")});await render()}
async function render(){if(!db)return;const token=++revision,current=tab,selected=folder;const [files,folders]=await Promise.all([all("files"),all("folders")]);if(token!==revision)return;const isFolders=current==="projects"&&!selected;const currentFolder=folders.find(f=>f.id===selected);if(selected&&!currentFolder){await navigate("projects");return}const title=currentFolder?.name||labels[current];$("title").textContent=title;$("back").hidden=!selected;$("section-label").textContent=current==="projects"?"PROJECT WORKSPACE":"DOCUMENT LIBRARY";$("subtitle").textContent=isFolders?"Organize related documents in custom folders.":currentFolder?"Project folder · All file types accepted.":current==="bubble"?"PowerPoint presentations only.":"Excel workbooks only.";$("primary").textContent=isFolders?"＋ New folder":"＋ Upload files";$("search").placeholder=isFolders?"Search project folders":"Search files";
let rows=isFolders?folders.map(f=>({...f,count:files.filter(x=>x.folder===f.id).length})):files.filter(f=>f.location===current&&f.folder===selected);
if(isFolders&&!installedPart18(folders)&&!namedPart18(folders)){
 rows.push({available:true,name:part18.name,count:part18.files.length,created:0});
}
const total=rows.length,q=$("search").value.trim().toLocaleLowerCase();rows=rows.filter(r=>r.name.toLocaleLowerCase().includes(q));const sort=$("sort").value;rows.sort((a,b)=>sort==="az"?a.name.localeCompare(b.name):sort==="za"?b.name.localeCompare(a.name):sort==="size"?(b.size??b.count)-(a.size??a.count):b.created-a.created);
$("datasheet-template").hidden=current!=="data";
const noun=isFolders?"folder":"file";$("count").textContent=rows.length+" of "+total+" "+noun+(total===1?"":"s");const grid=$("grid");grid.replaceChildren();
if(!rows.length){const empty=node("div","empty");empty.append(node("div","empty-art",isFolders?"▱":"＋"),node("h2","",q?"No matching items":isFolders?"Create a project":current==="data"?"No saved datasheets yet":"Your library is ready"),node("p","",q?"Try a different search.":isFolders?"Keep related documents together in your own folders.":current==="data"?"Use the template above or upload an Excel workbook.":"Upload your first file to get started. You can also drop files here from your computer."));if(!q&&current!=="data")empty.append(button(isFolders?"＋ New folder":"＋ Upload files","button primary",safe(primary)));grid.append(empty)}
else rows.forEach(r=>grid.append(card(r,isFolders)))}
function closeDialog(){$("dialog").close()}
function showDialog(title,content,actions){if($("dialog").open)closeDialog();$("dialog-title").textContent=title;$("dialog-content").replaceChildren(...content);$("dialog-actions").replaceChildren(...actions);$("dialog").showModal()}
function confirmDialog(title,description,actionText,action){showDialog(title,[node("p","dialog-description",description)],[button("Cancel","button",closeDialog),button(actionText,"button primary",safe(async()=>{await action();closeDialog();await render()}))])}
function folderName(row){const input=node("input","dialog-input");input.type="text";input.maxLength=100;input.placeholder="e.g. Part 1042 inspection";input.value=row?.name||"";input.setAttribute("aria-label","Project folder name");const error=node("p","error");const save=async()=>{const name=input.value.trim();if(!name){error.textContent="Enter a folder name.";return}const folders=await all("folders");if(folders.some(f=>f.id!==row?.id&&f.name.toLocaleLowerCase()===name.toLocaleLowerCase())){error.textContent="A folder with that name already exists.";return}const item=row?{...row,name}:{id:uuid(),name,created:Date.now()};await put("folders",item);closeDialog();await navigate("projects",row?null:item.id);notice(row?"Folder renamed":"Project folder created")};input.addEventListener("keydown",safe(async e=>{if(e.key==="Enter"){e.preventDefault();await save()}}));showDialog(row?"Rename folder":"New project folder",[input,error],[button("Cancel","button",closeDialog),button(row?"Save name":"Create folder","button primary",safe(save))]);input.focus()}
function folderMenu(row){showDialog(row.name,[button("Rename folder","button menu-button",()=>folderName(row)),button("Delete empty folder","button menu-button danger",()=>confirmDialog("Delete folder?","Only empty folders can be deleted.","Delete folder",async()=>{await new Promise((resolve,reject)=>{const tx=db.transaction(["folders","files"],"readwrite"),r=tx.objectStore("files").getAll();let nonempty=false;r.onsuccess=()=>{if(r.result.some(f=>f.folder===row.id)){nonempty=true;tx.abort()}else tx.objectStore("folders").delete(row.id)};tx.oncomplete=resolve;tx.onabort=()=>reject(new Error(nonempty?"Move files out of the folder first.":"Could not delete folder."));tx.onerror=()=>reject(tx.error)});notice("Folder deleted")}))],[button("Done","button",closeDialog)])}
// The bundled workbook is a read-only source. Only copies get workspace IDs.
async function useTemplate(){
 if(busy||tab!=="data")return;
 const files=await all("files");
 if(busy||tab!=="data"||$("dialog").open)return;
 const taken=new Set(files.filter(f=>f.location==="data").map(f=>f.name.toLocaleLowerCase()));
 const input=node("input","dialog-input");
 input.id="datasheet-name";input.maxLength=120;input.enterKeyHint="go";
 const label=node("label","template-label","File name");
 label.htmlFor=input.id;
 const field=node("div","template-field");
 field.append(input,node("span","",".xlsx"));
 const error=node("p","error");error.setAttribute("role","alert");
 const title="Metrology Datasheet";
 input.value=title;
 for(let n=2;taken.has(input.value.toLocaleLowerCase()+".xlsx");n++)input.value=title+" "+n;
 const cancel=button("Cancel","button",closeDialog);
 const create=button("Create copy","button primary",safe(async()=>{
  if(busy)return;
  const base=input.value.trim().replace(/\.xlsx$/i,"").trim();
  if(!base||/[\\/:*?"<>|\u0000-\u001f]/.test(base)||/[.]$/.test(base)){
   error.textContent="Enter a valid file name.";return;
  }
  const name=base+".xlsx";
  if(taken.has(name.toLocaleLowerCase())){
   error.textContent="A datasheet with this name already exists. Choose another name.";return;
  }
  error.textContent="";
  create.disabled=cancel.disabled=input.disabled=$("close-dialog").disabled=true;
  create.textContent="Creating…";
  const preventClose=e=>e.preventDefault();
  $("dialog").addEventListener("cancel",preventClose);
  setBusy(true);
  let row;
  try{
   const response=await fetch("./templates/Metrology Datasheet-template.xlsx",{
    integrity:"sha256-7G9VlYVGyelk0plYDmWxnrZxqtHX+oGP6iqaK1zQn2A="
   });
   if(!response.ok)throw Error("Template unavailable");
   const blob=await OfficeEditor.newDatasheet(await response.blob());
   row={id:uuid(),name,size:blob.size,created:Date.now(),location:"data",folder:null,blob};
   await put("files",row);
  }catch(e){
   error.textContent=e.name==="QuotaExceededError"?"Device storage is full.":
    "Could not create the copy. Check your connection and device storage, then try again.";
   return;
  }finally{
   setBusy(false);
   $("dialog").removeEventListener("cancel",preventClose);
   create.disabled=cancel.disabled=input.disabled=$("close-dialog").disabled=false;
   create.textContent="Create copy";
  }
  closeDialog();
  $("search").value="";
  await render();
  await fileMenu(row,true);
 }));
 input.onkeydown=e=>{if(e.key==="Enter"&&!e.isComposing){e.preventDefault();create.click()}};
 showDialog("New datasheet",[node("p","dialog-description","Your copy will be saved in Datasheets on this device."),label,field,error],[cancel,create]);
 input.select();
}
function primary(){if(busy)return;if(tab==="projects"&&!folder){folderName();return}const picker=$("picker");picker.accept=tab==="bubble"?[...PPT].map(e=>"."+e).join(","):tab==="data"?[...XLS].map(e=>"."+e).join(","):"";picker.click()}
async function importFiles(list,location=tab,target=folder){if(busy||!list.length)return;if(location==="projects"&&!target){notice("Open or create a project folder first.");return}setBusy(true);let success=0;const errors=[];try{for(const file of list){try{validate(file.name,location);if(target&&!await get("folders",target))throw new Error("Project no longer exists.");await put("files",{id:uuid(),name:file.name,size:file.size,created:Date.now(),location,folder:target,blob:file});success++}catch(e){errors.push(file.name+": "+(e.name==="QuotaExceededError"?"Device storage is full.":e.message))}}await render();if(errors.length){showDialog("Import results",[node("p","dialog-description",success+" imported; "+errors.length+" rejected."),...errors.slice(0,12).map(e=>node("p","error",e))],[button("Done","button",closeDialog)])}else notice(success+" "+(success===1?"file":"files")+" imported");if(success&&navigator.storage?.persist)navigator.storage.persist().catch(()=>{})}finally{setBusy(false)}}
function download(row){const url=URL.createObjectURL(row.blob),a=node("a");a.href=url;a.download=row.name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000)}
function fileMenu(row,open){if(open&&window.OfficeEditor?.supports(row.name))return window.OfficeEditor.open(row);const file=new File([row.blob],row.name,{type:row.blob.type||"application/octet-stream"});const share=!!navigator.canShare?.({files:[file]});const content=[node("p","dialog-description",size(row.size)+" · "+formatDate(row.created))];
if(open&&/\.jpe?g$/i.test(row.name)){
 const url=URL.createObjectURL(row.blob),preview=node("img");
 preview.src=url;preview.alt=row.name;preview.style.width="100%";
 content.push(preview);
 $("dialog").addEventListener("close",()=>URL.revokeObjectURL(url),{once:true});
}
if(window.OfficeEditor?.supports(row.name))content.push(button("Edit in workspace","button menu-button primary",safe(()=>window.OfficeEditor.open(row))));if(share)content.push(button("Open / share with another app","button menu-button",safe(async()=>{try{await navigator.share({files:[file],title:row.name})}catch(e){if(e.name!=="AbortError")throw e}})));content.push(button("Download / save a copy","button menu-button",()=>download(row)));if(!open){content.push(button("Move to…","button menu-button",safe(()=>moveMenu(row))),button("Remove from workspace","button menu-button danger",()=>confirmDialog("Remove file?","This deletes the saved copy in this browser. Your original file is unchanged.","Remove",async()=>{await remove("files",row.id);notice("File removed")})))}showDialog(row.name,content,[button("Done","button",closeDialog)])}
async function moveMenu(row){const folders=await all("folders");const destinations=[];const k=typeOf(row.name);if(k!=="other"&&row.location!==k)destinations.push({location:k,folder:null,name:labels[k]});for(const f of folders)if(f.id!==row.folder)destinations.push({location:"projects",folder:f.id,name:"Project / "+f.name});if(!destinations.length){showDialog("Move file",[node("p","dialog-description","Create another project folder first.")],[button("Done","button",closeDialog)]);return}let selected=destinations[0];const choices=destinations.map((d,i)=>{const label=node("label","choice");const radio=node("input");radio.type="radio";radio.name="destination";radio.checked=i===0;radio.onchange=()=>{if(radio.checked)selected=d};label.append(radio,node("span","",d.name));return label});showDialog("Move file",[node("p","dialog-description",row.name),...choices],[button("Cancel","button",closeDialog),button("Move file","button primary",safe(async()=>{validate(row.name,selected.location);if(selected.folder&&!await get("folders",selected.folder))throw new Error("Project no longer exists.");await put("files",{...row,location:selected.location,folder:selected.folder});closeDialog();await render();notice("Moved to "+selected.name)}))])}
function install(){if(installEvent){const event=installEvent;installEvent=null;event.prompt();return}showDialog("Add to home screen",[node("p","dialog-description","On iPhone or iPad, open this page in Safari, tap Share, then choose Add to Home Screen. On Android, open the browser menu and choose Install app or Add to Home screen.")],[button("Done","button primary",closeDialog)])}
window.addEventListener("beforeinstallprompt",e=>{e.preventDefault();installEvent=e});
$("install").onclick=install;$("close-dialog").onclick=closeDialog;$("dialog-form").onsubmit=e=>e.preventDefault();
$("use-template").onclick=safe(useTemplate);
$("primary").onclick=safe(primary);$("back").onclick=safe(()=>navigate("projects"));$("picker").onchange=safe(async e=>{const files=[...e.target.files];e.target.value="";await importFiles(files)});$("search").oninput=safe(render);$("sort").onchange=safe(render);document.querySelectorAll(".tab").forEach(el=>el.onclick=safe(()=>navigate(el.dataset.tab)));
const grid=$("grid");grid.addEventListener("dragover",e=>{if(e.dataTransfer.types.includes("Files")){e.preventDefault();grid.classList.add("drop-active")}});grid.addEventListener("dragleave",e=>{if(!grid.contains(e.relatedTarget))grid.classList.remove("drop-active")});grid.addEventListener("drop",safe(async e=>{e.preventDefault();grid.classList.remove("drop-active");await importFiles([...e.dataTransfer.files])}));window.addEventListener("dragover",e=>e.preventDefault());window.addEventListener("drop",e=>e.preventDefault());
(async()=>{try{db=await openDB();await render();if("serviceWorker" in navigator)navigator.serviceWorker.register("./sw.js").catch(()=>{});
if(new URLSearchParams(location.search).get("project")===part18.name)await openPart18();
}catch(e){$("grid").replaceChildren(node("div","empty","Could not open local storage. Use a regular browser window and allow site storage."));$("count").textContent="Storage unavailable";$("primary").disabled=true;fail(e)}})();
