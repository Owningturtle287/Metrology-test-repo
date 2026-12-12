/* Local Office editor. OOXML XML parts are patched in place; all other ZIP entries survive. */
(() => {
"use strict";
const SS="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const P="http://schemas.openxmlformats.org/presentationml/2006/main";
const A="http://schemas.openxmlformats.org/drawingml/2006/main";
const R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XML="http://www.w3.org/XML/1998/namespace";
const excel=/\.(xlsx|xlsm|xltx|xltm)$/i,ppt=/\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i;
const el=(name,cls,text)=>{const x=document.createElement(name);if(cls)x.className=cls;if(text!==undefined)x.textContent=text;return x};
function btn(text,cls,fn){const b=el("button",cls,text);b.type="button";b.onclick=fn;return b}
const children=(n,name)=>Array.from(n?.children||[]).filter(x=>x.localName===name);
const first=(n,name)=>children(n,name)[0];
const descendants=(n,name)=>Array.from(n?.getElementsByTagNameNS("*",name)||[]);
const attr=(n,key,defaultValue="")=>n?.getAttribute(key)??defaultValue;
const num=(n,key,d=0)=>{const v=n?.getAttribute(key);return v===null||v===undefined?d:Number(v)||0};
// Office may prefix individual relationship parts with a UTF-8 byte order mark.
// JSZip has already decoded it. Give the XML parser a clean declaration.
const xml=(str)=>{const d=new DOMParser().parseFromString(str.replace(/^\uFEFF/,""),"application/xml");if(descendants(d,"parsererror").length)throw Error("Invalid document XML.");return d};
function create(d,ns,name,attrs={}){const x=d.createElementNS(ns,name);for(const [k,v] of Object.entries(attrs))x.setAttribute(k,String(v));return x}
const serialize=d=>new XMLSerializer().serializeToString(d);
function normalize(base,target){if(!target||/^[a-z]+:/i.test(target)||target.includes("\\"))return null;const parts=(target[0]==="/"?target.slice(1):base.slice(0,base.lastIndexOf("/")+1)+target).split("/"),out=[];for(const p of parts){if(p===".."){if(!out.length)return null;out.pop()}else if(p&&p!==".")out.push(p)}return out.join("/")}
function relPath(path){const i=path.lastIndexOf("/");return path.slice(0,i+1)+"_rels/"+path.slice(i+1)+".rels"}
async function readXml(zip,path,optional=false){const f=zip.file(path);if(!f){if(optional)return null;throw Error("Missing Office document part: "+path)}if(f._data?.uncompressedSize>40*1024*1024)throw Error("This document part is too large for the browser editor.");return xml(await f.async("string"))}
async function relations(zip,path){const d=await readXml(zip,relPath(path),true),map=new Map();if(d)for(const r of descendants(d,"Relationship")){if(attr(r,"TargetMode")!=="External"){const p=normalize(path,attr(r,"Target"));if(p)map.set(attr(r,"Id"),p)}}return map}
function rid(n){return n.getAttributeNS(R,"id")||n.getAttribute("r:id")}
function textNodes(n){return descendants(n,"t")}
const textOf=n=>textNodes(n).map(t=>t.textContent).join("");
const {colName,parseRef}=window.SheetShift;

function makeText(d,ns,name,value){const t=create(d,ns,name);t.textContent=value;return t}
// Only the library's "Use template" action calls this. The bundled workbook,
// imported files and existing inspections retain their original dimensions.
async function newDatasheet(source){
 const zip=await JSZip.loadAsync(await source.arrayBuffer());
 const path="xl/worksheets/sheet1.xml",doc=await readXml(zip,path);
 // Leave room for Remarks, Dimension/Tol, In Tol and Out Tol in Excel units.
 const widths={A:14,B:19,D:9,E:11};
 for(const col of children(first(doc.documentElement,"cols"),"col")){
  const width=widths[colName(num(col,"min")-1)];
  if(width)col.setAttribute("width",width);
 }
 zip.file(path,serialize(doc),{createFolders:false});
 return zip.generateAsync({type:"blob",compression:"DEFLATE",mimeType:source.type});
}
let current=null;
async function open(row){
 if(current)return;
 if(!window.JSZip)throw Error("Office editor is not ready. Reload the app and try again.");
 if(row.size>60*1024*1024)throw Error("The browser editor supports Office files up to 60 MB. Download larger files to edit in Office.");
 if(typeof closeDialog==="function"&&document.getElementById("dialog")?.open)closeDialog();
 const session=new Session(row);current=session;
 try{session.zip=await JSZip.loadAsync(await row.blob.arrayBuffer());if(current!==session)return;
 const entries=Object.values(session.zip.files);if(entries.length>15000||entries.reduce((sum,f)=>sum+(f._data?.uncompressedSize||0),0)>350*1024*1024)throw Error("This Office package is too large to edit safely in the browser.");
 if(excel.test(row.name))await session.excel();else await session.presentation();
 }catch(e){if(current===session){session.destroy();throw Error("Cannot open this document: "+(e.message||e))}}
}
class Session{
 constructor(row){this.row=row;this.dirty=false;this.saving=false;this.zoom=100;this.changed=new Map();this.urls=[];this.cleanup=[];this.isExcel=excel.test(row.name);this.accent=this.isExcel?"#18805b":"#bd552d";
 this.root=el("section","office-editor");this.root.setAttribute("role","region");this.root.setAttribute("aria-label","Office document editor");this.root.style.setProperty("--office-accent",this.accent);this.top=el("div","office-top");this.back=btn("‹ Library","button",()=>this.close());const icon=el("div","office-mark",this.isExcel?"X":"P");const name=el("div","office-name");name.append(el("strong","",row.name));this.state=el("small","","Opening document…");name.append(this.state);this.saveButton=btn("Save","button primary office-save",()=>this.save().catch(e=>notice(e.message)));this.saveButton.disabled=true;this.copyButton=btn("Export","button",()=>this.export().catch(e=>notice(e.message)));this.copyButton.disabled=true;this.top.append(this.back,icon,name,this.copyButton,this.saveButton);this.root.append(this.top);this.loading=el("div","office-loading","Reading Office document…");this.root.append(this.loading);document.body.append(this.root);document.body.classList.add("office-doc-hidden");this.key=e=>{if((e.metaKey||e.ctrlKey)&&e.key.toLowerCase()==="s"){e.preventDefault();this.save().catch(x=>notice(x.message))}};window.addEventListener("keydown",this.key);this.unload=e=>{if(this.dirty){e.preventDefault();e.returnValue=""}};window.addEventListener("beforeunload",this.unload)}
 init(){this.loading.remove();this.state.textContent="Saved in workspace";this.saveButton.disabled=false;this.copyButton.disabled=false}
 mark(path,doc){this.forgetUndo();this.changed.set(path,doc);this.dirty=true;this.state.textContent="Unsaved changes"}
 flush(){if(document.activeElement&&this.root.contains(document.activeElement))document.activeElement.blur()}
 async blob(){this.flush();for(const [path,doc] of this.changed)this.zip.file(path,serialize(doc));return this.zip.generateAsync({type:"blob",compression:"DEFLATE",compressionOptions:{level:4},mimeType:this.row.blob.type||"application/octet-stream"})}
 async save(){if(this.structureBusy||!this.zip||this.saving||this.saveButton.disabled)return;this.flush();if(!this.dirty){notice("Already saved");return}this.saving=true;this.saveButton.disabled=true;this.copyButton.disabled=true;this.back.disabled=true;this.root.inert=true;this.state.textContent="Saving…";try{const blob=await this.blob();const latest=await get("files",this.row.id);if(!latest)throw Error("File no longer exists in workspace.");await put("files",{...latest,blob,size:blob.size,modified:Date.now()});this.row={...latest,blob,size:blob.size};this.forgetUndo();this.changed.clear();this.dirty=false;this.state.textContent="Saved in workspace";notice("Changes saved to original workspace file")}catch(e){this.state.textContent="Save failed · changes retained";throw e}finally{this.saving=false;this.root.inert=false;this.saveButton.disabled=false;this.copyButton.disabled=false;this.back.disabled=false}}
 async export(){if(this.saving)return;this.flush();const blob=this.dirty?await this.blob():this.row.blob;download({...this.row,blob});notice("Exported a copy")}
 async close(){if(this.saving)return;this.flush();if(this.dirty&&!confirm("Close without saving your changes?"))return;this.destroy();await render()}
 destroy(){this.cleanup.forEach(fn=>fn());this.urls.forEach(u=>URL.revokeObjectURL(u));window.removeEventListener("keydown",this.key);window.removeEventListener("beforeunload",this.unload);this.root.remove();document.body.classList.remove("office-doc-hidden");if(current===this)current=null}
 status(left,right=""){if(!this.statusBar){this.statusBar=el("div","office-status");this.root.append(this.statusBar)}this.statusBar.replaceChildren(el("span","",left),el("span","",right))}
 info(text){this.root.append(el("div","office-info",text))}
 async excel(){
 this.bookPath="xl/workbook.xml";this.book=await readXml(this.zip,this.bookPath);const rels=await relations(this.zip,this.bookPath);this.sheets=descendants(this.book,"sheet").map(s=>({name:attr(s,"name"),path:rels.get(rid(s)),state:attr(s,"state")})).filter(s=>s.path&&this.zip.file(s.path));if(!this.sheets.length)throw Error("No worksheets found.");
 const sharedPath=[...rels.values()].find(x=>/\/sharedStrings\.xml$/i.test(x))||"xl/sharedStrings.xml";const shared=await readXml(this.zip,sharedPath,true);this.shared=shared?descendants(shared,"si").map(si=>children(si,"t").map(t=>t.textContent).join("")||children(si,"r").map(r=>first(r,"t")?.textContent||"").join("")):[];
 await this.loadStyles(rels);this.sheetDocs=new Map();this.rowStart=0;this.colStart=0;this.selected="A1";this.init();
 this.root.classList.add("office-excel");this.formatRibbon();
 const fbar=el("div","office-formula");this.refInput=el("input","office-cell-ref");this.refInput.setAttribute("aria-label","Go to cell");this.refInput.value="A1";this.refInput.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();const a=parseRef(this.refInput.value);if(a){if(!this.multiMode){this.multiCells.clear();this.range=null;this.headerSelection=null}this.rowStart=Math.floor(a.r/this.visibleRows())*this.visibleRows();this.colStart=Math.floor(a.c/this.visibleCols())*this.visibleCols();this.selected=colName(a.c)+(a.r+1);this.rangeAnchor=null;this.revealSelection()}else notice("Enter a cell reference such as A1")}};this.formula=el("input");this.formula.setAttribute("aria-label","Cell value or formula");this.formula.placeholder="Value or =formula";const commit=()=>{if(!this.formula.readOnly&&this.formula.value!==this.readCell(this.selected).value){if(this.writeCell(this.selected,this.formula.value))this.updateCell(this.selected)}};this.formula.onchange=commit;this.formula.onkeydown=e=>{if(e.key==="Enter"){commit();this.formula.blur()}};fbar.append(this.refInput,el("span","fx","fx"),this.formula);this.formulaBar=fbar;
 this.undoButton=btn("↶ Undo","office-undo",()=>this.restoreDelete());
 this.undoButton.hidden=true;this.undoButton.setAttribute("aria-label","Undo deletion");
 const context=el("div","office-context");
 context.append(this.formulaBar,this.selectionBar,this.undoButton);this.root.append(context);

 this.sheetScroll=el("div","office-sheet-scroll");this.root.append(this.documentViewport(this.sheetScroll));this.sheetTabs=el("div","office-sheet-tabs");this.root.append(this.sheetTabs);this.status("Spreadsheet editor");await this.switchSheet(this.sheets.findIndex(s=>s.state!=="hidden"&&s.state!=="veryHidden")<0?0:this.sheets.findIndex(s=>s.state!=="hidden"&&s.state!=="veryHidden"))
 }
 async switchSheet(i){this.flush();if(!this.sheets[i])return;const s=this.sheets[i];if(!this.sheetDocs.has(s.path))this.sheetDocs.set(s.path,await readXml(this.zip,s.path));this.sheetIndex=i;this.sheet=s;this.sheetDoc=this.sheetDocs.get(s.path);this.forgetUndo();this.sheetData=first(this.sheetDoc.documentElement,"sheetData");if(!this.sheetData)throw Error("Unsupported worksheet structure.");this.refreshStructure();this.range=null;this.headerSelection=null;this.rangeAnchor=null;this.multiCells=new Set();this.multiMode=false;this.rowStart=0;this.colStart=0;this.selected="A1";this.renderSheet();this.sheetTabs.replaceChildren(...this.sheets.map((item,index)=>btn(item.name+(item.state==="hidden"||item.state==="veryHidden"?" (hidden)":""),index===i?"selected":"",()=>this.switchSheet(index).catch(e=>notice(e.message)))))}
 readCell(ref){const c=this.cellMap?.get(ref);if(!c)return {value:"",locked:this.isLocked(ref)};const f=first(c,"f"),v=first(c,"v"),t=attr(c,"t");let value=f?"="+f.textContent:t==="s"?this.shared[Number(v?.textContent)]??"":t==="inlineStr"?textOf(first(c,"is")):t==="b"?(v?.textContent==="1"?"TRUE":"FALSE"):v?.textContent??"";return {value,locked:this.isLocked(ref)||!!(f&&attr(f,"t")&&attr(f,"t")!=="normal")}}
 isLocked(ref){if(first(this.sheetDoc?.documentElement,"sheetProtection"))return true;const pos=parseRef(ref);if(!pos)return true;for(const m of descendants(first(this.sheetDoc?.documentElement,"mergeCells"),"mergeCell")){const [a,b]=attr(m,"ref").split(":").map(parseRef);if(a&&b&&pos.r>=a.r&&pos.r<=b.r&&pos.c>=a.c&&pos.c<=b.c&&(pos.r!==a.r||pos.c!==a.c))return true}for(const f of this.arrayRanges||[]){if(pos.r>=f.a.r&&pos.r<=f.b.r&&pos.c>=f.a.c&&pos.c<=f.b.c)return true}return false}
 writeCell(ref,value){const pos=parseRef(ref);if(!pos||this.readCell(ref).locked){notice("This cell is protected or part of a merged/array formula.");return false}if(value===this.readCell(ref).value)return true;let c=this.cellMap.get(ref);const d=this.sheetDoc;if(!c){const rows=children(this.sheetData,"row");let row=rows.find(x=>num(x,"r")===pos.r+1);if(!row){row=create(d,SS,"row",{r:pos.r+1});this.sheetData.insertBefore(row,rows.find(x=>num(x,"r")>pos.r+1)||null)}c=create(d,SS,"c",{r:ref});row.insertBefore(c,children(row,"c").find(x=>(parseRef(attr(x,"r"))?.c??-1)>pos.c)||first(row,"extLst")||null);this.cellMap.set(ref,c);this.rowMap?.set(pos.r+1,row);const style=this.inheritedStyle(pos);if(style)c.setAttribute("s",style)}for(const x of Array.from(c.children))if(["f","v","is"].includes(x.localName))x.remove();c.removeAttribute("t");const insert=x=>c.insertBefore(x,first(c,"extLst")||null);
 if(value.startsWith("=")&&value.length>1){insert(makeText(d,SS,"f",value.slice(1)));this.recalculate()}
 else if(value==="TRUE"||value==="FALSE"){c.setAttribute("t","b");insert(makeText(d,SS,"v",value==="TRUE"?"1":"0"))}
 else if(value!==""&&/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(value)&&Number.isFinite(Number(value))&&!/^[-+]?0\d/.test(value)){insert(makeText(d,SS,"v",String(Number(value))))}
 else if(value!==""){c.setAttribute("t","inlineStr");const inline=create(d,SS,"is"),t=makeText(d,SS,"t",value.startsWith("'")?value.slice(1):value);t.setAttributeNS(XML,"xml:space","preserve");inline.append(t);insert(inline)}
 const dimension=first(d.documentElement,"dimension");if(dimension){const refs=attr(dimension,"ref").split(":");const a=parseRef(refs[0]),b=parseRef(refs[1]||refs[0]);if(a&&b){const minR=Math.min(a.r,pos.r),minC=Math.min(a.c,pos.c),maxR=Math.max(b.r,pos.r),maxC=Math.max(b.c,pos.c);dimension.setAttribute("ref",colName(minC)+(minR+1)+":"+colName(maxC)+(maxR+1))}}
 this.mark(this.sheet.path,d);this.recalculate();if(ref===this.selected)this.updateSymbolButton();return true}
 recalculate(){let calc=first(this.book.documentElement,"calcPr");if(!calc){calc=create(this.book,SS,"calcPr");const after=Array.from(this.book.documentElement.children).find(x=>["oleSize","customWorkbookViews","pivotCaches","smartTagPr","smartTagTypes","webPublishing","fileRecoveryPr","webPublishObjects","extLst"].includes(x.localName));this.book.documentElement.insertBefore(calc,after||null)}calc.setAttribute("fullCalcOnLoad","1");calc.setAttribute("forceFullCalc","1");this.mark(this.bookPath,this.book)}
 updateCell(ref){const input=this.cellInputs?.get(ref);if(input)input.value=this.readCell(ref).value}
 pointString(p){return colName(p.c)+(p.r+1)}
 selectCell(ref,preserve=false){
  if(!preserve){this.multiCells.clear();this.headerSelection=null;this.range=null;this.rangeAnchor=null}
  this.selected=ref;this.refInput.value=ref;
  const data=this.readCell(ref);this.formula.value=data.value;
  this.status(this.sheet.name+" · "+ref,data.locked?"Read only":"Values / formulas");
  this.paintMulti();
 }
 page(r,c){this.flush();this.rowStart=Math.max(0,Math.min(1048576-this.visibleRows(),this.rowStart+r));this.colStart=Math.max(0,Math.min(16384-this.visibleCols(),this.colStart+c));if(!this.multiMode&&!this.multiCells.size&&!this.headerSelection?.indices){this.rangeAnchor=null;this.range=null;this.headerSelection=null;this.selected=colName(this.colStart)+(this.rowStart+1)}this.renderSheet()}


 toggleHeader(axis,index){const old=this.headerSelection,indices=old?.axis===axis&&old.indices?new Set(old.indices):new Set();if(indices.has(index))indices.delete(index);else indices.add(index);this.multiCells.clear();this.range=null;this.headerSelection=indices.size?{axis,indices,lo:Math.min(...indices),hi:Math.max(...indices),anchor:index}:null;this.selected=axis==="r"?colName(this.colStart)+(index+1):colName(index)+(this.rowStart+1);this.showTools("Edit");this.selectCell(this.selected,true)}
 selectedAxes(axis){const h=this.headerSelection;if(h){if(h.axis!==axis)throw Error("Select "+(axis==="r"?"row numbers":"column letters")+" first.");if(h.indices)return [...h.indices].sort((a,b)=>a-b);if(h.hi-h.lo>=500)throw Error("Delete at most 500 rows or columns at once.");return Array.from({length:h.hi-h.lo+1},(_,i)=>h.lo+i)}if(this.multiCells.size)return [...new Set([...this.multiCells].map(ref=>parseRef(ref)[axis]))].sort((a,b)=>a-b);if(this.multiMode)throw Error("Tap cells or headers to select them first.");if(this.range){const lo=this.range.a[axis],hi=this.range.b[axis];if(hi-lo>=500)throw Error("Delete at most 500 rows or columns at once.");return Array.from({length:hi-lo+1},(_,i)=>lo+i)}const p=parseRef(this.selected);return p?[p[axis]]:[]}
 async insertAxis(axis,start,count){
  if(this.structureBusy)return;
  this.flush();
  this.structureBusy=true;this.root.inert=true;
  try{await this.structureEdit(axis,[{start,count}],false)}
  catch(e){notice(e.message)}
  finally{this.structureBusy=false;this.root.inert=false}
 }
 deleteSelected(axis,indices=null){
  if(this.structureBusy)return;
  this.flush();
  try{
   indices=indices||this.selectedAxes(axis);
   if(!indices.length)throw Error("Select rows or columns first.");
   if(indices.length>500)throw Error("Delete at most 500 rows or columns at once.");
   const runs=SheetShift.runsFor(indices),row=axis==="r";
   const label=i=>row?String(i+1):colName(i);
   const noun=(row?"row":"column")+(indices.length===1?"":"s");
   const names=runs.map(r=>label(r.start)+(r.count>1?"–"+label(r.start+r.count-1):"")).join(", ");
   const modal=el("dialog","office-axis-dialog office-delete-dialog");
   const title=el("h2","","Delete "+noun+" "+names+"?");
   title.id="office-delete-title";modal.setAttribute("aria-labelledby",title.id);
   const summary=el("p","dialog-description","This removes "+indices.length+" entire "+noun+" and "+(indices.length===1?"its":"their")+" contents. "+(row?"Rows below will shift up.":"Columns to the right will shift left."));
   const error=el("p","office-error");error.setAttribute("role","alert");
   const cancel=btn("Cancel","button",()=>modal.close());
   const apply=btn("Delete "+noun,"button office-delete-confirm",async()=>{
    if(this.structureBusy)return;
    this.structureBusy=true;apply.disabled=true;cancel.disabled=true;this.root.inert=true;
    try{await this.structureEdit(axis,runs,true);modal.close()}
    catch(e){error.textContent=e.message;apply.disabled=false;cancel.disabled=false}
    finally{this.structureBusy=false;this.root.inert=false}
   });
   const actions=el("div","dialog-actions");actions.append(cancel,apply);
   modal.append(title,summary,error,actions);
   modal.addEventListener("cancel",e=>{if(this.structureBusy)e.preventDefault()});
   modal.addEventListener("close",()=>modal.remove());
   document.body.append(modal);modal.showModal();
  }catch(e){notice(e.message)}
 }
 headerRange(axis,index,extend=false){this.multiCells.clear();this.multiMode=false;this.rangeAnchor=null;const prev=this.headerSelection;const anchor=extend&&prev?.axis===axis?prev.anchor:index;this.headerSelection={axis,anchor,lo:Math.min(anchor,index),hi:Math.max(anchor,index)};const s=this.headerSelection;let lastRow=this.rowStart+this.visibleRows()-1,lastCol=this.colStart+this.visibleCols()-1;for(const n of this.rowMap.keys())lastRow=Math.max(lastRow,n-1);for(const k of this.cellMap.keys())lastCol=Math.max(lastCol,parseRef(k)?.c||0);lastRow=Math.min(1048575,lastRow);lastCol=Math.min(16383,lastCol);const a=axis==="r"?{r:s.lo,c:0}:{r:0,c:s.lo},b=axis==="r"?{r:s.hi,c:lastCol}:{r:lastRow,c:s.hi};this.range=(b.r-a.r+1)*(b.c-a.c+1)<=5000?{a,b}:null;this.selected=axis==="r"?colName(this.colStart)+(s.lo+1):colName(s.lo)+(this.rowStart+1);this.showTools("Edit");this.selectCell(this.selected,true)}

 makeHeader(axis,index){const th=el("th","office-axis-header");th.dataset.officeAxis=axis;th.dataset.index=index;const name=axis==="c"?colName(index):String(index+1);const label=btn(name,"office-axis-label",e=>{this.flush();if(this.multiMode)this.toggleHeader(axis,index);else this.headerRange(axis,index,e.shiftKey)});label.setAttribute("aria-label",(axis==="c"?"Select column ":"Select row ")+name);label.oncontextmenu=e=>{e.preventDefault();this.flush();if(!this.headerSelection?.indices?.has(index)||this.headerSelection.axis!==axis)this.headerRange(axis,index);this.headerMenu(axis)};const grip=el("span","office-resize-grip "+(axis==="c"?"col-grip":"row-grip"));grip.setAttribute("role","separator");grip.setAttribute("aria-orientation",axis==="c"?"vertical":"horizontal");grip.setAttribute("aria-label","Resize "+(axis==="c"?"column ":"row ")+name);grip.tabIndex=0;grip.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();this.headerRange(axis,index);this.headerMenu(axis)}};grip.onpointerdown=e=>{if(e.button!==0)return;e.preventDefault();e.stopPropagation();if(first(this.sheetDoc.documentElement,"sheetProtection")){notice("Sheet is protected");return}this.flush();const bounds=th.getBoundingClientRect(),scale=this.zoom/100,initial=axis==="c"?bounds.width:bounds.height,start=axis==="c"?e.clientX:e.clientY;let size=initial;grip.setPointerCapture(e.pointerId);const guide=el("div","office-resize-guide "+(axis==="c"?"vertical":"horizontal"));this.root.append(guide);const show=ev=>{size=Math.max(12*scale,Math.min(450*scale,initial+(axis==="c"?ev.clientX:ev.clientY)-start));const rect=th.getBoundingClientRect();if(axis==="c")guide.style.left=rect.left+size+"px";else guide.style.top=rect.top+size+"px"};show(e);grip.onpointermove=show;const finish=ev=>{grip.onpointermove=null;grip.onpointerup=null;grip.onpointercancel=null;guide.remove();if(ev.type==="pointerup"&&Math.abs(size-initial)<=3)label.click();else if(ev.type==="pointerup"){try{this.resizeAxis(axis,index,index,size/scale)}catch(err){notice(err.message)}}};grip.onpointerup=finish;grip.onpointercancel=finish};grip.ondblclick=e=>{e.preventDefault();e.stopPropagation();this.headerRange(axis,index);this.headerMenu(axis)};th.append(label,grip);return th}
 refreshStructure(){this.rowMap=new Map(children(this.sheetData,"row").map(r=>[num(r,"r"),r]));this.cellMap=new Map(descendants(this.sheetData,"c").filter(c=>attr(c,"r")).map(c=>[attr(c,"r").toUpperCase(),c]));this.columnDefs=children(first(this.sheetDoc.documentElement,"cols"),"col");this.merges=descendants(first(this.sheetDoc.documentElement,"mergeCells"),"mergeCell").map(m=>{const [a,b]=attr(m,"ref").split(":").map(parseRef);return {a,b:b||a}}).filter(m=>m.a&&m.b)}
 columnContainer(){let cols=first(this.sheetDoc.documentElement,"cols");if(!cols){cols=create(this.sheetDoc,SS,"cols");this.sheetDoc.documentElement.insertBefore(cols,this.sheetData)}return cols}
 columnSegments(){const result=[];for(const c of this.columnDefs||[]){const a=num(c,"min")-1,b=num(c,"max")-1;if(a>=0&&b>=a)result.push({a,b,node:c})}return result}
 writeColumnSegments(segments){const cols=this.columnContainer();for(const c of children(cols,"col"))c.remove();for(const s of segments.filter(x=>x.b>=x.a&&x.a>=0&&x.b<16384).sort((a,b)=>a.a-b.a)){const n=s.node.cloneNode(true);n.setAttribute("min",s.a+1);n.setAttribute("max",s.b+1);cols.append(n)}if(!children(cols,"col").length)cols.remove()}
 resizeAxis(axis,lo,hi,pixels){if(first(this.sheetDoc.documentElement,"sheetProtection"))throw Error("Sheet is protected.");if(hi-lo>499)throw Error("Resize at most 500 rows or columns at a time.");pixels=Math.max(12,Math.min(450,pixels));this.flush();if(axis==="r"){for(let i=lo;i<=hi;i++){let row=this.rowMap.get(i+1);if(!row){row=create(this.sheetDoc,SS,"row",{r:i+1});this.sheetData.insertBefore(row,children(this.sheetData,"row").find(x=>num(x,"r")>i+1)||null);this.rowMap.set(i+1,row)}row.setAttribute("ht",Math.round(pixels/1.12*100)/100);row.setAttribute("customHeight","1")}}else{let segments=this.columnSegments();for(let i=lo;i<=hi;i++){const original=segments.find(s=>i>=s.a&&i<=s.b);const next=[];for(const s of segments){if(i<s.a||i>s.b)next.push(s);else{if(s.a<i)next.push({...s,b:i-1});if(s.b>i)next.push({...s,a:i+1})}}const n=original?original.node.cloneNode(true):create(this.sheetDoc,SS,"col");n.setAttribute("width",Math.max(.1,Math.min(255,Math.round((pixels-6)/5.5*100)/100)));n.setAttribute("customWidth","1");next.push({a:i,b:i,node:n});segments=next}this.writeColumnSegments(segments)}this.mark(this.sheet.path,this.sheetDoc);this.refreshStructure();this.keepScroll=true;try{this.renderSheet()}finally{this.keepScroll=false}notice((axis==="r"?"Row height":"Column width")+" updated")}
 headerMenu(axis){
  this.flush();
  let indices;
  try{indices=this.selectedAxes(axis)}catch(e){notice(e.message);return}
  const row=axis==="r",noun=row?"row":"column",ref=i=>row?String(i+1):colName(i);
  const lo=indices[0],hi=indices.at(-1),count=indices.length;
  const contiguous=hi-lo+1===count;
  const dialog=el("dialog","office-axis-dialog");
  const title=el("h2","",(row?"Rows":"Columns")+(contiguous?" "+ref(lo)+(count>1?"–"+ref(hi):""):" · "+count+" selected"));
  const close=()=>dialog.close();
  const heading=el("div","dialog-head");
  const dismiss=btn("×","icon-button",close);dismiss.setAttribute("aria-label","Close");
  heading.append(title,dismiss);dialog.append(heading);
  const error=el("p","office-error");error.setAttribute("role","alert");
  const quantity=el("input","dialog-input");
  quantity.type="number";quantity.min="1";quantity.max="500";quantity.value=count;
  quantity.inputMode="numeric";quantity.id="axis-count";
  function number(){
   const n=Number(quantity.value);
   if(!Number.isInteger(n)||n<1||n>500){error.textContent="Enter a number from 1 to 500.";return null}
   return n;
  }
  const actions=el("div","office-axis-actions");
  if(contiguous){
   const label=el("label","office-label","Number of "+noun+"s");label.htmlFor=quantity.id;
   dialog.append(label,quantity);
   const insert=after=>{
    const n=number();if(!n)return;
    close();this.insertAxis(axis,after?hi+1:lo,n);
   };
   actions.append(btn("Insert "+(row?"above":"left"),"button",()=>insert(false)),
                  btn("Insert "+(row?"below":"right"),"button",()=>insert(true)));
   actions.append(btn("Select range","button",()=>{
    const n=number();if(!n)return;
    if(lo+n>(row?1048576:16384)){error.textContent="This range extends beyond the sheet.";return}
    close();this.headerRange(axis,lo);this.headerRange(axis,lo+n-1,true);
   }));
  }else dialog.append(el("p","dialog-description","Insert and resize need a continuous selection. Only the selected "+noun+"s will be deleted."));
  actions.append(btn("Delete "+noun+"s","button danger",()=>{
   const n=number();if(!n)return;
   if(contiguous&&lo+n>(row?1048576:16384)){error.textContent="This range extends beyond the sheet.";return}
   close();this.deleteSelected(axis,contiguous?Array.from({length:n},(_,i)=>lo+i):indices);
  }));
  dialog.append(actions);
  if(contiguous){
   const label=el("label","office-label",(row?"Row height":"Column width")+" in pixels at 100%");
   const size=el("input","dialog-input");size.type="number";size.min="12";size.max="450";
   size.value=Math.round(row?this.rowHeight(lo):this.columnWidth(lo));
   size.inputMode="numeric";size.id="axis-size";label.htmlFor=size.id;
   size.setAttribute("aria-label",row?"Row height":"Column width");
   const resize=el("div","office-axis-size");
   resize.append(size,btn("Apply size","button",()=>{
    try{
     const v=Number(size.value);
     if(!Number.isFinite(v)||v<12||v>450)throw Error("Size must be between 12 and 450.");
     this.resizeAxis(axis,lo,hi,v);close();
    }catch(e){error.textContent=e.message}
   }));
   dialog.append(label,resize);
  }
  dialog.append(error);dialog.addEventListener("close",()=>dialog.remove());
  document.body.append(dialog);dialog.showModal();
 }
 // Collect mutations before touching any XML. Unsupported parts must leave the
 // entire workbook unchanged, including formulas in previously unopened sheets.
 async structureEdit(axis,runs,del){
  this.flush();
  const {point,range,formula}=SheetShift.plan(axis,runs,del,this.sheet.name);
  const d=this.sheetDoc,root=d.documentElement,updates=[];
  if(first(root,"sheetProtection"))throw Error("This sheet is protected.");
  // Some workbooks have an empty drawing part. It has no anchors to shift.
  for(const drawing of children(root,"drawing")){
   const rels=await relations(this.zip,this.sheet.path);
   const path=rels.get(rid(drawing));
   const part=path&&(await readXml(this.zip,path,true))?.documentElement;
   if(!part||part.localName!=="wsDr"||part.namespaceURI!=="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"||part.children.length)
    throw Error("This sheet has linked drawings. Use Excel to move them safely.");
  }
  const unsupported=["tableParts","legacyDrawing","legacyDrawingHF","pivotTableParts","sortState","extLst","rowBreaks","colBreaks","protectedRanges","oleObjects","controls","scenarios","customSheetViews"];
  const feature=unsupported.find(n=>first(root,n));
  if(feature||Object.keys(this.zip.files).some(p=>/^xl\/(?:charts|pivotTables|externalLinks|tables)\//i.test(p)))
   throw Error("This workbook has linked objects, tables or advanced settings. Use Excel to move them safely.");
  const affected=new Map([[this.bookPath,this.book],[this.sheet.path,d]]);

  const check=p=>{
   if(p&&(p.r>=1048576||p.c>=16384))throw Error("Insertion would push data past the end of the sheet.");
   return p;
  };
  const readRange=ref=>{
   const [a,b=a,...rest]=ref.split(":").map(parseRef);
   if(!a||!b||rest.length)throw Error("Invalid worksheet range.");
   return [a,b];
  };
  const rangeRef=([a,b])=>{
   const start=this.pointString(check(a)),end=this.pointString(check(b));
   return start===end?start:start+":"+end;
  };
  const moveRef=ref=>{
   const moved=range(...readRange(ref));
   return moved?rangeRef(moved):"";
  };
  const changes=[];
  for(const row of children(this.sheetData,"row")){
   const r=num(row,"r")-1;
   if(r<0)throw Error("Missing worksheet row number.");
   if(axis==="r")check(point({r,c:0}));
   for(const cell of children(row,"c")){
    const p=parseRef(attr(cell,"r"));
    if(!p||p.r!==r)throw Error("Invalid cell reference.");
    changes.push([cell,check(point(p))]);
   }
  }
  const segments=[];
  if(axis==="c")for(const seg of this.columnSegments()){
   const moved=range({c:seg.a,r:0},{c:seg.b,r:0});
   if(moved&&moved[0].c<16384)segments.push({...seg,a:moved[0].c,b:Math.min(16383,moved[1].c)});
  }
  const merges=first(root,"mergeCells"),promoted=new Set();
  for(const merge of children(merges,"mergeCell")){
   const [a,b]=readRange(attr(merge,"ref")),moved=range(a,b);
   if(moved&&!point(a)){
    // A partially deleted merged heading still has one value. Move that
    // value to the first surviving cell, without overwriting hidden data.
    const anchor=this.cellMap.get(this.pointString(a));
    if(anchor){
     promoted.add(anchor);
     const next={...a};
     while(!point(next))next[axis]++;
     const target=this.cellMap.get(this.pointString(next));
     if(target&&["f","v","is"].some(n=>first(target,n)))
      throw Error("Unmerge "+attr(merge,"ref")+" first to keep its hidden contents.");
     updates.push(()=>{
      const dest=this.ensureStyledCell(this.pointString(next));
      dest.replaceWith(anchor);
      anchor.setAttribute("r",this.pointString(moved[0]));
     });
    }
   }
   const ref=moved&&rangeRef(moved);
   updates.push(()=>ref&&ref.includes(":")?merge.setAttribute("ref",ref):merge.remove());
  }
  // Filter columns are offsets from the filter's left edge, not sheet indices.
  const filter=first(root,"autoFilter");
  if(filter){
   if(first(filter,"sortState")||first(filter,"extLst"))throw Error("Remove the saved filter sort in Excel first.");
   const [a,b]=readRange(attr(filter,"ref")),moved=range(a,b);
   if(moved){
    if(axis==="r"&&!point(a))throw Error("This row contains filter headings. Remove the filter in Excel first.");
    const ref=rangeRef(moved);
    updates.push(()=>filter.setAttribute("ref",ref));
    for(const col of children(filter,"filterColumn")){
     const p=point({r:a.r,c:a.c+num(col,"colId")});
     updates.push(()=>p?col.setAttribute("colId",p.c-moved[0].c):col.remove());
    }
   }else updates.push(()=>filter.remove());
  }
  const validations=first(root,"dataValidations"),links=first(root,"hyperlinks");
  const ranges=[...children(root,"conditionalFormatting"),...children(validations,"dataValidation"),...children(links,"hyperlink")];
  for(const item of ranges){
   const key=item.localName==="hyperlink"?"ref":"sqref";
   const refs=attr(item,key).trim().split(/\s+/).map(moveRef).filter(Boolean).join(" ");
   updates.push(()=>refs?item.setAttribute(key,refs):item.remove());
  }
  for(const name of descendants(this.book,"definedName")){
   const key=attr(name,"name"),value=name.textContent;
   const builtIn=["_xlnm.Print_Area","_xlnm.Print_Titles","_xlnm._FilterDatabase"].includes(key);
   if(builtIn){
    if(attr(name,"localSheetId")!==String(this.sheetIndex))continue;
    const parts=value.match(/(?:'(?:[^']|'')+'|[^!,]+)![^,]+/g);
    if(!parts||parts.join(",")!==value)throw Error("Complex print ranges require Excel.");
    const shifted=parts.map(part=>formula(part)).filter(part=>part!=="#REF!").join(",");
    updates.push(()=>{if(shifted)name.textContent=shifted;else name.remove()});
   }else{
    if(!/^(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?$/iu.test(value))
     throw Error("This workbook contains a complex defined name. Use Excel for structural edits.");
    const shifted=formula(value);
    updates.push(()=>{name.textContent=shifted});
   }
  }
  for(const sheet of this.sheets){
   const doc=this.sheetDocs.get(sheet.path)||await readXml(this.zip,sheet.path);
   const local=sheet.path===this.sheet.path;
   const formulas=["f","formula","formula1","formula2"].flatMap(n=>descendants(doc,n));
   for(const f of formulas){
    if(attr(f,"t","normal")!=="normal"&&(local||f.textContent.includes("!")))
     throw Error("Shared or array formulas require Excel for structural edits.");
    const value=formula(f.textContent,local);
    if(value!==f.textContent){
     affected.set(sheet.path,doc);
     updates.push(()=>{f.textContent=value;if(f.localName==="f")first(f.parentElement,"v")?.remove()});
    }
   }
   for(const link of descendants(doc,"hyperlink")){
    if(!attr(link,"location").includes("!"))continue;
    const value=formula(attr(link,"location"),local);
    if(value!==attr(link,"location")){
     affected.set(sheet.path,doc);
     updates.push(()=>link.setAttribute("location",value));
    }
   }
  }
  const relsPath=relPath(this.bookPath);
  const rels=this.changed.get(relsPath)||await readXml(this.zip,relsPath,true);
  const chain=descendants(rels,"Relationship").find(x=>attr(x,"Type").endsWith("/calcChain"));
  const path=chain?normalize(this.bookPath,attr(chain,"Target")):null;
  if(path){
   const types=await readXml(this.zip,"[Content_Types].xml");
   affected.set(relsPath,rels);
   affected.set("[Content_Types].xml",types);
   updates.push(()=>{
    chain.remove();
    for(const n of descendants(types,"Override"))if(attr(n,"PartName")==="/"+path)n.remove();
    this.zip.remove(path);
   });
  }

  const snapshot=del?this.beforeDelete(affected,path):null;
  for(const update of updates)update();
  for(const [cell,next] of changes){
   // Promoted merge anchors now have a different reference.
   if(!next){
    if(!promoted.has(cell))cell.remove();
   }else cell.setAttribute("r",this.pointString(next));
  }
  for(const row of children(this.sheetData,"row")){
   row.removeAttribute("spans");
   if(axis==="r"){
    const next=point({r:num(row,"r")-1,c:0});
    if(next)row.setAttribute("r",next.r+1);
    else row.remove();
   }
  }
  if(axis==="c")this.writeColumnSegments(segments);
  for(const group of [merges,validations,links]){
   if(!group)continue;
   if(!group.children.length)group.remove();
   else if(group!==links)group.setAttribute("count",group.children.length);
  }
  const dimension=first(root,"dimension");
  if(dimension){
   const a={r:1048575,c:16383},b={r:0,c:0};
   const include=p=>{
    a.r=Math.min(a.r,p.r);a.c=Math.min(a.c,p.c);
    b.r=Math.max(b.r,p.r);b.c=Math.max(b.c,p.c);
   };
   for(const cell of descendants(this.sheetData,"c"))include(parseRef(attr(cell,"r")));
   for(const m of children(merges,"mergeCell"))readRange(attr(m,"ref")).forEach(include);
   dimension.setAttribute("ref",a.r<=b.r?rangeRef([a,b]):"A1");
  }
  for(const view of descendants(first(root,"sheetViews"),"sheetView")){
   for(const element of [view,first(view,"pane"),...children(view,"selection")]){
    const key=element?.localName==="selection"?"activeCell":"topLeftCell";
    const p=parseRef(attr(element,key));
    if(!p)continue;
    const moved=point(p)||range(p,{...p,[axis]:axis==="r"?1048575:16383})?.[0]||p;
    const ref=this.pointString(moved);
    element.setAttribute(key,ref);
    if(key==="activeCell"){element.removeAttribute("activeCellId");element.setAttribute("sqref",ref)}
   }
  }
  for(const [part,doc] of affected){
   if(this.sheets.some(s=>s.path===part))this.sheetDocs.set(part,doc);
   this.mark(part,doc);
  }
  this.recalculate();
  this.refreshStructure();
  this.clearMulti();
  const focus=parseRef(this.selected);
  focus[axis]=runs[0].start;
  this.selected=this.pointString(focus);
  this.revealSelection(axis);
  this.undoDelete=snapshot;
  this.undoButton.hidden=!snapshot;
  const count=runs.reduce((sum,run)=>sum+run.count,0);
  notice((del?"Deleted ":"Inserted ")+count+" "+(axis==="r"?"row":"column")+(count===1?"":"s"));
 }

 // Keep just the previous deletion, until another edit, save or sheet switch.
 beforeDelete(parts,chainPath){
  const xmlParts=new Map();
  for(const [path,doc] of parts)xmlParts.set(path,serialize(doc));
  return {xmlParts,chain:chainPath&&this.zip.file(chainPath),dirty:this.dirty,
          selected:this.selected,rowStart:this.rowStart,colStart:this.colStart,
          top:this.sheetScroll.scrollTop,left:this.sheetScroll.scrollLeft};
 }
 forgetUndo(){
  this.undoDelete=null;
  if(this.undoButton)this.undoButton.hidden=true;
 }
 restoreDelete(){
  this.flush();
  const state=this.undoDelete;
  if(!state||this.structureBusy)return;
  const restored=new Map();
  for(const [path,data] of state.xmlParts)restored.set(path,xml(data));
  for(const [path,doc] of restored){
   if(path===this.bookPath)this.book=doc;
   if(this.sheetDocs.has(path))this.sheetDocs.set(path,doc);
   this.changed.set(path,doc);
  }
  if(state.chain)this.zip.files[state.chain.name]=state.chain;
  this.sheetDoc=this.sheetDocs.get(this.sheet.path);
  this.sheetData=first(this.sheetDoc.documentElement,"sheetData");
  this.dirty=state.dirty;
  this.state.textContent=this.dirty?"Unsaved changes":"Saved in workspace";
  this.forgetUndo();
  this.refreshStructure();
  this.clearMulti();
  this.selected=state.selected;
  this.rowStart=state.rowStart;this.colStart=state.colStart;
  this.renderSheet();
  this.sheetScroll.scrollTop=state.top;this.sheetScroll.scrollLeft=state.left;
  notice("Deletion undone");
 }
 revealSelection(axis=null){
  const p=parseRef(this.selected);
  if(p.r<this.rowStart||p.r>=this.rowStart+this.visibleRows())this.rowStart=p.r;
  if(p.c<this.colStart||p.c>=this.colStart+this.visibleCols())this.colStart=p.c;
  const {scrollLeft,scrollTop}=this.sheetScroll;
  this.keepScroll=true;
  try{this.renderSheet()}finally{this.keepScroll=false}
  this.cellInputs.get(this.selected)?.parentElement.scrollIntoView({block:"nearest",inline:"nearest"});
  // Editing a row must not jump back to column A (or vice versa).
  if(axis==="r")this.sheetScroll.scrollLeft=scrollLeft;
  if(axis==="c")this.sheetScroll.scrollTop=scrollTop;
 }

 // A worksheet page has the same cells and geometry at every magnification.
 visibleRows(){return 45}
 visibleCols(){return 20}

 documentViewport(scroller){
  this.viewport=el("div","office-document-viewport");
  this.viewport.append(scroller);
  return this.viewport;
 }

 // A full drawing can have dozens of small inspection bubbles on a single slide.
 get maxZoom(){return this.isExcel?200:600}
 setZoom(percent){
  const zoom=Math.max(50,Math.min(this.maxZoom,percent));
  const view=this.isExcel?this.sheetScroll:this.stage;
  if(!view||zoom===this.zoom)return;

  // The scroll offsets are in unscaled document coordinates. Keep the point
  // at the center in view, and leave the start of a sheet pinned at the origin.
  const {scrollLeft:x,scrollTop:y,clientWidth:w,clientHeight:h}=view;
  const cx=this.isExcel?x+w/2:x-(view.scrollWidth-w)/2;
  const cy=this.isExcel?y+h/2:y-(view.scrollHeight-h)/2;
  this.zoom=zoom;
  view.style.setProperty("--document-scale",zoom/100);
  if(this.isExcel){
   view.scrollLeft=x>0?cx-view.clientWidth/2:0;
   view.scrollTop=y>0?cy-view.clientHeight/2:0;
  }else{
   view.scrollLeft=cx+(view.scrollWidth-view.clientWidth)/2;
   view.scrollTop=cy+(view.scrollHeight-view.clientHeight)/2;
  }
 }

 zoomBar(){
  const bar=el("div","office-zoom"),slider=el("input");
  slider.type="range";slider.min="50";slider.max=String(this.maxZoom);slider.step="5";
  slider.setAttribute("aria-label","Document zoom");
  const smaller=btn("−","office-mini",()=>set(this.zoom-10));
  const larger=btn("+","office-mini",()=>set(this.zoom+10));
  const value=btn("100%","office-mini",()=>set(100));
  smaller.setAttribute("aria-label","Zoom out");
  larger.setAttribute("aria-label","Zoom in");
  value.title="Reset to 100%";
  const set=n=>{
   this.setZoom(n);
   slider.value=this.zoom;
   value.textContent=this.zoom+"%";
   slider.setAttribute("aria-valuetext",value.textContent);
   smaller.disabled=this.zoom===50;
   larger.disabled=this.zoom===this.maxZoom;
  };
  slider.oninput=slider.onchange=()=>set(slider.valueAsNumber);
  set(this.zoom);
  bar.append(el("span","office-label","Zoom"),smaller,slider,larger,value);
  return bar;
 }
 async loadStyles(rels){this.stylesPath=[...rels.values()].find(p=>/\/styles\.xml$/i.test(p))||"xl/styles.xml";this.styles=await readXml(this.zip,this.stylesPath,true);this.theme=[];const themePath=[...rels.values()].find(p=>/\/theme[^/]*\.xml$/i.test(p));if(themePath){const d=await readXml(this.zip,themePath,true),scheme=descendants(d,"clrScheme")[0];if(scheme){for(const k of ["lt1","dk1","lt2","dk2","accent1","accent2","accent3","accent4","accent5","accent6","hlink","folHlink"]){const x=first(scheme,k)?.firstElementChild;this.theme.push(attr(x,"lastClr",attr(x,"val")))}}}}
 inheritedStyle(pos){const row=this.rowMap?.get(pos.r+1);if(row?.hasAttribute("s"))return num(row,"s");const col=this.columnDefs?.find(c=>pos.c+1>=num(c,"min")&&pos.c+1<=num(c,"max"));return num(col,"style")}
 styleIndex(ref){const c=this.cellMap.get(ref);return c?.hasAttribute("s")?num(c,"s"):this.inheritedStyle(parseRef(ref))}
 styleXf(ref){return children(first(this.styles?.documentElement,"cellXfs"),"xf")[this.styleIndex(ref)]||children(first(this.styles?.documentElement,"cellXfs"),"xf")[0]}
 stylePart(xf,key,collection,tag){let id=num(xf,key);const base=children(first(this.styles?.documentElement,"cellStyleXfs"),"xf")[num(xf,"xfId")];if(attr(xf,"apply"+key[0].toUpperCase()+key.slice(1,-2))==="0"&&base)id=num(base,key);return children(first(this.styles?.documentElement,collection),tag)[id]}
 alignment(xf){return (attr(xf,"applyAlignment")==="0"?null:first(xf,"alignment"))||first(children(first(this.styles?.documentElement,"cellStyleXfs"),"xf")[num(xf,"xfId")],"alignment")}
 excelColor(c,fallback){if(!c)return fallback;let hex=attr(c,"rgb").slice(-6);if(!hex&&c.hasAttribute("theme"))hex=this.theme[num(c,"theme")]||["FFFFFF","000000","EEECE1","1F497D","4F81BD","C0504D","9BBB59","8064A2","4BACC6","F79646","0000FF","800080"][num(c,"theme")];if(!hex&&c.hasAttribute("indexed")){const indexed=descendants(first(this.styles?.documentElement,"colors"),"rgbColor");hex=attr(indexed[num(c,"indexed")],"rgb").slice(-6)||["000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF"][num(c,"indexed")%8]}if(!/^[a-f0-9]{6}$/i.test(hex||""))return fallback;const tint=Number(attr(c,"tint","0"));if(tint)hex=hex.match(/../g).map(s=>{const x=parseInt(s,16);return Math.round(tint<0?x*(1+tint):x+(255-x)*tint).toString(16).padStart(2,"0")}).join("");return "#"+hex}
 borderSpec(edge){const s=attr(edge,"style");if(!s||s==="none")return null;const map={hair:[1,"dotted"],thin:[1,"solid"],medium:[2,"solid"],thick:[3,"solid"],double:[3,"double"],dotted:[1,"dotted"],dashed:[1,"dashed"],dashDot:[1,"dashed"],dashDotDot:[1,"dashed"],mediumDashed:[2,"dashed"],mediumDashDot:[2,"dashed"],mediumDashDotDot:[2,"dashed"],slantDashDot:[2,"dashed"]};const [w,style]=map[s]||[1,"solid"];return w+"px "+style+" "+this.excelColor(first(edge,"color"),"#1e2935")}
 cellBorder(ref,side){if(!parseRef(ref))return null;const xf=this.styleXf(ref),b=this.stylePart(xf,"borderId","borders","border");return this.borderSpec(first(b,side)||first(b,side==="left"?"start":side==="right"?"end":side))}
 columnWidth(c){const col=this.columnDefs?.find(x=>c+1>=num(x,"min")&&c+1<=num(x,"max"));const base=col?.hasAttribute("width")?num(col,"width"):num(first(this.sheetDoc.documentElement,"sheetFormatPr"),"defaultColWidth",10);return Math.max(10,Math.min(450,base*5.5+6))}
 rowHeight(r){const row=this.rowMap.get(r+1),base=num(row,"ht",num(first(this.sheetDoc.documentElement,"sheetFormatPr"),"defaultRowHeight",15));return Math.max(10,Math.min(220,base*1.12))}
 paintCell(ref,td,input,merge){const pos=parseRef(ref),xf=this.styleXf(ref),font=this.stylePart(xf,"fontId","fonts","font"),fill=this.stylePart(xf,"fillId","fills","fill"),alignment=this.alignment(xf);const w=this.columnWidth(pos.c),h=this.rowHeight(pos.r);td.style.width=w+"px";td.style.minWidth=w+"px";td.style.maxWidth=merge?"none":w+"px";td.style.height=h+"px";const fontPx=Math.max(8,Math.min(30,num(first(font,"sz"),"val",11)*1.05));const actualFont=Math.max(16,fontPx),factor=fontPx/actualFont,cellHeight=merge?Array.from({length:merge.b.r-pos.r+1},(_,i)=>this.rowHeight(pos.r+i)).reduce((a,b)=>a+b,0):h,displayHeight=Math.min(cellHeight,Math.max(12,fontPx+4));input.style.setProperty("--input-scale",factor);input.style.setProperty("--display-height",displayHeight+"px");input.style.height=displayHeight/factor+"px";input.style.fontSize=actualFont+"px";input.style.width=(100/factor)+"%";input.style.transform="scale("+factor+")";input.style.fontWeight=first(font,"b")&&attr(first(font,"b"),"val")!=="0"?"700":"400";input.style.fontStyle=first(font,"i")&&attr(first(font,"i"),"val")!=="0"?"italic":"normal";input.style.textDecoration=first(font,"u")?"underline":"";input.style.color=this.excelColor(first(font,"color"),"#263a4d");const name=attr(first(font,"name"),"val");if(name)input.style.fontFamily='"'+name.replace(/["\\]/g,"")+'", "Noto Sans Symbols 2", "Noto Sans Symbols", sans-serif';const pattern=first(fill,"patternFill");if(attr(pattern,"patternType")==="solid")td.style.background=this.excelColor(first(pattern,"fgColor"),"#fff");
 const horizontal=attr(alignment,"horizontal","general");input.style.textAlign=horizontal==="center"||horizontal==="centerContinuous"?"center":horizontal==="right"?"right":horizontal==="general"&&/^[+-]?\d+(\.\d+)?$/.test(input.value)?"right":"left";const vert=attr(alignment,"vertical","bottom");input.style.top=vert==="top"?"0px":vert==="center"?"calc((100% - var(--display-height)) / 2)":"calc(100% - var(--display-height))";td.style.verticalAlign=vert==="top"?"top":vert==="center"?"middle":"bottom";
 const bottom=merge?.b.r??pos.r,right=merge?.b.c??pos.c;const refAt=(r,c)=>r<0||c<0||r>=1048576||c>=16384?"":colName(c)+(r+1);
 const edges={top:[ref,refAt(pos.r-1,pos.c),"bottom"],left:[ref,refAt(pos.r,pos.c-1),"right"],bottom:[refAt(bottom,pos.c),refAt(bottom+1,pos.c),"top"],right:[refAt(pos.r,right),refAt(pos.r,right+1),"left"]};
 for(const [side,[own,adj,opposite]] of Object.entries(edges)){const a=this.cellBorder(own,side)||this.cellBorder(ref,side),b=adj?this.cellBorder(adj,opposite):null;const spec=a||b;if(spec)td.style["border"+side[0].toUpperCase()+side.slice(1)]=spec;else if(side==="top"||side==="left")td.style["border"+side[0].toUpperCase()+side.slice(1)]="0";} }
 ensureStyledCell(ref){let c=this.cellMap.get(ref);if(c)return c;const pos=parseRef(ref),d=this.sheetDoc;let row=this.rowMap.get(pos.r+1);if(!row){row=create(d,SS,"row",{r:pos.r+1});this.sheetData.insertBefore(row,children(this.sheetData,"row").find(x=>num(x,"r")>pos.r+1)||null);this.rowMap.set(pos.r+1,row)}c=create(d,SS,"c",{r:ref});const style=this.inheritedStyle(pos);if(style)c.setAttribute("s",style);row.insertBefore(c,children(row,"c").find(x=>(parseRef(attr(x,"r"))?.c??-1)>pos.c)||first(row,"extLst")||null);this.cellMap.set(ref,c);return c}
 appendStyle(collection,tag,entry){const parent=first(this.styles.documentElement,collection);if(!parent)throw Error("This workbook has an unsupported style table.");const existing=children(parent,tag),serialized=serialize(entry);let index=existing.findIndex(x=>serialize(x)===serialized);if(index<0){index=existing.length;parent.append(entry);parent.setAttribute("count",index+1)}return index}
 setFormat(ref,modify){if(this.readCell(ref).locked)return false;if(!this.styles)throw Error("This workbook has no style table. Open and save it in Excel first.");const base=this.styleXf(ref);if(!base)throw Error("Workbook has no base cell style.");const xf=base.cloneNode(true);modify(xf);const idx=this.appendStyle("cellXfs","xf",xf);this.ensureStyledCell(ref).setAttribute("s",idx);this.mark(this.stylesPath,this.styles);this.mark(this.sheet.path,this.sheetDoc);return true}
 targets(){if(this.headerSelection?.indices){const out=[];const s=this.headerSelection;let last=s.axis==="r"?this.colStart+this.visibleCols()-1:this.rowStart+this.visibleRows()-1;for(const ref of this.cellMap.keys()){const p=parseRef(ref);last=Math.max(last,s.axis==="r"?p.c:p.r)}if((last+1)*s.indices.size>5000){notice("Select a smaller range to format.");return []}for(const i of s.indices)for(let n=0;n<=last;n++){const p=s.axis==="r"?{r:i,c:n}:{r:n,c:i};out.push({ref:this.pointString(p),...p,a:p,b:p})}return out}if(this.multiMode||this.multiCells.size){if(!this.multiCells.size){notice("Tap cells to select them first.");return []}return Array.from(this.multiCells,ref=>{const p=parseRef(ref);return {ref,...p,a:p,b:p,neighbors:this.multiCells}})}if(this.headerSelection&&!this.range){notice("Select a smaller cell range to format (up to 5,000 cells).");return []}const a=this.range?.a||parseRef(this.selected),b=this.range?.b||a;const out=[];for(let r=a.r;r<=b.r;r++)for(let c=a.c;c<=b.c;c++)out.push({ref:colName(c)+(r+1),r,c,a,b});return out}
 formatCells(modify){this.flush();try{let count=0;for(const target of this.targets())if(this.setFormat(target.ref,xf=>modify(xf,target)))count++;this.renderSheet();notice(count?count+(count===1?" cell":" cells")+" formatted":"Selection is protected")}catch(e){notice(e.message)}}
 borderMenu(mode){const style=this.borderStyle.value,color=this.borderColor.value.replace("#","").toUpperCase();this.formatCells((xf,t)=>{const d=this.styles,b=this.stylePart(xf,"borderId","borders","border"),border=b?b.cloneNode(true):create(d,SS,"border");const sides=mode==="none"||mode==="all"?["left","right","top","bottom"]:mode==="outside"?(t.neighbors?[[0,-1,"left"],[0,1,"right"],[-1,0,"top"],[1,0,"bottom"]].filter(([r,c])=>t.r+r<0||t.c+c<0||!t.neighbors.has(colName(t.c+c)+(t.r+r+1))).map(x=>x[2]):[...(t.r===t.a.r?["top"]:[]),...(t.r===t.b.r?["bottom"]:[]),...(t.c===t.a.c?["left"]:[]),...(t.c===t.b.c?["right"]:[])]):[mode];for(const side of sides){let edge=first(border,side);if(!edge){edge=create(d,SS,side);const order=["start","end","left","right","top","bottom","diagonal","vertical","horizontal"];border.insertBefore(edge,Array.from(border.children).find(x=>order.indexOf(x.localName)>order.indexOf(side))||null)}while(edge.firstChild)edge.firstChild.remove();edge.removeAttribute("style");if(mode!=="none"){edge.setAttribute("style",style);edge.append(create(d,SS,"color",{rgb:"FF"+color}))}}if(!first(border,"diagonal"))border.append(create(d,SS,"diagonal"));xf.setAttribute("borderId",this.appendStyle("borders","border",border));xf.setAttribute("applyBorder","1")})}
 alignCells(axis,value){this.formatCells(xf=>{let a=first(xf,"alignment");if(!a){a=this.alignment(xf)?.cloneNode(true)||create(this.styles,SS,"alignment");xf.insertBefore(a,first(xf,"protection")||first(xf,"extLst")||null)}a.setAttribute(axis,value);xf.setAttribute("applyAlignment","1")})}


 toggleMulti(){
  this.flush();this.rangeAnchor=null;
  if(this.multiMode){this.multiMode=false;this.paintMulti();return}
  this.multiMode=true;
  if(this.headerSelection){
   const h=this.headerSelection;
   if(!h.indices)h.indices=new Set(Array.from({length:h.hi-h.lo+1},(_,i)=>h.lo+i));
  }
  this.range=null;
  this.paintMulti();
 }
 clearMulti(){
  this.flush();this.multiCells.clear();this.multiMode=false;this.range=null;
  this.headerSelection=null;this.rangeAnchor=null;
  this.paintMulti();
 }
 toggleCell(ref){
  if(!this.multiMode)return;
  this.flush();this.headerSelection=null;this.range=null;
  if(this.multiCells.has(ref))this.multiCells.delete(ref);else this.multiCells.add(ref);
  this.selectCell(ref,true);
 }
 paintMulti(){
  if(!this.selectToggle||!this.cellInputs||!this.multiCells)return;
  const h=this.headerSelection,range=this.range;
  const contains=i=>h.indices?h.indices.has(i):i>=h.lo&&i<=h.hi;
  this.root.querySelectorAll("[data-office-axis]").forEach(th=>{
   const chosen=!!h&&h.axis===th.dataset.officeAxis&&contains(+th.dataset.index);
   th.classList.toggle("office-header-selected",chosen);
   th.querySelector("button").setAttribute("aria-pressed",String(chosen));
  });
  for(const [ref,input] of this.cellInputs){
   const td=input.parentElement,p=parseRef(ref);
   const inRange=!!(h?contains(p[h.axis]):range&&this.overlaps(p,p,range.a,range.b));
   const picked=this.multiCells.has(ref);
   const focus=!h&&!this.multiMode&&!this.multiCells.size&&ref===this.selected;
   td.classList.toggle("multi-picked",picked);
   td.classList.toggle("multi-enabled",this.multiMode);
   td.classList.toggle("range-selected",inRange);
   td.classList.toggle("active",focus);
   td.setAttribute("aria-selected",String(inRange||picked||focus));
   input.tabIndex=this.multiMode?-1:0;td.tabIndex=this.multiMode?0:-1;
   if(this.multiMode){td.setAttribute("aria-label","Select cell "+ref);td.setAttribute("role","gridcell")}
   else{td.removeAttribute("aria-label");td.removeAttribute("role")}
  }
  this.updateTools();
 }



 multiRectangle(){if(!this.multiCells.size)throw Error("Select cells first.");let a={r:1048575,c:16383},b={r:0,c:0};for(const ref of this.multiCells){const p=parseRef(ref);a.r=Math.min(a.r,p.r);a.c=Math.min(a.c,p.c);b.r=Math.max(b.r,p.r);b.c=Math.max(b.c,p.c)}if((b.r-a.r+1)*(b.c-a.c+1)!==this.multiCells.size)throw Error("Merge & Center requires a continuous rectangular block of cells.");return {a,b}}
 clearSelectedContents(){this.flush();const targets=this.targets();if(!targets.length)return;if(targets.length>1&&!confirm("Clear contents of "+targets.length+" selected cells? Rows and columns will stay in place."))return;let n=0;for(const t of targets){if(!this.readCell(t.ref).locked&&this.writeCell(t.ref,"")){this.updateCell(t.ref);n++}}this.formula.value=this.readCell(this.selected).value;notice(n+(n===1?" cell":" cells")+" cleared")}
 beginRange(){this.clearMulti();this.rangeAnchor=parseRef(this.selected);this.updateTools()}
 pickRange(a,b){if(!a||!b)return;this.flush();const lo={r:Math.min(a.r,b.r),c:Math.min(a.c,b.c)},hi={r:Math.max(a.r,b.r),c:Math.max(a.c,b.c)};if((hi.r-lo.r+1)*(hi.c-lo.c+1)>5000){notice("Select at most 5,000 cells");return}this.multiMode=false;this.multiCells.clear();this.headerSelection=null;this.range={a:lo,b:hi};this.selected=this.pointString(lo);this.rangeAnchor=null;this.revealSelection()}
 mergeContainer(){const d=this.sheetDoc,root=d.documentElement;let m=first(root,"mergeCells");if(!m){m=create(d,SS,"mergeCells",{count:0});const after=["phoneticPr","conditionalFormatting","dataValidations","hyperlinks","printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst"];root.insertBefore(m,Array.from(root.children).find(n=>after.includes(n.localName))||null)}return m}
 overlaps(a,b,c,d){return a.r<=d.r&&b.r>=c.r&&a.c<=d.c&&b.c>=c.c}
 mergeCenter(){try{this.flush();if(first(this.sheetDoc.documentElement,"sheetProtection"))throw Error("Sheet is protected.");if(this.headerSelection)throw Error("Select a cell range, not entire rows or columns.");const rect=this.multiMode||this.multiCells.size?this.multiRectangle():null;const a=rect?.a||this.range?.a||parseRef(this.selected),b=rect?.b||this.range?.b||a;if(!a||!b||a.r===b.r&&a.c===b.c){const existing=this.merges.find(m=>this.overlaps(a,b,m.a,m.b));if(existing){this.alignCells("horizontal","center");return}throw Error("Select two or more cells using the range box or Pick range.")}if(b.r-a.r>=90||b.c-a.c>=40)throw Error("Merge a range of at most 90 rows and 40 columns.");const conflicts=this.merges.filter(m=>this.overlaps(a,b,m.a,m.b));if(conflicts.length){if(conflicts.length===1&&this.pointString(conflicts[0].a)===this.pointString(a)&&this.pointString(conflicts[0].b)===this.pointString(b)){this.selected=this.pointString(a);this.alignCells("horizontal","center");return}throw Error("Unmerge overlapping merged cells first.")}if(!this.styles||!this.styleXf(this.pointString(a)))throw Error("Workbook has no supported style table.");const populated=[];for(let r=a.r;r<=b.r;r++)for(let c=a.c;c<=b.c;c++){const ref=this.pointString({r,c}),cell=this.cellMap.get(ref);if(this.readCell(ref).locked)throw Error("Selection includes protected or array formula cells.");if(r===a.r&&c===a.c)continue;if(first(cell,"f"))throw Error("Merge would remove a formula. Clear it first if intended.");if(this.readCell(ref).value!=="")populated.push(cell)}if(populated.length&&!confirm("Merging keeps only the upper-left cell value. Discard the other "+populated.length+" value(s)?"))return;const anchor=this.pointString(a);if(!this.setFormat(anchor,xf=>{let align=first(xf,"alignment");if(!align){align=this.alignment(xf)?.cloneNode(true)||create(this.styles,SS,"alignment");xf.insertBefore(align,first(xf,"protection")||first(xf,"extLst")||null)}align.setAttribute("horizontal","center");xf.setAttribute("applyAlignment","1")}))throw Error("Cannot format the selected cell.");for(const cell of populated){for(const x of Array.from(cell.children))if(["f","v","is"].includes(x.localName))x.remove();cell.removeAttribute("t")}const m=this.mergeContainer();m.append(create(this.sheetDoc,SS,"mergeCell",{ref:anchor+":"+this.pointString(b)}));m.setAttribute("count",children(m,"mergeCell").length);const dimension=first(this.sheetDoc.documentElement,"dimension");if(dimension){const [x,y0]=attr(dimension,"ref").split(":").map(parseRef),y=y0||x;if(x&&y)dimension.setAttribute("ref",this.pointString({r:Math.min(x.r,a.r),c:Math.min(x.c,a.c)})+":"+this.pointString({r:Math.max(y.r,b.r),c:Math.max(y.c,b.c)}))}this.mark(this.sheet.path,this.sheetDoc);if(populated.length)this.recalculate();this.refreshStructure();if(this.multiMode||this.multiCells.size){this.multiCells.clear();this.multiCells.add(anchor)}this.range={a,b};this.selected=anchor;this.rowStart=Math.min(this.rowStart,a.r);this.colStart=Math.min(this.colStart,a.c);if(a.r>=this.rowStart+this.visibleRows())this.rowStart=a.r;if(a.c>=this.colStart+this.visibleCols())this.colStart=a.c;this.keepScroll=true;try{this.renderSheet()}finally{this.keepScroll=false}notice("Cells merged and centered")}catch(e){notice(e.message)}}
 unmergeCells(){try{this.flush();if(first(this.sheetDoc.documentElement,"sheetProtection"))throw Error("Sheet is protected.");const a=this.range?.a||parseRef(this.selected),b=this.range?.b||a,m=first(this.sheetDoc.documentElement,"mergeCells");if(!a||!b||!m)throw Error("Select a merged cell first.");const remove=children(m,"mergeCell").filter(n=>{const [x,y0]=attr(n,"ref").split(":").map(parseRef),y=y0||x;if(!x||!y)return false;if(this.multiMode||this.multiCells.size)return Array.from(this.multiCells).some(ref=>{const p=parseRef(ref);return this.overlaps(p,p,x,y)});return this.overlaps(a,b,x,y)});if(!remove.length)throw Error("No merged cells in the selection.");for(const n of remove)n.remove();const count=children(m,"mergeCell").length;if(count)m.setAttribute("count",count);else m.remove();this.mark(this.sheet.path,this.sheetDoc);this.refreshStructure();this.keepScroll=true;try{this.renderSheet()}finally{this.keepScroll=false}notice("Cells unmerged")}catch(e){notice(e.message)}}
 // The same labelled controls work with touch, a keyboard or a screen reader.
 tool(label,icon,fn){
  const paths={
   rows:"M3 4h18v16H3z M3 9h18M3 15h18M7 12h10",
   columns:"M3 4h18v16H3z M9 4v16M15 4v16M12 8v8",
   above:"M3 14h18v6H3z M12 11V3M8 7h8",
   below:"M3 4h18v6H3z M12 13v8M8 17h8",
   before:"M14 3h6v18h-6z M11 12H3M7 8v8",
   after:"M4 3h6v18H4z M13 12h8M17 8v8",
   clear:"m3 14 11-11 7 7-11 11H8z M9 8l7 7M10 21h11",
   trash:"M3 6h18M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7M14 10v7",
   symbols:"M4 9h16M12 3v12M4 20h16",
   pick:"M3 3h5M3 3v5M3 16v5h5M16 3h5v5M21 16v5h-5M8 12h8m-4-4v8",
   merge:"M3 4h18v16H3z M2 12h7L6 9M9 12l-3 3M22 12h-7l3-3M15 12l3 3",
   unmerge:"M3 4h18v16H3z M12 4v16M6 12h3M15 12h3",
   left:"M3 5h18M3 10h11M3 15h18M3 20h11",
   center:"M3 5h18M7 10h10M3 15h18M7 20h10",
   right:"M3 5h18M10 10h11M3 15h18M10 20h11",
   top:"M3 4h18M12 21V8m-4 4 4-4 4 4",
   middle:"M3 12h18M12 2v6L9 5M12 8l3-3M12 22v-6l-3 3M12 16l3 3",
   bottom:"M3 20h18M12 3v13m-4-4 4 4 4-4",
   text:"M4 8V4h16v4M12 4v16M8 20h8",
   previous:"M15 5l-7 7 7 7",next:"M9 5l7 7-7 7",
  };
  const button=btn("","office-tool"+(icon==="trash"?" office-danger":""),fn);
  const svg=document.createElementNS("http://www.w3.org/2000/svg","svg");
  svg.setAttribute("viewBox","0 0 24 24");svg.setAttribute("aria-hidden","true");
  svg.append(create(document,svg.namespaceURI,"path",{d:paths[icon]}));
  button.append(svg,el("span","",label));
  return button;
 }
 ribbon(groups,extra){
  const bar=el("div","office-ribbon"),tabs=el("div","office-tools-tabs");
  tabs.setAttribute("role","group");tabs.setAttribute("aria-label","Ribbon");
  bar.append(tabs);
  const buttons=new Map();
  this.showTools=active=>{
   for(const [name,panel] of Object.entries(groups)){
    panel.hidden=name!==active;
    buttons.get(name).setAttribute("aria-pressed",String(!panel.hidden));
   }
  };
  for(const [name,panel] of Object.entries(groups)){
   const b=btn(name,"office-tools-tab",()=>this.showTools(name));
   buttons.set(name,b);tabs.append(b);
   panel.classList.add("office-panel");
   panel.setAttribute("role","group");panel.setAttribute("aria-label",name+" tools");
   bar.append(panel);
  }
  if(extra)tabs.append(extra);
  this.showTools(Object.keys(groups)[0]);
  this.root.append(bar);
 }
 toolRow(...items){
  const row=el("div","office-tool-row");
  row.style.setProperty("--items",items.length);
  row.append(...items);
  return row;
 }
 formatRibbon(){
  const tool=(...args)=>this.tool(...args);
  this.selectToggle=btn("Select","office-select-toggle",()=>this.toggleMulti());
  this.selectToggle.setAttribute("aria-pressed","false");
  const edit=el("div");
  this.symbolButton=tool("Symbols","symbols",()=>this.symbolMenu());
  this.clearButton=tool("Clear contents","clear",()=>this.clearSelectedContents());
  this.rowButton=tool("Rows","rows",()=>this.headerMenu("r"));
  this.columnButton=tool("Columns","columns",()=>this.headerMenu("c"));
  this.cellTools=this.toolRow(this.rowButton,this.columnButton,this.clearButton,this.symbolButton);
  this.axisTools=el("div");
  edit.append(this.cellTools,this.axisTools);
  this.selectionBar=el("div","office-selection");
  this.selectionCount=el("strong","office-selection-count");
  this.selectionCount.setAttribute("role","status");
  this.selectionBar.append(this.selectionCount,btn("Clear selection","",()=>this.clearMulti()));

  const range=el("div"),entry=el("div","office-range-entry");
  this.rangeInput=el("input","office-range");
  this.rangeInput.placeholder="A1:D5";this.rangeInput.autocapitalize="characters";
  this.rangeInput.setAttribute("aria-label","Formatting range");
  const applyRange=()=>{
   const [a,b=a,...rest]=this.rangeInput.value.split(":").map(parseRef);
   if(!a||!b||rest.length){notice("Enter a range like A1:D5");return}
   this.pickRange(a,b);
  };
  this.rangeInput.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();applyRange()}};
  entry.append(this.rangeInput,btn("Apply range","",applyRange),btn("Pick range","",()=>this.beginRange()));
  this.mergeButton=tool("Merge & Center","merge",()=>this.mergeCenter());
  this.unmergeButton=tool("Unmerge","unmerge",()=>this.unmergeCells());
  range.append(entry,this.toolRow(this.mergeButton,this.unmergeButton));

  const format=el("div");
  const select=(name,options)=>{
   const s=el("select");s.setAttribute("aria-label",name);
   for(const [v,label] of options)s.append(new Option(label,v));
   return s;
  };
  this.borderStyle=select("Border line style",[["thin","Thin"],["medium","Medium"],["thick","Thick"],["double","Double"],["dashed","Dashed"],["dotted","Dotted"]]);
  this.borderColor=el("input");this.borderColor.type="color";this.borderColor.value="#20262e";
  this.borderColor.setAttribute("aria-label","Border color");
  const borders=select("Apply borders",[["","Borders"],["all","All borders"],["outside","Outside borders"],["top","Top border"],["bottom","Bottom border"],["left","Left border"],["right","Right border"],["none","No borders"]]);
  borders.onchange=()=>{const v=borders.value;borders.value="";if(v)this.borderMenu(v)};
  const aligns=["left","center","right","top","middle","bottom"].map((key,i)=>
   tool(key[0].toUpperCase()+key.slice(1),key,()=>this.alignCells(i<3?"horizontal":"vertical",key==="middle"?"center":key)));
  const borderRow=el("div","office-borders");
  borderRow.append(borders,this.borderStyle,this.borderColor);
  format.append(this.toolRow(...aligns),borderRow);

  const view=el("div");
  this.pageButtons=[
   tool("Rows up","top",()=>this.page(-this.visibleRows(),0)),
   tool("Rows down","bottom",()=>this.page(this.visibleRows(),0)),
   tool("Cols left","previous",()=>this.page(0,-this.visibleCols())),
   tool("Cols right","next",()=>this.page(0,this.visibleCols()))
  ];
  view.append(this.toolRow(...this.pageButtons),this.zoomBar());
  this.ribbon({Edit:edit,Range:range,Format:format,View:view},this.selectToggle);
 }
 // Committing a cell can run during the tap on Select. Keep the rest of
 // the ribbon stable until that tap has been delivered.
 updateSymbolButton(){
  const cell=this.readCell(this.selected);
  this.symbolButton.disabled=!!(this.multiMode||this.multiCells.size||this.range||cell.locked||cell.value.startsWith("="));
 }
 updateTools(){
  const h=this.headerSelection,multi=this.multiCells.size,active=this.multiMode||multi;
  const protectedSheet=!!first(this.sheetDoc.documentElement,"sheetProtection");
  const none=this.multiMode&&!multi&&!h;
  this.selectToggle.setAttribute("aria-pressed",String(this.multiMode));
  const toggleLabel=this.multiMode?"Done":"Select";
  if(this.selectToggle.textContent!==toggleLabel)this.selectToggle.textContent=toggleLabel;
  this.cellTools.hidden=!!h;this.axisTools.hidden=!h;
  this.formulaBar.hidden=!!(h||active||this.rangeAnchor||this.range);
  this.selectionBar.hidden=!this.formulaBar.hidden;
  this.rowButton.disabled=this.columnButton.disabled=!!none||protectedSheet;
  const cell=this.readCell(this.selected);
  this.updateSymbolButton();
  this.clearButton.disabled=!!none||protectedSheet;
  this.mergeButton.disabled=this.unmergeButton.disabled=!!(none||h||protectedSheet);
  this.formula.readOnly=cell.locked||this.formulaBar.hidden;
  this.pageButtons[0].disabled=this.rowStart===0;
  this.pageButtons[1].disabled=this.rowStart+this.visibleRows()>=1048576;
  this.pageButtons[2].disabled=this.colStart===0;
  this.pageButtons[3].disabled=this.colStart+this.visibleCols()>=16384;
  const rangeText=this.range?this.pointString(this.range.a)+":"+this.pointString(this.range.b):this.selected;
  this.rangeInput.value=h||active?"":rangeText;
  if(h){
   const row=h.axis==="r",count=h.indices?.size??h.hi-h.lo+1;
   const noun=row?"row":"column",plural=noun+(count>1?"s":"");
   const label=i=>row?String(i+1):colName(i);
   this.selectionCount.textContent=count===1?(row?"Row ":"Column ")+label(h.lo):count+" "+plural+" selected";
   const before=this.tool(row?"Insert above":"Insert left",row?"above":"before",()=>this.insertAxis(h.axis,h.lo,count));
   const after=this.tool(row?"Insert below":"Insert right",row?"below":"after",()=>this.insertAxis(h.axis,h.hi+1,count));
   const more=this.tool(count===h.hi-h.lo+1?"Size & more":"More",row?"rows":"columns",()=>this.headerMenu(h.axis));
   const remove=this.tool("Delete "+plural,"trash",()=>this.deleteSelected(h.axis));
   before.disabled=after.disabled=protectedSheet||count!==h.hi-h.lo+1||count>500;
   remove.disabled=more.disabled=protectedSheet;
   this.axisTools.replaceChildren(this.toolRow(before,after,more,remove));
  }else{
   this.selectionCount.textContent=this.rangeAnchor?"Tap the last cell from "+this.selected:
    none?"Tap cells or headers":multi?multi+" cell"+(multi===1?"":"s")+" selected":rangeText;
  }
 }

 symbolMenu(){this.flush();const symbols=[["⌀","Diameter"],["±","Plus / minus"],["°","Degree"],["⏤","Straightness"],["⏥","Flatness"],["○","Circularity"],["⌭","Cylindricity"],["⌒","Line profile"],["⌓","Surface profile"],["∥","Parallelism"],["⟂","Perpendicularity"],["∠","Angularity"],["⌖","Position"],["◎","Concentricity (legacy)"],["⌯","Symmetry (legacy)"],["↗","Circular runout"],["⌰","Total runout"],["Ⓜ","Maximum material condition"],["Ⓛ","Least material condition"],["Ⓢ","Regardless of feature size (legacy)"],["Ⓟ","Projected tolerance zone"],["Ⓣ","Tangent plane"],["⌴","Counterbore"],["⌵","Countersink"],["↧","Depth"],["µ","Micrometre"],["×","Multiply"],["≤","Less than or equal"],["≥","Greater than or equal"],["✓","Check"],["□","Square"]];const dialog=el("dialog","office-symbol-dialog");dialog.style.zIndex="200";const title=el("h2","","Metrology symbols");const subtitle=el("p","","Unicode GD&T · Noto Sans Symbols / Symbols 2 · Select a symbol to insert.");const grid=el("div","office-symbol-grid");const insert=s=>{if(this.isExcel){const ref=this.selected,cell=this.readCell(ref);if(cell.locked){notice("Cell is read only");return}if(cell.value.startsWith("=")){notice("Select a text cell before inserting a symbol");return}if(this.writeCell(ref,cell.value+s)){this.updateCell(ref);this.formula.value=this.readCell(ref).value;const input=this.cellInputs.get(ref);if(input)input.style.fontFamily='"Noto Sans Symbols 2","Noto Sans Symbols",sans-serif'}}else{const shape=this.selectedShape,t=descendants(first(shape,"txBody"),"t").find(n=>n.parentElement?.localName==="r");if(!t){notice("Select a text object or add a text box first");return}t.textContent+=s;t.setAttributeNS(XML,"xml:space","preserve");this.mark(this.slidePath,this.slideDocument);this.drawInspector();this.drawSlideList();this.drawSlide().catch(e=>notice(e.message))}dialog.close()};for(const [s,name] of symbols){const b=btn("","office-symbol-tile",()=>insert(s));b.title=name;b.setAttribute("aria-label",name);b.append(el("strong","",s),el("small","",name));grid.append(b)}dialog.append(title,subtitle,grid,btn("Close","button",()=>dialog.close()));dialog.addEventListener("close",()=>dialog.remove());document.body.append(dialog);dialog.showModal()}
 renderSheet(){this.arrayRanges=descendants(this.sheetData,"f").filter(f=>["array","dataTable"].includes(attr(f,"t"))).map(f=>{const [a,b]=attr(f,"ref").split(":").map(parseRef);return {a,b:b||a}}).filter(x=>x.a&&x.b);const table=el("table","office-sheet"),thead=el("thead"),head=el("tr");let rows=this.visibleRows(),cols=this.visibleCols();for(const m of this.merges){if(m.a.r>=this.rowStart&&m.a.r<this.rowStart+rows&&m.a.c>=this.colStart&&m.a.c<this.colStart+cols){rows=Math.min(110,Math.max(rows,m.b.r-this.rowStart+1));cols=Math.min(65,Math.max(cols,m.b.c-this.colStart+1))}}head.append(el("th","","#"));for(let c=this.colStart;c<this.colStart+cols&&c<16384;c++){const th=this.makeHeader("c",c);th.style.width=th.style.minWidth=th.style.maxWidth=this.columnWidth(c)+"px";head.append(th)}thead.append(head);table.append(thead);const body=el("tbody");this.cellInputs=new Map();for(let r=this.rowStart;r<this.rowStart+rows&&r<1048576;r++){const tr=el("tr"),rh=this.makeHeader("r",r);rh.style.height=this.rowHeight(r)+"px";tr.append(rh);for(let c=this.colStart;c<this.colStart+cols&&c<16384;c++){const full=this.merges.find(m=>r>=m.a.r&&r<=m.b.r&&c>=m.a.c&&c<=m.b.c&&m.a.r>=this.rowStart&&m.a.c>=this.colStart&&m.b.r<this.rowStart+rows&&m.b.c<this.colStart+cols);if(full&&(r!==full.a.r||c!==full.a.c))continue;const ref=colName(c)+(r+1),td=el("td"),input=el("input");if(full){td.colSpan=full.b.c-c+1;td.rowSpan=full.b.r-r+1}input.setAttribute("aria-label",ref);input.autocomplete="off";input.spellcheck=false;const cell=this.readCell(ref);input.value=cell.value;input.readOnly=cell.locked;this.paintCell(ref,td,input,full);if(full){const w=Array.from({length:full.b.c-c+1},(_,i)=>this.columnWidth(c+i)).reduce((a,b)=>a+b,0);td.style.width=w+"px";td.style.minWidth=w+"px";td.style.height=Array.from({length:full.b.r-r+1},(_,i)=>this.rowHeight(r+i)).reduce((a,b)=>a+b,0)+"px"}
  // WebKit dispatches a compatibility click after touch. Commit a picked
  // range on that click so it cannot focus a cell in a newly rebuilt grid.
  td.dataset.cellRef=ref;
  td.onmousedown=e=>{if(this.rangeAnchor||e.shiftKey)e.preventDefault()};
  td.onclick=e=>{
   if(this.multiMode){e.preventDefault();this.toggleCell(ref)}
   else if(this.rangeAnchor||e.shiftKey){
    e.preventDefault();
    this.pickRange(this.rangeAnchor||parseRef(this.selected),parseRef(ref));
   }else if(e.target===td)input.focus();
  };
  td.onkeydown=e=>{
   if(this.multiMode&&(e.key===" "||e.key==="Enter")){e.preventDefault();this.toggleCell(ref)}
  };
  input.onfocus=()=>{if(!this.multiMode&&!this.rangeAnchor)this.selectCell(ref)};
  input.onchange=()=>{if(this.writeCell(ref,input.value)){this.formula.value=this.readCell(ref).value}else input.value=this.readCell(ref).value};input.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();input.blur();this.cellInputs.get(colName(c)+(r+2))?.focus()}};td.append(input);tr.append(td);this.cellInputs.set(ref,input)}body.append(tr)}table.append(body);this.sheetScroll.replaceChildren(table);this.selectCell(this.selected,true);if(!this.keepScroll){this.sheetScroll.scrollTop=0;this.sheetScroll.scrollLeft=0}}
 async presentation(){
 this.presPath="ppt/presentation.xml";const doc=await readXml(this.zip,this.presPath);const rels=await relations(this.zip,this.presPath);this.slides=descendants(first(doc.documentElement,"sldIdLst"),"sldId").map((s,i)=>({path:rels.get(rid(s)),index:i})).filter(s=>s.path&&this.zip.file(s.path));if(!this.slides.length)throw Error("No slides found.");const sz=first(doc.documentElement,"sldSz");this.slideW=num(sz,"cx",9144000)||9144000;this.slideH=num(sz,"cy",5143500)||5143500;this.slideDocs=new Map();this.slideRels=new Map();this.imageCache=new Map();this.slideIndex=0;this.selectedShape=null;this.init();
 this.root.classList.add("office-powerpoint");
 this.prev=this.tool("Previous","previous",()=>this.switchSlide(this.slideIndex-1).catch(e=>notice(e.message)));
 this.next=this.tool("Next","next",()=>this.switchSlide(this.slideIndex+1).catch(e=>notice(e.message)));
 this.deleteObject=this.tool("Delete object","trash",()=>this.deleteShape());
 this.textSymbols=this.tool("Symbols","symbols",()=>this.symbolMenu());
 this.textAlign=["Left","Center","Right"].map((label,i)=>
  this.tool(label,label.toLowerCase(),()=>this.alignShape(["l","ctr","r"][i])));
 const slide=this.toolRow(this.prev,this.next,this.tool("Text box","text",()=>this.addText()),this.deleteObject);
 const text=this.toolRow(...this.textAlign,this.textSymbols);
 this.ribbon({Slide:slide,Text:text,View:this.zoomBar()});
 const layout=el("div","office-ppt-layout");
 this.slideList=el("div","office-slides");
 this.stage=el("div","office-stage");
 this.inspector=el("div","office-inspector");
 layout.append(this.slideList,this.documentViewport(this.stage),this.inspector);
 this.root.append(layout);
 this.status("Presentation editor");
 // Opening a ribbon panel can change the available height without changing
 // the fitted slide. Keep the current canvas and selection in that case.
 this.observer=new ResizeObserver(()=>{
  if(this.slideFitScale()!==this.renderedScale)this.drawSlide().catch(e=>notice(e.message));
 });
 this.observer.observe(this.viewport);
 this.cleanup.push(()=>this.observer.disconnect());
 await this.switchSlide(0);
 }
 slideFitScale(){
  const width=Math.max(100,this.viewport.clientWidth-28);
  const height=Math.max(90,this.viewport.clientHeight-28);
  return Math.min(width/this.slideW,height/this.slideH);
 }
 async slideDoc(i){const path=this.slides[i].path;if(!this.slideDocs.has(path))this.slideDocs.set(path,await readXml(this.zip,path));return this.slideDocs.get(path)}
 async switchSlide(i){if(i<0||i>=this.slides.length)return;this.flush();const token=(this.slideToken||0)+1;this.slideToken=token;const d=await this.slideDoc(i);const path=this.slides[i].path;const rel=this.slideRels.get(path)||await relations(this.zip,path);if(token!==this.slideToken)return;this.slideRels.set(path,rel);this.slideIndex=i;this.slidePath=path;this.slideDocument=d;this.slideTree=descendants(d,"spTree")[0];if(!this.slideTree)throw Error("Unsupported slide structure.");this.selectedShape=null;this.showTools("Slide");this.prev.disabled=i===0;this.next.disabled=i===this.slides.length-1;await this.drawSlide();this.drawInspector();await this.drawSlideList()}
 shapes(){return Array.from(this.slideTree?.children||[]).filter(n=>["sp","pic","cxnSp","graphicFrame","grpSp"].includes(n.localName))}
 transform(shape){return first(first(shape,"spPr"),"xfrm")||first(shape,"xfrm")||first(first(shape,"grpSpPr"),"xfrm")}
 geometry(shape,i){const x=this.transform(shape),off=first(x,"off"),ext=first(x,"ext");return {x:num(off,"x",this.slideW*.1),y:num(off,"y",this.slideH*(.1+(i%5)*.16)),w:num(ext,"cx",this.slideW*.8)||this.slideW*.8,h:num(ext,"cy",this.slideH*.14)||this.slideH*.14,rot:num(x,"rot")/60000,actual:!!(off&&ext)}}
 async drawSlideList(){const token=this.slideToken;const list=[];for(let i=0;i<this.slides.length;i++){let title="Slide "+(i+1);const d=this.slideDocs.get(this.slides[i].path);if(d){const t=descendants(d,"sp").map(s=>textOf(first(s,"txBody"))).find(Boolean);if(t)title=t.slice(0,65)}const b=btn("","office-slide-button"+(i===this.slideIndex?" selected":""),()=>this.switchSlide(i).catch(e=>notice(e.message)));b.append(el("div","office-slide-preview",title),el("small","","Slide "+(i+1)));list.push(b)}if(token===this.slideToken){this.slideList.replaceChildren(...list);list[this.slideIndex]?.scrollIntoView({inline:"nearest",block:"nearest"})}}
 async imageFor(shape){const blip=descendants(shape,"blip")[0];const id=blip?.getAttributeNS(R,"embed")||blip?.getAttribute("r:embed");const path=this.slideRels.get(this.slidePath)?.get(id);if(!path||!/\.(png|jpe?g|gif|webp|bmp)$/i.test(path))return null;if(!this.imageCache.has(path)){const f=this.zip.file(path);if(!f||f._data?.uncompressedSize>30*1024*1024)return null;const bytes=await f.async("uint8array"),ext=path.split(".").pop().toLowerCase();const mime="image/"+(ext==="jpg"?"jpeg":ext);const url=URL.createObjectURL(new Blob([bytes],{type:mime}));this.urls.push(url);this.imageCache.set(path,url)}return this.imageCache.get(path)}
 color(node,fallback){const srgb=descendants(node,"srgbClr")[0];const value=attr(srgb,"val");return /^[0-9a-f]{6}$/i.test(value)?"#"+value:fallback}
 async drawSlide(){if(!this.slideTree||!this.stage)return;const drawToken=(this.drawToken||0)+1;this.drawToken=drawToken;const scale=this.slideFitScale();this.renderedScale=scale;const canvas=el("div","office-slide");canvas.style.width=this.slideW*scale+"px";canvas.style.height=this.slideH*scale+"px";canvas.setAttribute("aria-label","Slide canvas");const bg=descendants(first(this.slideDocument.documentElement,"cSld"),"bg")[0];if(bg)canvas.style.background=this.color(first(first(bg,"bgPr"),"solidFill"),"#fff");canvas.onclick=e=>{if(e.target===canvas){this.selectedShape=null;this.drawInspector();this.drawSlide().catch(()=>{})}};
 const shapes=this.shapes();for(let i=0;i<shapes.length;i++){const s=shapes[i],g=this.geometry(s,i),shape=el("div","office-shape"+(s===this.selectedShape?" selected":""));shape.style.left=g.x*scale+"px";shape.style.top=g.y*scale+"px";shape.style.width=Math.max(1,g.w*scale)+"px";shape.style.height=Math.max(1,g.h*scale)+"px";shape.style.transform="rotate("+g.rot+"deg)";shape.tabIndex=0;shape.setAttribute("role","button");shape.setAttribute("aria-label","Select object "+(i+1));const select=()=>{this.selectedShape=s;this.drawInspector();this.drawSlide().catch(e=>notice(e.message))};shape.onclick=e=>{e.stopPropagation();select()};shape.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();select()}};
 const props=first(s,"spPr");const fill=first(props,"solidFill"),line=first(props,"ln");if(fill)shape.style.background=this.color(fill,"#dbe6f0");if(line&&!first(line,"noFill"))shape.style.borderColor=this.color(first(line,"solidFill"),"#718699");const geom=first(props,"prstGeom");if(attr(geom,"prst")==="ellipse")shape.style.borderRadius="50%";
 if(s.localName==="pic"){const url=await this.imageFor(s);if(url){const im=el("img");im.src=url;im.alt="Slide image";shape.style.padding="0";if(!line)shape.style.border="0";shape.append(im)}else shape.textContent="Image (not previewable)"}
 else if(s.localName==="sp"){const tx=first(s,"txBody");for(const para of children(tx,"p")){const p=el("p");const pp=first(para,"pPr");const align=attr(pp,"algn");p.style.textAlign=align==="ctr"?"center":align==="r"?"right":"left";for(const run of Array.from(para.children)){if(run.localName==="br"){p.append(document.createElement("br"));continue}if(!["r","fld"].includes(run.localName))continue;const t=first(run,"t");if(!t)continue;const span=el("span","",t.textContent),rp=first(run,"rPr");const pt=num(rp,"sz",num(first(pp,"defRPr"),"sz",2400))/100;span.style.fontSize=Math.max(5,pt*12700*scale)+"px";if(attr(rp,"b")==="1")span.style.fontWeight="bold";if(attr(rp,"i")==="1")span.style.fontStyle="italic";span.style.color=this.color(first(rp,"solidFill"),"#25374a");p.append(span)}shape.append(p)}if(!tx&&!fill)shape.style.background="#d9e5f1"}
 else{shape.style.background="#edf2f7";shape.textContent=s.localName==="grpSp"?"Grouped objects":s.localName==="graphicFrame"?"Table / chart":"Line / connector";shape.style.fontSize="10px"}
 // Lay out numbered circles before scaling. A fixed padding or minimum font
 // is larger than the entire bubble on a phone and can hide both digits.
 if(attr(geom,"prst")==="ellipse"&&!g.rot&&/^\d+$/.test(shape.textContent)&&shape.querySelectorAll("span").length===1){
  const emu=9525,run=descendants(first(s,"txBody"),"r")[0];
  const pt=num(first(run,"rPr"),"sz",1300)/100;
  Object.assign(shape.style,{width:g.w/emu+"px",height:g.h/emu+"px",
   transformOrigin:"top left",transform:"scale("+scale*emu+")",
   padding:"0",borderWidth:num(line,"w",emu)/emu+"px",
   whiteSpace:"nowrap",fontSize:pt+"pt",lineHeight:"1"});
  shape.querySelector("span").style.fontSize="inherit";
 }
 canvas.append(shape)}if(drawToken===this.drawToken&&this.root.isConnected)this.stage.replaceChildren(canvas)}
 slideStatus(){
  const i=this.shapes().indexOf(this.selectedShape);
  this.status("Slide "+(this.slideIndex+1)+" of "+this.slides.length,i===-1?"Select an object to edit":"Object "+(i+1)+" selected");
 }
 drawInspector(){this.slideStatus();const panel=this.inspector;panel.replaceChildren(el("h3","","Object properties"));const s=this.selectedShape;
 this.deleteObject.disabled=!s;
 this.textSymbols.disabled=!descendants(first(s,"txBody"),"t").some(t=>t.parentElement?.localName==="r");
 const paragraphs=children(first(s,"txBody"),"p");
 this.textAlign.forEach((b,i)=>{
  b.disabled=!paragraphs.length;
  b.setAttribute("aria-pressed",String(!b.disabled&&paragraphs.every(p=>attr(first(p,"pPr"),"algn","l")===["l","ctr","r"][i])));
 });
 if(!s){panel.append(el("p","","Tap an object on the slide to edit its text or position. Use Text box to add text. This is a simplified preview."));return}const texts=descendants(first(s,"txBody"),"t").filter(t=>t.parentElement?.localName==="r");if(texts.length){panel.append(el("p","","Edit text runs individually to keep their original formatting."));texts.forEach((t,i)=>{const label=el("label","","Text "+(i+1)),input=el("textarea");input.value=t.textContent;input.setAttribute("aria-label","Text "+(i+1));input.onchange=()=>{if(t.textContent!==input.value){t.textContent=input.value;t.setAttributeNS(XML,"xml:space","preserve");this.mark(this.slidePath,this.slideDocument);this.drawSlide().catch(e=>notice(e.message));this.drawSlideList().catch(()=>{})}};panel.append(label,input)})}else panel.append(el("p","","No editable text in this object."));
 const x=this.transform(s),off=first(x,"off"),ext=first(x,"ext");if(off&&ext&&s.localName!=="grpSp"){const box=el("div","office-position");for(const [label,n,key,total] of [["X %",off,"x",this.slideW],["Y %",off,"y",this.slideH],["Width %",ext,"cx",this.slideW],["Height %",ext,"cy",this.slideH]]){const wrapper=el("div"),input=el("input");input.type="number";input.step=".5";input.value=(num(n,key)/total*100).toFixed(1);input.setAttribute("aria-label",label);input.onchange=()=>{const val=Number(input.value);if(input.value!==""&&Number.isFinite(val)&&(key==="cx"||key==="cy"?val>0:val>=-200)&&val<=300){n.setAttribute(key,String(Math.round(val*total/100)));this.mark(this.slidePath,this.slideDocument);this.drawSlide().catch(e=>notice(e.message))}else input.value=(num(n,key)/total*100).toFixed(1)};wrapper.append(el("label","",label),input);box.append(wrapper)}panel.append(box)}else panel.append(el("p","","Position is inherited or complex and cannot be edited here."))}
 addText(){if(!this.slideTree)return;this.flush();const d=this.slideDocument;const ids=descendants(d,"cNvPr").map(n=>num(n,"id"));const id=Math.max(0,...ids)+1;const s=create(d,P,"p:sp");const nv=create(d,P,"p:nvSpPr");nv.append(create(d,P,"p:cNvPr",{id,name:"Text Box "+id}),create(d,P,"p:cNvSpPr",{txBox:1}),create(d,P,"p:nvPr"));const props=create(d,P,"p:spPr"),x=create(d,A,"a:xfrm");x.append(create(d,A,"a:off",{x:Math.round(this.slideW*.15),y:Math.round(this.slideH*.25)}),create(d,A,"a:ext",{cx:Math.round(this.slideW*.55),cy:Math.round(this.slideH*.18)}));const geom=create(d,A,"a:prstGeom",{prst:"rect"});geom.append(create(d,A,"a:avLst"));props.append(x,geom,create(d,A,"a:noFill"));const tx=create(d,P,"p:txBody"),para=create(d,A,"a:p"),run=create(d,A,"a:r"),rp=create(d,A,"a:rPr",{lang:"en-US",sz:"2400"});run.append(rp,makeText(d,A,"a:t","New text"));para.append(run,create(d,A,"a:endParaRPr",{lang:"en-US"}));tx.append(create(d,A,"a:bodyPr",{wrap:"square"}),create(d,A,"a:lstStyle"),para);s.append(nv,props,tx);this.slideTree.insertBefore(s,first(this.slideTree,"extLst")||null);this.selectedShape=s;this.mark(this.slidePath,d);this.drawInspector();this.drawSlide().catch(e=>notice(e.message));this.drawSlideList().catch(()=>{})}
 alignShape(value){const tx=first(this.selectedShape,"txBody");if(!tx){notice("Select a text object first");return}this.flush();for(const p of children(tx,"p")){let pp=first(p,"pPr");if(!pp){pp=create(this.slideDocument,A,"a:pPr");p.insertBefore(pp,p.firstChild)}pp.setAttribute("algn",value)}this.mark(this.slidePath,this.slideDocument);this.drawInspector();this.drawSlide().catch(e=>notice(e.message))}
 deleteShape(){const s=this.selectedShape;if(!s){notice("Select an object first");return}if(!confirm("Remove the selected object from this slide?"))return;this.flush();s.remove();this.selectedShape=null;this.mark(this.slidePath,this.slideDocument);this.drawInspector();this.drawSlide().catch(e=>notice(e.message));this.drawSlideList().catch(()=>{})}
}
window.OfficeEditor={newDatasheet,supports:name=>excel.test(name)||ppt.test(name),open};
})();
