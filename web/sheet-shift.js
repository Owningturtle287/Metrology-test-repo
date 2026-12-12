/* Coordinate changes for whole rows/columns. Inputs and deletion runs are zero-based. */
(() => {
"use strict";
function colName(i){
 let s="";
 for(i++;i>0;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;
 return s;
}
function parseRef(value){
 const m=/^([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(value.trim());
 if(!m)return null;
 let c=0;
 for(const ch of m[1].toUpperCase())c=c*26+ch.charCodeAt(0)-64;
 const r=Number(m[2]);
 return c<=16384&&r<=1048576?{r:r-1,c:c-1}:null;
}
function runsFor(indices){
 const runs=[];
 for(const i of indices){
  const last=runs.at(-1);
  if(last&&last.start+last.count===i)last.count++;
  else runs.push({start:i,count:1});
 }
 return runs;
}

function plan(axis,runs,del,sheetName){
 const max=axis==="r"?1048576:16384;
 let end=0;
 for(const {start,count} of runs){
  if(!Number.isInteger(start)||!Number.isInteger(count)||count<1||start<end||start+count>max)
   throw Error("The requested change is outside the worksheet.");
  end=start+count;
 }
 // Each run describes original coordinates. Apply the highest positions first.
 const descending=runs.slice().reverse();
 function point(p){
  let i=p[axis];
  for(const {start,count} of descending){
   if(i<start)continue;
   if(del&&i<start+count)return null;
   i+=del?-count:count;
  }
  return {...p,[axis]:i};
 }
 function range(a,b){
  let lo=Math.min(a[axis],b[axis]),hi=Math.max(a[axis],b[axis]);
  for(const {start,count} of descending){
   if(hi<start)continue;
   if(!del){
    if(start<=lo)lo+=count;
    hi+=count;
   }else{
    if(lo>=start&&hi<start+count)return null;
    if(lo>=start)lo=Math.max(start,lo-count);
    hi=Math.max(start-1,hi-count);
   }
  }
  if(a[axis]>b[axis])[lo,hi]=[hi,lo];
  return [{...a,[axis]:lo},{...b,[axis]:hi}];
 }

 // Qualifiers bind to both ends of a range. Skip quoted strings and function
 // names (LOG10, for example), and preserve each endpoint's absolute markers.
 const token=/"(?:[^"]|"")*"|(?:#REF!)|(?<![\p{L}\p{N}_.])((?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?:\s*:\s*\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Z]{1,3}\s*:\s*\$?[A-Z]{1,3}|\$?[1-9]\d{0,6}\s*:\s*\$?[1-9]\d{0,6})(?![\p{L}\p{N}_.!])/giu;
 function formula(value,local=true){
  const plain=value.replace(/"(?:[^"]|"")*"/g,"").replace(/#REF!/gi,"");
  const unsupported=()=>{throw Error("This workbook uses a complex or external reference. Edit its structure in Excel to keep the links intact.")};
  if(/\[|\]|\b(?:INDIRECT|OFFSET)\s*\(/i.test(plain))unsupported();
  let qualifiers=0;
  const result=value.replace(token,(match,prefix,ref,offset)=>{
   if(!ref||value.slice(offset+match.length).trimStart().startsWith("("))return match;
   if(prefix){
    qualifiers+=(prefix.match(/!/g)||[]).length;
    if(prefix.includes(":")||value.slice(0,offset).trimEnd().endsWith(":"))unsupported();
    const name=prefix.slice(0,-1).replace(/^'|'$/g,"").replaceAll("''","'");
    if(name.toLowerCase()!==sheetName.toLowerCase())return match;
   }else if(!local)return match;
   const parts=ref.split(/\s*:\s*/);
   const kind=/^\$?[A-Z]+$/i.test(parts[0])?"c":/^\$?\d+$/.test(parts[0])?"r":null;
   if(kind&&kind!==axis)return match;
   const [a,b]=parts.map(s=>{
    const v=s.replaceAll("$","");
    return parseRef(kind==="c"?v+"1":kind==="r"?"A"+v:v);
   });
   if(!a||parts.length===2&&!b)return match;
   const moved=b?range(a,b):[point(a)];
   if(!moved||moved.some(p=>!p||p[axis]>=max))return "#REF!";
   return (prefix||"")+moved.map((p,i)=>{
    const old=parts[i],lead=old.startsWith("$")?"$":"";
    if(kind)return lead+(kind==="c"?colName(p.c):p.r+1);
    return lead+colName(p.c)+(/\$\d+$/.test(old)?"$":"")+(p.r+1);
   }).join(":");
  });
  if(qualifiers!==(plain.match(/!/g)||[]).length)unsupported();
  return result;
 }
 return {point,range,formula};
}
const api={plan,runsFor,colName,parseRef};
if(typeof module==="object")module.exports=api;
else window.SheetShift=api;
})();
