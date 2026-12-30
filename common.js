const DEFAULT_API=''; // mã triển khai Apps Script
const app=document.getElementById('app');
const h=(tag,props={},...kids)=>{const e=document.createElement(tag);Object.assign(e,props);e.append(...kids.filter(k=>k!=null&&k!==false));return e};
const btn=(t,f,c='')=>h('button',{textContent:t,onclick:f,className:c,type:'button'});
const pre=(t,c='')=>{const e=h('div',{textContent:t,className:c});e.style.whiteSpace='pre-line';return e};
const validApi=a=>/^[A-Za-z0-9_-]{20,}$/.test(a||'');
async function call(api,body){
  const r=await fetch(`https://script.google.com/macros/s/${api}/exec`,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(body)});
  const j=await r.json();if(!j.ok)throw new Error(j.error);return j.data}
function questions(a){const u=UNITS[a.unit-1];return [
  ...a.p1.map((k,i)=>({part:1,label:`Part 1 · Câu ${i+1}/${a.p1.length}`,q:u.p1[k].q,m:u.p1[k].m,limit:40})),
  {part:2,label:'Part 2 · Cue card',q:u.cue.join('\n'),m:u.p2m.join('\n\n'),limit:120},
  ...a.p3.map((k,i)=>({part:3,label:`Part 3 · Câu ${i+1}/${a.p3.length}`,q:u.p3[k].q,m:u.p3[k].m,limit:60}))]}
const DAYS=['Chủ nhật','thứ Hai','thứ Ba','thứ Tư','thứ Năm','thứ Sáu','thứ Bảy'];
const deadline=d=>new Date(d+'T12:00:00+07:00');
const dueText=d=>{const [y,m,day]=d.split('-');return `12:00 trưa ${DAYS[new Date(d+'T00:00:00Z').getUTCDay()]}, ${day}/${m}/${y}`};
const norm=n=>String(n).replace(/^'/,'').normalize('NFC').trim().replace(/\s+/g,' ').toLocaleLowerCase('vi');
