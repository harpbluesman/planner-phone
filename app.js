"use strict";
/* Planner for phone and tablet. No lessons or pupil data are stored in this repository: they live in one shared OneDrive folder.
   Reads planner-for-phone.json (written by the laptop planner, never changed here) and saves only this device's own changes-<id>.json. */
const CLIENT="ad5a5b16-65cd-490a-89bf-983b629006cb",AUTH="https://login.microsoftonline.com/consumers/oauth2/v2.0/",G="https://graph.microsoft.com/v1.0";
const SCOPE="openid profile offline_access Files.ReadWrite.All",COPY="planner-for-phone.json",CH_RX=/^changes-([a-z0-9]{4,20})\.json$/;
const HERE=location.origin+location.pathname.replace(/index\.html$/,"");
const $=s=>document.querySelector(s);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const ls={get(k){try{return JSON.parse(localStorage.getItem("pp."+k))}catch{return null}},set(k,v){localStorage.setItem("pp."+k,JSON.stringify(v))},del(k){localStorage.removeItem("pp."+k)}};
const pad=n=>String(n).padStart(2,"0"),iso=d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`,parse=s=>{const [y,m,d]=s.split("-").map(Number);return new Date(y,m-1,d)};
const addDays=(s,n)=>{const d=parse(s);d.setDate(d.getDate()+n);return iso(d)},today=()=>iso(new Date()),monday=s=>addDays(s,-((parse(s).getDay()+6)%7));
const WD=["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"],MO=["January","February","March","April","May","June","July","August","September","October","November","December"];
const dayName=s=>{const d=parse(s);return `${WD[d.getDay()]} ${d.getDate()} ${MO[d.getMonth()]}`},short=s=>{const d=parse(s);return `${WD[d.getDay()].slice(0,3)} ${d.getDate()} ${MO[d.getMonth()].slice(0,3)}`};
const hm=t=>{const d=t?new Date(t):new Date();return pad(d.getHours())+":"+pad(d.getMinutes())};
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b),rid=n=>[...crypto.getRandomValues(new Uint8Array(n))].map(x=>(x%36).toString(36)).join("");
/* gentle card colours whatever the class colour is: dark text always reads on them */
function tint(hex){const h=(/^#[0-9a-f]{6}$/i.test(hex||"")?hex:"#dfe3ec").slice(1),c=[0,2,4].map(i=>parseInt(h.slice(i,i+2),16));
  const lum=c=>{const [r,g,b]=c.map(v=>{v/=255;return v<=.03928?v/12.92:((v+.055)/1.055)**2.4});return .2126*r+.7152*g+.0722*b};
  let b=c,e=c;while(lum(b)<.62)b=b.map(v=>v+(255-v)*.12);while((lum(b)+.05)/(lum(e)+.05)<5)e=e.map(v=>v*.9);
  const s=x=>"#"+x.map(v=>pad16(Math.round(v))).join("");return `--b:${s(b)};--e:${s(e)}`}
const pad16=v=>v.toString(16).padStart(2,"0");

/* ---------- what this device remembers ---------- */
const dev=ls.get("dev")||(()=>{const d=rid(10);ls.set("dev",d);return d})();
let copy=ls.get("copy"),mine=ls.get("mine")||[],others=ls.get("others")||[],sent=ls.get("sent")||0,checked=ls.get("checked")||0;
let token=null,base=null,busy=null,again=false,problem="",needSign=false,toastT;
const UI={tab:"day",d:null,edit:null};
const seen=i=>{const s=copy?.seen?.[i.dev];return !!s&&(i.n<=s.n||(s.x||[]).includes(i.n))};
const waiting=()=>mine.filter(i=>i.n>sent).length;

/* laptop copy + every change it hasn't dealt with yet */
let V=null;
function view(){
  if(!copy)return V=null;
  const v={plans:structuredClone(copy.plans),tasks:structuredClone(copy.tasks),notes:{...copy.notes},cls:Object.fromEntries(copy.classes.map(c=>[c.id,c]))};
  for(const i of [...mine.map(i=>({...i,dev})),...others].filter(i=>!seen(i)&&(i.type==="task"||i.y===copy.year.id)).sort((a,b)=>a.at<b.at?-1:a.at>b.at?1:a.n-b.n)){
    if(i.type==="plan"){const p=v.plans[i.id]?.c===i.c?v.plans[i.id]:(v.plans[i.id]=blank(i.c));Object.assign(p,i.set)}
    else if(i.type==="day")v.notes[i.id]=i.set.remember;
    else{const t=v.tasks.find(t=>t.id===i.id);if(t)Object.assign(t,i.set);else if(i.isNew)v.tasks.push({id:i.id,text:"",due:"",done:false,...i.set})}}
  return V=v}
const blank=c=>({c,lesson:{code:"",title:""},notes:"",hw:"",due:"",practical:false,test:false});
const empty=p=>!p||!p.lesson?.title&&!p.notes&&!p.hw&&!p.practical&&!p.test&&!p.tracker&&!p.held;
const dayOf=d=>copy.days.find(x=>x[0]===d);
const teach=(d,dir)=>dir>0?copy.days.find(x=>x[0]>d)?.[0]:[...copy.days].reverse().find(x=>x[0]<d)?.[0];
function record(o){
  mine.push({n:(ls.get("n")||0)+1,at:new Date().toISOString(),y:copy.year.id,...o});ls.set("n",mine.at(-1).n);ls.set("mine",mine);view();draw();return sync()}

/* ---------- Microsoft sign-in ---------- */
const b64=a=>btoa(String.fromCharCode(...new Uint8Array(a))).replace(/\+/g,"-").replace(/\//g,"_").replace(/=+$/,""),utf=s=>new TextEncoder().encode(s);
class Sign extends Error{}
async function signIn(){
  const v=b64(crypto.getRandomValues(new Uint8Array(32))),st=b64(crypto.getRandomValues(new Uint8Array(32)));ls.set("go",{v,st,t:Date.now()});
  const q={client_id:CLIENT,response_type:"code",response_mode:"fragment",redirect_uri:HERE,scope:SCOPE,state:st,code_challenge:b64(await crypto.subtle.digest("SHA-256",utf(v))),code_challenge_method:"S256"};
  const who=ls.get("who");if(who)q.login_hint=who;else q.prompt="select_account";
  location.assign(AUTH+"authorize?"+new URLSearchParams(q))}
async function getToken(body){
  let r;try{r=await fetch(AUTH+"token",{method:"POST",body:new URLSearchParams({client_id:CLIENT,scope:SCOPE,...body})})}catch{throw new Error("offline")}
  const j=await r.json().catch(()=>({}));
  if(!r.ok){if(r.status>=500)throw new Error("Microsoft is not answering ("+r.status+")");ls.del("rt");token=null;throw new Sign(j.error_description||"Sign in again")}
  token={v:j.access_token,till:Date.now()+(j.expires_in||3600)*1000-120000};if(j.refresh_token)ls.set("rt",j.refresh_token);
  try{const c=JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(j.id_token.split(".")[1].replace(/-/g,"+").replace(/_/g,"/")),x=>x.charCodeAt(0))));if(c.preferred_username)ls.set("who",c.preferred_username)}catch{}}
async function auth(){if(token&&Date.now()<token.till)return;const rt=ls.get("rt");if(!rt)throw new Sign("Sign in to update");await getToken({grant_type:"refresh_token",refresh_token:rt})}
async function comeBack(){
  const q=new URLSearchParams(location.hash.slice(1));if(!q.has("code")&&!q.has("error"))return;history.replaceState(null,"",HERE);
  const k=ls.get("go");ls.del("go");
  try{if(!k||k.st!==q.get("state")||Date.now()-k.t>15*60e3)throw new Error("The sign-in ran out of time. Try again.");
    if(q.has("error"))throw new Error(q.get("error")==="access_denied"?"Microsoft says permission wasn't given. Try again and choose Accept.":q.get("error_description")||q.get("error"));
    await getToken({grant_type:"authorization_code",code:q.get("code"),redirect_uri:HERE,code_verifier:k.v})}
  catch(e){problem=e.message==="offline"?"No internet. Try again when you're connected.":e.message}}

/* ---------- OneDrive: one shared folder ---------- */
async function graph(what,url,opt={},missing){
  for(let n=0;;n++){
    await auth();let r;try{r=await fetch(url.startsWith("http")?url:G+url,{cache:"no-store",...opt,headers:{Authorization:"Bearer "+token.v,...opt.headers}})}catch{throw new Error("offline")}
    if(r.ok)return r.json();if(missing&&r.status===404)return null;
    if(r.status===401&&!n){token=null;continue}
    if((r.status===429||r.status>=500)&&n<2){await new Promise(z=>setTimeout(z,Math.min(+r.headers.get("retry-after")||2,10)*1000));continue}
    let c="";try{const j=await r.json();c=j.error?.message||j.error?.code||""}catch{}throw new Error(`Couldn't ${what} (${r.status} ${c})`)}}
async function openFolder(){
  if(base)return;const link=localStorage.getItem("ppLink");if(!link)throw new Error("Paste the folder link first.");
  const d=await graph("open the shared folder",`/shares/u!${b64(utf(link))}/driveItem`,{headers:{Prefer:"redeemSharingLink"}}),it=d.remoteItem||d,drive=it.parentReference?.driveId;
  if(!it.folder||!drive)throw new Error("That link isn't to a shared folder.");
  const me=await graph("check the account","/me/drive?$select=id",{},true);
  if(me?.id?.toLowerCase()===drive.toLowerCase()){ls.del("rt");ls.del("who");token=null;throw new Sign("That is your normal account. Sign in with the planner account.")}
  base=`/drives/${encodeURIComponent(drive)}/items/${encodeURIComponent(it.id)}`}
const getFile=async f=>{let r;try{r=await fetch(f["@microsoft.graph.downloadUrl"],{cache:"no-store"})}catch{throw new Error("offline")}if(!r.ok)throw new Error("Couldn't read "+f.name);return r.json()};
async function pass(){
  await auth();await openFolder();
  /* send first, so nothing typed here waits for a download */
  const push=async()=>{const keep=mine.filter(i=>!seen({...i,dev})),top=mine.at(-1)?.n||0;
    if(top>sent||keep.length<mine.length&&ls.get("filed")!==keep.length){
      await graph("save your changes",`${base}:/changes-${dev}.json:/content`,{method:"PUT",headers:{"Content-Type":"application/json"},body:JSON.stringify({kind:"planner-phone-changes",v:1,items:keep})});
      sent=Math.max(sent,top);ls.set("sent",sent);ls.set("filed",keep.length)}
    const gone=new Set(mine.filter(i=>i.n<=sent&&seen({...i,dev})).map(i=>i.n));mine=mine.filter(i=>!gone.has(i.n));ls.set("mine",mine)};
  await push();
  const files=[];let u=`${base}/children?$top=200`;while(u){const j=await graph("look in the shared folder",u);files.push(...j.value);u=j["@odata.nextLink"]}
  const f=files.find(x=>x.name===COPY),tag=f&&(f.cTag||f.eTag||f.lastModifiedDateTime);
  if(f&&(!copy||ls.get("tag")!==tag)){const c=await getFile(f);
    if(c.kind!=="planner-phone")throw new Error("The laptop's copy can't be read.");if(c.v!==1)throw new Error("The laptop planner is newer. Refresh this page.");
    copy=c;ls.set("copy",c);ls.set("tag",tag)}
  const o=[];for(const x of files){const m=x.name.match(CH_RX);if(!m||m[1]===dev)continue;try{const j=await getFile(x);if(j.kind==="planner-phone-changes"&&j.v===1)for(const i of j.items)o.push({...i,dev:m[1]})}catch(e){if(e.message==="offline")throw e}}
  others=o;ls.set("others",o);await push();
  if(!f&&!copy)throw new Error("The folder is open, but the laptop hasn't put your lessons in it yet. On the laptop: Setup, Phone and tablet, Choose phone folder.")}
function sync(){
  if(busy){again=true;return busy}
  return busy=(async()=>{status();
    do{again=false;try{await pass();problem="";needSign=false;checked=Date.now();ls.set("checked",checked)}
      catch(e){needSign=e instanceof Sign;problem=needSign&&!/normal account/.test(e.message)?"":e.message==="offline"?"offline":e.message;console.warn(e);again=false}}while(again);
    busy=null;view();draw()})()}

/* ---------- screens ---------- */
const wide=()=>matchMedia("(min-width:900px)").matches;
function status(){
  const el=$("#status"),n=waiting(),w=n?`${n} change${n===1?"":"s"} to send`:"";let c="",t;
  if(busy){c="wait";t=n?"Saving…":"Checking…"}
  else if(!localStorage.getItem("ppLink")){t="Not set up";c="wait"}
  else if(needSign||!ls.get("rt")){c=n?"bad":"wait";t=n?`Sign in to send ${n} change${n===1?"":"s"}`:"Sign in to update"}
  else if(problem){c="bad";t=problem==="offline"?(w?`No internet, ${w}`:"No internet"):w||"Problem: tap to see"}
  else t=checked&&iso(new Date(checked))===today()?"Saved to OneDrive "+hm(checked):"Up to date";
  el.className=c;el.lastElementChild.textContent=t}
$("#status").onclick=()=>{if(busy)return;if(!localStorage.getItem("ppLink"))return;if(needSign||!ls.get("rt"))return signIn();openMore()};
function toast(t){const el=$("#toast");el.textContent=t;el.hidden=false;clearTimeout(toastT);toastT=setTimeout(()=>el.hidden=true,4500)}
function draw(){
  status();const set=!copy;document.body.classList.toggle("setup",set);$("#tabs").hidden=set;$("#nav").hidden=set;$("#side").hidden=set;
  if(set)return drawStart();
  if(!UI.d)UI.d=dayOf(today())?today():teach(today(),1)||copy.days.at(-1)?.[0];
  const w=wide();if(w&&UI.tab!=="week")UI.tab="week";
  document.querySelectorAll("#tabs button").forEach(b=>b.setAttribute("aria-current",b.dataset.tab===UI.tab?"page":"false"));
  const T=UI.tab==="tasks",m=$("#main"),y=m.scrollTop,k=UI.tab+UI.d;
  $("#prev").style.visibility=$("#next").style.visibility=T?"hidden":"";
  /* never redraw a box while it is being typed in */
  const typing=document.activeElement?.closest?.("main");
  if(T){$("#h1").textContent="Tasks";$("#h2").textContent=`${V.tasks.filter(t=>!t.done).length} to do`;if(!typing)m.innerHTML=tasksHtml()}
  else if(UI.tab==="week")drawWeek(m);else drawDay(m);
  if(w&&!typing)$("#tasksSide").innerHTML=`<h2 style="font-size:19px">Tasks</h2>`+tasksHtml();
  m.scrollTop=m.dataset.k===k?y:0;m.dataset.k=k}
function drawStart(){
  const link=localStorage.getItem("ppLink");if(document.activeElement?.id==="link")return;
  $("#main").innerHTML=`<div class="start"><h2>${link&&ls.get("rt")?"Nearly there":"Set up this phone or tablet"}</h2>
    ${problem&&problem!=="offline"?`<p class="err">${esc(problem)}</p>`:problem?`<p class="err">No internet. Try again when you're connected.</p>`:""}
    <p>Your lessons come from the folder you shared with the planner account. You only do this once on each device.</p>
    <label class="lab">Link to the Planner phone folder<input class="in" id="link" type="url" autocomplete="off" placeholder="Paste the link here" value="${esc(link||"")}"></label>
    ${ls.get("rt")&&link?`<button class="btn big" data-do="retry" ${busy?"disabled":""}>${busy?"Checking…":"Check again"}</button><button class="btn big sec" data-do="signin">Sign in again</button>`:`<button class="btn big" data-do="signin">Sign in with the planner account</button>`}
    <p class="q">Use the planner account, not your normal one. This page can open only that account's files and the folder you shared with it. On a shared tablet, sign out when you finish.</p></div>`}
const clsOf=(d,p)=>V.cls[dayOf(d)?.[2]?.[p.id]];
const planOf=(d,p,c)=>{const x=V.plans[d+"|"+p.id];return x&&x.c===c.id?x:null};
const chips=(x,s)=>`<span class="chips">${x?.practical?`<span class="chip">${s?"Prac":"Practical"}</span>`:""}${x?.test?`<span class="chip">Test</span>`:""}${x?.tracker?`<span class="chip">${s?"Trk":"Tracker "+esc(x.tracker)}</span>`:""}${s&&x?.hw?`<span class="chip">HW</span>`:""}</span>`;
const HID="Hidden: it may name a pupil. See the laptop.";
function drawDay(m){
  const d=UI.d,D=dayOf(d),T=d===today(),now=hm();$("#h1").textContent=dayName(d);
  $("#h2").textContent=[T?"Today":d===teach(today(),1)?"Next school day":"",D?.[1]&&"Week "+D[1]].filter(Boolean).join(" · ");
  let h=(copy.events[d]||[]).map(e=>`<div class="info"><b>Event</b>${esc(e)}</div>`).join("")+(copy.extras[d]||[]).map(e=>`<div class="info"><b>Duty or meeting</b>${esc(e)}</div>`).join("");
  h+=copy.hidden[d]?`<div class="info"><b>Things to remember</b>${HID}</div>`:`<button class="info" data-day="${d}"><b>Things to remember</b>${V.notes[d]?esc(V.notes[d]):`<span class="q">Tap to add</span>`}</button>`;
  const cards=copy.periods.map(p=>{const c=clsOf(d,p),time=p.start?`<span>${esc(p.start)}</span>`:"";
    if(!c)return `<div class="card free"><span class="p"><b>${esc(p.label)}</b>${time}</span><span class="t">Free</span></div>`;
    const x=planOf(d,p,c),on=T&&p.start&&p.end&&now>=p.start&&now<p.end;
    return `<button class="card ${T&&p.end&&now>=p.end?"over":""}" style="${tint(c.colour)}" data-k="${esc(d+"|"+p.id)}"><span class="p"><b>${esc(p.label)}</b>${time}</span><span class="t"><span class="c">${esc(c.code)}${c.room?`<small>${esc(c.room)}</small>`:""}${on?`<span class="chip now">Now</span>`:""}</span>
      ${x?.held?.includes("lesson")?`<span class="s">Lesson: ${HID}</span>`:x?.lesson?.title?`<span class="n">${esc(x.lesson.title)}</span>`:""}
      ${x?.held?.includes("notes")?`<span class="s">Plan: ${HID}</span>`:x?.notes?`<span class="s">${esc(x.notes)}</span>`:""}
      ${x?.held?.includes("hw")?`<span class="s">Homework: ${HID}</span>`:x?.hw?`<span class="s"><b>Set:</b> ${esc(x.hw.split("\n")[0])}${x.due?` (due ${short(x.due)})`:""}</span>`:""}
      ${empty(x)?`<span class="go">${c.lesson?"Tap to plan":"Tap to add a note"}</span>`:""}${chips(x)}</span></button>`}).join("");
  m.innerHTML=h.replace(/^(.*)$/s,"$1")+cards}
function drawWeek(m){
  const mon=monday(UI.d),ds=[0,1,2,3,4].map(i=>addDays(mon,i)),L=ds.map(dayOf).find(Boolean)?.[1],a=parse(ds[0]),b=parse(ds[4]);
  $("#h1").textContent=a.getMonth()===b.getMonth()?`${a.getDate()} to ${b.getDate()} ${MO[b.getMonth()]}`:`${a.getDate()} ${MO[a.getMonth()].slice(0,3)} to ${b.getDate()} ${MO[b.getMonth()].slice(0,3)}`;
  $("#h2").textContent=[mon===monday(today())?"This week":"",L&&"Week "+L].filter(Boolean).join(" · ");
  m.innerHTML=`<div class="grid"><span></span>${ds.map(d=>`<button class="h ${d===today()?"on":""}" data-go="${d}" aria-label="${dayName(d)}" ${dayOf(d)?"":"disabled"}><span>${WD[parse(d).getDay()].slice(0,3)}</span><b>${parse(d).getDate()}</b></button>`).join("")}
    ${copy.periods.map(p=>`<span class="l">${esc(p.label)}</span>`+ds.map(d=>{const c=dayOf(d)&&clsOf(d,p);if(!c)return `<span class="cell"></span>`;const x=planOf(d,p,c),k=d+"|"+p.id,big=wide();
      return `<button class="cell ${UI.edit?.id===k?"sel":""}" style="${tint(c.colour)}" data-k="${esc(k)}" aria-label="${esc(c.code)}, ${dayName(d)}, ${esc(p.label)}"><b>${esc(c.code)}</b>${x?.lesson?.title?`<span class="n">${esc(big?x.lesson.title:x.lesson.code||x.lesson.title)}</span>`:x?.held?.includes("lesson")?`<span class="n">Hidden</span>`:""}${empty(x)&&c.lesson?`<span class="plus">+${big?" Plan this":""}</span>`:""}${chips(x,!big)}</button>`}).join("")).join("")}</div>${ds.some(dayOf)?"":`<p class="info">No lessons this week.</p>`}`}
function tasksHtml(){
  const t0=today(),L=[...V.tasks].sort((a,b)=>a.done-b.done||((a.due||"9999")<(b.due||"9999")?-1:(a.due||"9999")>(b.due||"9999")?1:0));
  return `<form class="add" data-form="task"><input class="in" name="t" aria-label="New task" placeholder="New task (no pupil names)" autocomplete="off" maxlength="300"><button class="btn">Add</button></form>
    ${L.map(t=>`<div class="task ${t.done?"done":""}"><button class="tick" role="checkbox" aria-checked="${t.done}" aria-label="Done: ${esc(t.text)}" data-tick="${esc(t.id)}"><i>${t.done?"✓":""}</i></button><button class="x" ${t.print?"disabled":`data-task="${esc(t.id)}"`}>${esc(t.text)}${t.due&&!t.done?`<small class="${t.due<=t0?"late":""}">${t.due<t0?"Overdue, ":t.due===t0?"Today, ":""}${short(t.due)}</small>`:""}</button></div>`).join("")||`<p class="q">Nothing to do.</p>`}`}

/* ---------- the full-screen lesson, task, day note and settings ---------- */
const X=`<button class="ib" data-do="close" aria-label="Close without saving"><svg width="22" height="22" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" aria-hidden="true"><path d="M5 5l10 10M15 5 5 15"/></svg></button>`;
function sheet(title,sub,style,body,foot){const s=$("#sheet");s.style.cssText=style||"";s.setAttribute("aria-label",title);s.innerHTML=`<header class="sh"><div><h2>${esc(title)}</h2><p>${esc(sub||"")}</p></div>${X}</header><div class="sb">${body}</div><div class="sf">${foot}</div>`;
  if(s.hidden){s.hidden=false;history.pushState({sheet:1},"")}s.querySelectorAll("textarea").forEach(grow)}
function shut(back){$("#sheet").hidden=true;UI.edit=null;if(back&&history.state?.sheet)history.back();draw()}
addEventListener("popstate",()=>{if($("#sheet").hidden)return;
  if(dirty()&&!confirmed()){history.pushState({sheet:1},"");return}shut()});
const dirty=()=>{const e=UI.edit;if(!e)return false;pull();return !same(e.draft,e.start)};
/* closing with unsaved changes takes a second tap */
function confirmed(){if(UI.edit.warned&&Date.now()-UI.edit.warned<4500)return true;UI.edit.warned=Date.now();toast("Not saved yet. Close again to throw your changes away.");return false}
const grow=t=>{t.style.height="auto";t.style.height=Math.min(Math.max(t.scrollHeight+2,72),320)+"px"};
function pull(){const e=UI.edit;if(!e||!e.draft)return;for(const f of ["notes","hw","due","text","remember"]){const el=$("#sheet").querySelector(`[name="${f}"]`);if(el)e.draft[f]=el.value.trim()}}
function openLesson(k){
  const [d,pid]=k.split("|"),p=copy.periods.find(q=>q.id===pid),c=clsOf(d,p);if(!c)return;
  const x=planOf(d,p,c)||blank(c.id),start={};for(const f of ["lesson","notes","hw","due","practical","test"])if(!x.held?.includes(f))start[f]=structuredClone(x[f]);
  UI.edit={type:"plan",id:k,c,d,p,start,draft:structuredClone(start),held:x.held||[],q:"",home:!!x.hw,tracker:x.tracker};drawLesson();if(wide())draw()}
function drawLesson(){
  const e=UI.edit,r=e.draft,h=f=>e.held.includes(f),hid=t=>`<p class="held"><b>${t}</b> is hidden here because it may name a pupil. Change it on the laptop.</p>`;
  const L=r.lesson,isL=e.c.lesson;let b="";
  if(h("lesson"))b+=hid("The lesson title");
  else if(L.title)b+=`<div class="pick"><span>${L.code&&L.title.startsWith(L.code)?`<b>${esc(L.code)}</b>${esc(L.title.slice(L.code.length))}`:esc(L.title)}</span><button data-do="change">Change</button></div>`;
  else b+=`<div class="lab"><label>Lesson<input class="in" name="q" autocomplete="off" value="${esc(e.q)}" placeholder="${isL?"Type a code or a word":"Type a title"}"></label></div><div id="opts" style="display:flex;flex-direction:column;gap:8px">${options()}</div>`;
  if(isL)b+=`<div class="tog"><button data-tog="practical" aria-pressed="${r.practical}">Practical</button><button data-tog="test" aria-pressed="${r.test}">Test</button>${h("hw")?"":`<button data-tog="home" aria-pressed="${e.home}">Homework</button>`}</div>`;
  if(e.tracker)b+=`<p class="q">Tracker ${esc(e.tracker)} is this lesson's starter.</p>`;
  b+=h("notes")?hid("The plan"):`<label>${isL?"Plan":"Notes"}<textarea class="in" name="notes" rows="3" maxlength="6000" placeholder="What you'll do (no pupil names)">${esc(r.notes)}</textarea></label>`;
  if(h("hw"))b+=hid("The homework");
  else if(e.home)b+=`<label>Homework to set<textarea class="in" name="hw" rows="2" maxlength="6000" placeholder="e.g. Worksheet P7.5">${esc(r.hw)}</textarea></label><label>Due<input class="in" type="date" name="due" value="${esc(r.due)}"></label>`;
  sheet(e.c.code,`${dayName(e.d)}, ${e.p.label}`,tint(e.c.colour),b,`<button class="btn big" data-do="save">Save lesson</button>`)}
function options(){
  const e=UI.edit,q=e.q.trim().toLowerCase(),L=copy.lib[e.c.course]||[];if(!L.length&&!q)return "";
  let l,head;
  if(q){l=L.filter(x=>x[0].toLowerCase().startsWith(q));l=l.concat(L.filter(x=>!l.includes(x)&&q.length>1&&(x[0]+" "+x[1]).toLowerCase().includes(q))).slice(0,8);head=l.length?"Matching lessons":""}
  else{const used=new Set(e.c.used);let last=null;for(const [k,p] of Object.entries(V.plans))if(p.c===e.c.id&&p.lesson?.code){used.add(p.lesson.code);if(k<e.id&&(!last||k>last[0]))last=[k,p.lesson.code]}
    /* carry on from the lesson before this one, then anything not taught yet */
    const i=last?L.findIndex(x=>x[0]===last[1]):-1;l=[...L.slice(i+1),...L.slice(0,i+1)].filter(x=>!used.has(x[0])).slice(0,4);head=l.length?`Next up for ${e.c.code}`:""}
  e.list=l;return (head?`<p class="q">${esc(head)}</p>`:"")+l.map((x,i)=>`<button class="opt" data-opt="${i}"><b>${esc(x[0])}</b> ${esc(x[1])}</button>`).join("")+(q?`<button class="opt" data-do="own">Use “${esc(e.q.trim())}” as the title</button>`:"")}
function pickLesson(x){const e=UI.edit;pull();e.draft.lesson={code:x[0],title:x[0]+" "+x[1]};e.draft.practical=!!x[2];const s=copy.std[x[0].toUpperCase().replace(/\s+/g," ")];if(s&&!e.held.includes("notes")&&!e.draft.notes)e.draft.notes=s;e.q="";drawLesson()}
function nextOf(e){for(const [d,,s] of copy.days)if(d>e.d&&Object.values(s).includes(e.c.id))return d;return ""}
function save(){
  const e=UI.edit;pull();const r=e.draft;
  if(e.type==="plan"){
    /* a title typed but not tapped still counts */
    if(r.lesson&&!r.lesson.title&&e.q.trim()){const q=e.q.trim(),x=(copy.lib[e.c.course]||[]).find(x=>x[0].toLowerCase()===q.toLowerCase());r.lesson=x?{code:x[0],title:x[0]+" "+x[1]}:{code:"",title:q}}
    if("hw" in r){if(!e.home)r.hw="";if(!r.hw)r.due=""}}
  if(e.type==="task"&&!r.text)return toast("Type the task first");
  const set={},was={};for(const f in r)if(!same(r[f],e.start[f])||f==="practical"&&r.lesson&&!same(r.lesson,e.start.lesson)){set[f]=r[f];was[f]=e.start[f]}
  const o={type:e.type,id:e.id,set,was};if(e.type==="plan")o.c=e.c.id;
  shut(true);if(Object.keys(set).length)record(o).then(()=>toast(waiting()?"Saved on this device. It goes to OneDrive when you're online and signed in.":"Saved. The laptop picks it up when the planner is open there."))}
function openTask(id){const t=V.tasks.find(t=>t.id===id);if(!t)return;const start={text:t.text,due:t.due};UI.edit={type:"task",id,start,draft:{...start}};
  sheet("Task","","",`<label>Task<textarea class="in" name="text" rows="2" maxlength="300">${esc(t.text)}</textarea></label><label>Deadline (optional)<input class="in" type="date" name="due" value="${esc(t.due)}"></label>`,`<button class="btn big" data-do="save">Save task</button>`)}
function openDayNote(d){const start={remember:V.notes[d]||""};UI.edit={type:"day",id:d,start,draft:{...start}};
  sheet("Things to remember",dayName(d),"",`<label>Note<textarea class="in" name="remember" rows="4" maxlength="3000" placeholder="No pupil names">${esc(start.remember)}</textarea></label>`,`<button class="btn big" data-do="save">Save note</button>`)}
function openMore(){UI.edit=null;const n=waiting();
  sheet("OneDrive",ls.get("who")||"","",`${problem?`<p class="err">${problem==="offline"?"No internet.":esc(problem)}</p>`:`<p>Everything on this device is saved to OneDrive.</p>`}${n?`<p>${n} change${n===1?"":"s"} still to send.</p>`:""}<p class="q">Laptop's copy: ${copy?.savedAt?esc(short(iso(new Date(copy.savedAt)))+" "+hm(copy.savedAt)):"none yet"}.${copy?.held?` ${copy.held} item${copy.held===1?" is":"s are"} kept off the phone because ${copy.held===1?"it":"they"} may name a pupil.`:""}</p>
    <button class="btn sec" data-do="refresh">Check now</button><button class="btn sec" data-do="signin">Sign in again</button><button class="btn sec" data-do="signout">Sign out and clear this device</button>`,`<button class="btn big" data-do="close">Done</button>`)}
const ACT={
  close(){if(dirty()&&!confirmed())return;shut(true)},save,signin(){const l=$("#link");if(l){let h="";try{const u=new URL(l.value.trim());if(u.protocol==="https:")h=u.hostname}catch{}
      if(!/(^|\.)(1drv\.ms|onedrive\.live\.com|onedrive\.com)$/.test(h)){problem="Paste the OneDrive link to the Planner phone folder first.";l.blur();return draw()}
      if(localStorage.getItem("ppLink")!==l.value.trim()){localStorage.setItem("ppLink",l.value.trim());base=null}}signIn()},
  retry(){const l=$("#link");if(l&&l.value.trim()){localStorage.setItem("ppLink",l.value.trim());base=null}sync();draw()},refresh(){shut(true);sync()},
  change(){pull();const e=UI.edit;e.draft.lesson={code:"",title:""};e.q="";drawLesson();$("#sheet [name=q]")?.focus()},
  own(){const e=UI.edit;pull();e.draft.lesson={code:"",title:e.q.trim()};e.q="";drawLesson()},
  signout(){const n=waiting();if(n&&!ACT.sure){ACT.sure=1;setTimeout(()=>ACT.sure=0,4500);return toast(`${n} change${n===1?" hasn't":"s haven't"} reached OneDrive. Tap again to lose ${n===1?"it":"them"}.`)}
    Object.keys(localStorage).filter(k=>k.startsWith("pp")).forEach(k=>localStorage.removeItem(k));location.replace(HERE)}};
document.addEventListener("click",ev=>{const t=ev.target.closest("button");if(!t||t.disabled)return;const D=t.dataset;
  if(D.do&&Object.hasOwn(ACT,D.do))ACT[D.do]();
  else if(D.tab){UI.tab=D.tab;draw()}
  else if(D.go){UI.d=D.go;if(!wide())UI.tab="day";draw()}
  else if(D.k){if(UI.edit&&dirty()&&!confirmed())return;openLesson(D.k)}
  else if(D.day)openDayNote(D.day);else if(D.task){if(UI.edit&&dirty()&&!confirmed())return;openTask(D.task)}
  else if(D.tick){const x=V.tasks.find(q=>q.id===D.tick);if(x)record({type:"task",id:x.id,set:{done:!x.done},was:{done:x.done}})}
  else if(D.opt)pickLesson(UI.edit.list[+D.opt]);
  else if(D.tog){const e=UI.edit;pull();if(D.tog==="home"){e.home=!e.home;if(e.home&&!e.draft.due)e.draft.due=nextOf(e)}else e.draft[D.tog]=!e.draft[D.tog];drawLesson()}
  else if(t.id==="prev"||t.id==="next"){const n=t.id==="next"?1:-1;
    if(UI.tab==="week"){const w=addDays(monday(UI.d),7*n),a=copy.days[0]?.[0],z=copy.days.at(-1)?.[0];if(addDays(w,4)<a||w>z)return;UI.d=w}
    else{const d=teach(UI.d,n);if(!d)return;UI.d=d}draw()}});
document.addEventListener("submit",ev=>{ev.preventDefault();const f=ev.target;if(f.dataset.form!=="task")return;const v=f.t.value.trim();if(!v)return;f.t.value="";f.t.blur();
  record({type:"task",id:"ph"+rid(10),isNew:true,set:{text:v,due:"",done:false},was:{}})});
document.addEventListener("input",ev=>{const t=ev.target;if(t.tagName==="TEXTAREA")grow(t);if(t.name==="q"&&UI.edit){UI.edit.q=t.value;$("#opts").innerHTML=options()}});
addEventListener("resize",()=>{if(!$("#sheet").contains(document.activeElement))draw()});
const wake=()=>{if(document.visibilityState==="visible"&&localStorage.getItem("ppLink")&&ls.get("rt"))sync()};
addEventListener("online",wake);document.addEventListener("visibilitychange",wake);setInterval(wake,60000);
(async()=>{
  if(history.state?.sheet)history.replaceState(null,"");
  await comeBack();const p=problem;view();draw();
  if(localStorage.getItem("ppLink")&&(token||ls.get("rt")))await sync();else if(p){problem=p;draw();if(copy)toast(p)}
  if("serviceWorker" in navigator&&isSecureContext)navigator.serviceWorker.register("sw.js").catch(()=>{});
})();
