'use strict';
/* =========================================================
   下乡记录 · 应用逻辑
   结构：工具 → 数据 → 交互组件（提示/对话框/弹层/分段控件）
        → 主页渲染 → 记录编辑 → 设置 → 照片 → 导出 → 预览 → 分享导入 → 初始化
   ========================================================= */
const APP_VER='v26';
const DRAFT_KEY='xx_draft';
const DEF_ORG='土地综合整治公司';
const MODES=['公车','私车','公共交通'];
const ROLES=['普通员工','科室负责人','领导班子成员'];
const F=['s','e','ad','rs','md','pl','pv','cp','tf','ml','dy','nt','ot'];
const JSZIP_SRC=['jszip.min.js'];
const EXCEL_SRC=['exceljs.min.js','https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js','https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'];

/* ---------------- 基础工具 ---------------- */
const $=s=>document.querySelector(s);
const pad=n=>String(n).padStart(2,'0');
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const TRE=/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/;
/* 手动解析 "YYYY-MM-DDTHH:MM"，避免旧版 Safari 把无时区字符串当作 UTC */
const pdt=s=>{const m=TRE.exec(s||'');return m?new Date(+m[1],m[2]-1,+m[3],+m[4],+m[5]):new Date(NaN)};
const ymd=(d=new Date())=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const hm=d=>`${pad(d.getHours())}:${pad(d.getMinutes())}`;
const dtl=d=>`${ymd(d)}T${hm(d)}`;
const cn=s=>{const d=pdt(s);return `${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日${d.getHours()}时${pad(d.getMinutes())}分`};
const dt=s=>{const d=pdt(s);return `${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日`};
const tm=s=>{const d=pdt(s);return `${d.getHours()}时${pad(d.getMinutes())}分`};
const wkDay=s=>pdt(s).getDay();
const wk=s=>'日一二三四五六'[wkDay(s)]||'';
const num=v=>{const n=parseFloat(v);return Number.isFinite(n)?n:0};
const round2=n=>Math.round((+n||0)*100)/100;
const fmtN=n=>String(round2(n));
const sub=r=>round2(num(r.tf)+num(r.ml));
const sortRecs=a=>a.sort((x,y)=>x.s<y.s?-1:x.s>y.s?1:0);
const reduced=()=>window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches;
const safeName=s=>String(s||'').replace(/[\\/:*?"<>|\r\n]+/g,'_').trim();
const mdCls=m=>m==='公车'?'m-gov':m==='私车'?'m-pri':'m-pub';
const org=()=>cfg.org||DEF_ORG;
const debounce=(f,ms)=>{let t;return(...a)=>{clearTimeout(t);t=setTimeout(()=>f(...a),ms)}};
const extOf=f=>({'image/png':'png','image/webp':'webp','image/heic':'heic','image/heif':'heif','image/gif':'gif'})[f&&f.type]||'jpg';
const sameDay=r=>r.s.slice(0,10)===r.e.slice(0,10);
const fmtRange=r=>sameDay(r)?`${r.s.slice(5,10)} ${r.s.slice(11)}–${r.e.slice(11)}`:`${r.s.slice(5,16).replace('T',' ')} 至 ${r.e.slice(5,16).replace('T',' ')}`;
function timeStr(r){
  if(sameDay(r))return `${r.s.slice(11)}–${r.e.slice(11)}`;
  if(r.s.slice(0,7)===r.e.slice(0,7))return `跨天 ${+r.s.slice(8,10)}–${+r.e.slice(8,10)}日`;
  return `跨月 ${+r.s.slice(5,7)}/${+r.s.slice(8,10)}–${+r.e.slice(5,7)}/${+r.e.slice(8,10)}`;
}

/* ---------------- 数据层 ---------------- */
const ld=(k,d)=>{try{const v=JSON.parse(localStorage.getItem(k));return v==null?d:v}catch(e){return d}};
/* 本地数据：宽松修复，绝不丢弃 */
function fixRec(r){const o={};F.forEach(k=>o[k]=r[k]==null?'':String(r[k]));o.id=Number(r.id)||0;return o}
/* 外部数据（导入/恢复）：严格校验 + 清洗，杜绝格式错误与脚本注入 */
function normRec(r){
  if(!r||typeof r!=='object')return null;
  const o={};F.forEach(k=>o[k]=r[k]==null?'':String(r[k]).trim());
  o.s=o.s.slice(0,16);o.e=o.e.slice(0,16);
  if(!TRE.test(o.s)||!TRE.test(o.e)||o.e<=o.s||!o.rs)return null;
  if(!MODES.includes(o.md))o.md='公车';
  if(o.pv!=='是')o.pv='否';
  for(const k of ['tf','ml','dy'])if(o[k]!==''){const n=Number(o[k]);o[k]=Number.isFinite(n)&&n>=0?String(n):''}
  o.id=Number(r.id)>0?Number(r.id):0;
  return o;
}
let recs=(()=>{const a=ld('recs',[]);return Array.isArray(a)?a.filter(r=>r&&typeof r==='object').map(fixRec):[]})();
let cfg=(()=>{const c=ld('cfg',{});return Object.assign({name:'',org:DEF_ORG,key:'',rl:'普通员工',jb:'',nw:false},c&&typeof c==='object'?c:{})})();
let lastId=recs.reduce((m,r)=>Math.max(m,r.id),0),lastPh=0;
const newId=()=>{const t=Date.now();lastId=t>lastId?t:lastId+1;return lastId};
const newPhId=()=>{const t=Date.now();lastPh=t>lastPh?t:lastPh+1;return lastPh};
function save(){
  try{localStorage.setItem('recs',JSON.stringify(recs));localStorage.setItem('cfg',JSON.stringify(cfg));return true}
  catch(e){uiAlert('本地存储空间不足或不可用，数据未能保存。请先导出备份再清理空间。','保存失败');return false}
}
{/* 修复缺失/重复的记录 ID */
  const seen=new Set();let fixed=false;
  recs.forEach(r=>{if(!r.id||seen.has(r.id)){r.id=newId();fixed=true}seen.add(r.id)});
  if(fixed)try{localStorage.setItem('recs',JSON.stringify(recs))}catch(e){}
}
const curMon=()=>{const v=$('#mon').value;return /^\d{4}-\d{2}$/.test(v)?v:ymd().slice(0,7)};
const monNum=()=>+curMon().slice(5);
const inMonth=()=>sortRecs(recs.filter(r=>String(r.s).slice(0,7)===curMon()));

/* ---------------- 轻提示 ---------------- */
const ICON={
  ok:'<svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><path d="M20 6L9 17l-5-5"/></svg>',
  err:'<svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/></svg>',
  info:'<svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/></svg>'
};
let _tt=0;
function toast(msg,type='ok',dur=2200,action=null){
  const el=$('#toast');clearTimeout(_tt);
  el.className='toast '+type+(action?' has-act':'');
  el.innerHTML=(ICON[type]||'')+`<span>${esc(msg)}</span>`+(action?`<button type="button" class="toast-act">${esc(action.label)}</button>`:'');
  if(action){const b=el.querySelector('.toast-act');if(b)b.onclick=()=>{hideToast();action.fn()}}
  void el.offsetWidth;el.classList.add('show');
  if(dur)_tt=setTimeout(()=>{el.classList.remove('show','has-act')},dur);
}
function hideToast(){clearTimeout(_tt);$('#toast').classList.remove('show','has-act')}

/* ---------------- 对话框（替代原生 alert/confirm） ---------------- */
let dlgQ=Promise.resolve();
function dialog({title='',msg='',ok='确定',cancel='',danger=false}){
  const run=()=>new Promise(res=>{
    const ov=$('#dlg'),bo=$('#dlg-o'),bc=$('#dlg-c');
    $('#dlg-t').textContent=title;$('#dlg-t').hidden=!title;$('#dlg-m').textContent=msg;
    bo.textContent=ok;bo.classList.toggle('danger',danger);bc.textContent=cancel;bc.hidden=!cancel;
    const prevFocus=document.activeElement;
    const done=v=>{
      bo.onclick=bc.onclick=ov.onclick=null;document.removeEventListener('keydown',kd,true);
      const fin=()=>{ov.hidden=true;ov.classList.remove('closing');try{prevFocus&&prevFocus.focus&&prevFocus.focus({preventScroll:true})}catch(e){}res(v)};
      if(reduced())fin();else{ov.classList.add('closing');setTimeout(fin,200)}
    };
    const kd=e=>{if(e.key==='Escape'){e.preventDefault();e.stopPropagation();done(false)}else if(e.key==='Enter'){e.preventDefault();e.stopPropagation();done(true)}};
    bo.onclick=()=>done(true);bc.onclick=()=>done(false);
    ov.onclick=e=>{if(e.target===ov&&cancel)done(false)};
    document.addEventListener('keydown',kd,true);
    ov.classList.remove('closing');ov.hidden=false;setTimeout(()=>bo.focus({preventScroll:true}),60);
  });
  const p=dlgQ.then(run);dlgQ=p.catch(()=>{});return p;
}
const uiAlert=(msg,title='')=>dialog({title,msg});
const uiConfirm=(msg,o={})=>dialog({msg,cancel:'取消',...o});

/* ---------------- 弹层管理：打开/关闭动画、滚动锁定、下拉关闭、ESC ---------------- */
const ovStack=[],ovClose={};
const FOCUSABLE='button:not([disabled]):not([hidden]),a[href],input:not([disabled]):not([type=hidden]):not([hidden]),select:not([disabled]):not([hidden]),textarea:not([disabled]):not([hidden]),[tabindex]:not([tabindex="-1"]):not([hidden])';
const focusables=el=>[...el.querySelectorAll(FOCUSABLE)].filter(n=>n.offsetParent!==null||n.getClientRects().length>0);
const isOpen=sel=>{const el=$(sel);return !el.hidden&&!el.classList.contains('closing')};
function syncLock(){
  const d=document.documentElement;
  d.classList.toggle('lock',ovStack.length>0);
  d.classList.toggle('has-sheet',ovStack.some(s=>!$(s).classList.contains('full')));
}
function openOv(sel){
  const el=$(sel);clearTimeout(el._ct);el.classList.remove('closing');el.style.backgroundColor='';
  const sh=el.querySelector('.sh');if(sh){sh.style.transform='';sh.style.transition=''}
  const h=el.querySelector('.sh-h');if(h)h.classList.remove('scrolled');
  if(el.hidden)el._prevFocus=document.activeElement;
  el.hidden=false;
  const i=ovStack.indexOf(sel);if(i>=0)ovStack.splice(i,1);ovStack.push(sel);syncLock();
  const dlgEl=el.querySelector('[role="dialog"]')||el.querySelector('.sh,.as-wrap')||el;
  if(dlgEl&&!dlgEl.hasAttribute('tabindex'))dlgEl.setAttribute('tabindex','-1');
  setTimeout(()=>{if(isOpen(sel)&&dlgEl)try{dlgEl.focus({preventScroll:true})}catch(e){}},40);
}
function closeOv(sel){
  const el=$(sel);if(el.hidden||el.classList.contains('closing'))return;
  const i=ovStack.indexOf(sel);if(i>=0)ovStack.splice(i,1);el.style.backgroundColor='';
  const fin=()=>{
    el.hidden=true;el.classList.remove('closing');
    const sh=el.querySelector('.sh');if(sh){sh.style.transform='';sh.style.transition=''}
    syncLock();
    const prev=el._prevFocus;el._prevFocus=null;
    if(prev&&prev.isConnected&&typeof prev.focus==='function')try{prev.focus({preventScroll:true})}catch(e){}
  };
  if(reduced())return fin();
  el.classList.add('closing');el._ct=setTimeout(fin,220);
}
function reqClose(sel){const f=ovClose[sel];return Promise.resolve(f?f():closeOv(sel))}
function bindDrag(sel){
  const ov=$(sel),sh=ov.querySelector('.sh');if(!sh||ov.classList.contains('full'))return;
  let y0=0,dy=0,t0=0,pid=null;
  const down=e=>{if(e.button>0||e.target.closest('button,input,select,textarea,a'))return;
    pid=e.pointerId;y0=e.clientY;dy=0;t0=performance.now();sh.style.transition='none';
    try{e.currentTarget.setPointerCapture(pid)}catch(_){}};
  const move=e=>{if(e.pointerId!==pid)return;
    const raw=e.clientY-y0;
    if(raw>=0){
      dy=raw;sh.style.transform=dy?`translateY(${dy}px)`:'';
      const p=Math.min(1,dy/360);ov.style.backgroundColor=`rgba(0,0,0,${(.36*(1-p)).toFixed(3)})`;
    }else{
      dy=0;const up=-Math.log1p(-raw/48)*16;
      sh.style.transform=`translateY(${up.toFixed(1)}px)`;ov.style.backgroundColor='';
    }
  };
  const up=e=>{if(e.pointerId!==pid)return;pid=null;sh.style.transition='';ov.style.backgroundColor='';
    const v=dy/Math.max(1,performance.now()-t0);sh.style.transform='';
    if(dy>110||(v>.5&&dy>24))reqClose(sel)};
  [sh.querySelector('.grab')].filter(Boolean).forEach(z=>{
    z.addEventListener('pointerdown',down);z.addEventListener('pointermove',move);
    z.addEventListener('pointerup',up);z.addEventListener('pointercancel',up);
  });
}
document.addEventListener('keydown',e=>{
  if(!$('#dlg').hidden)return;
  const top=ovStack[ovStack.length-1];if(!top)return;
  if(e.key==='Escape'){e.preventDefault();reqClose(top);return}
  if(e.key==='Tab'){
    const el=$(top),list=focusables(el);
    if(!list.length){e.preventDefault();return}
    const first=list[0],last=list[list.length-1],act=document.activeElement;
    if(e.shiftKey){if(act===first||!el.contains(act)){e.preventDefault();last.focus()}}
    else{if(act===last||!el.contains(act)){e.preventDefault();first.focus()}}
  }
});

/* ---------------- 分段控件（滑动指示器） ---------------- */
function segSet(seg,v){
  const bs=[...seg.querySelectorAll('button[data-v]')],i=bs.findIndex(b=>b.dataset.v===v);
  bs.forEach((b,j)=>{b.classList.toggle('on',j===i);b.setAttribute('aria-pressed',String(j===i))});
  seg.style.setProperty('--n',bs.length);seg.style.setProperty('--i',Math.max(0,i));seg.classList.toggle('has',i>=0);
}
function bindSeg(segSel,selSel){
  const seg=$(segSel),sel=$(selSel),sync=()=>segSet(seg,sel.value);
  seg.addEventListener('click',e=>{const b=e.target.closest('button[data-v]');if(!b||b.dataset.v===sel.value)return;
    sel.value=b.dataset.v;sync();sel.dispatchEvent(new Event('change'))});
  sync();return sync;
}
const syncMd=bindSeg('#seg-md','#md'),syncPv=bindSeg('#seg-pv','#pv'),syncRl=bindSeg('#seg-rl','#rl'),syncTy=bindSeg('#seg-ty','#ty'),syncPty=bindSeg('#seg-pty','#pty'),syncPvk=bindSeg('#seg-pvk','#pvk');

/* ---------------- 主页渲染 ---------------- */
const PH_IC='<svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>';
const phBadge=n=>`<span class="meta-ph">${PH_IC}${n}</span>`;
let firstRender=true,phCounts={};
function countTo(el,to,fmt,dec){
  const from=Number(el.dataset.v)||0;el.dataset.v=to;cancelAnimationFrame(el._raf);
  if(from===to||reduced()){el.innerHTML=fmt(to);return}
  const t0=performance.now(),D=560;
  const step=t=>{const k=Math.min(1,(t-t0)/D),e=1-Math.pow(1-k,3),v=from+(to-from)*e;
    el.innerHTML=fmt(k<1?Math.round(v*dec)/dec:to);if(k<1)el._raf=requestAnimationFrame(step)};
  el._raf=requestAnimationFrame(step);
}
function syncUserNav(){
  const b=$('#bs'),s=$('#nav-nm');if(!b||!s)return;
  const nm=cfg.name.trim();
  s.textContent=nm||'未填姓名 · 设置';
  b.classList.toggle('empty-nm',!nm);
}
function syncMonLabel(dir){
  const [y,m]=curMon().split('-'),s=$('#mlab span'),t=`${y}年${+m}月`;
  if(s.textContent===t)return;
  s.textContent=t;
  if(dir&&!reduced()){s.classList.remove('sl','sr');void s.offsetWidth;s.classList.add(dir>0?'sl':'sr')}
}
function stepMonth(d){
  const [y,m]=curMon().split('-').map(Number),x=new Date(y,m-1+d,1);
  $('#mon').value=`${x.getFullYear()}-${pad(x.getMonth()+1)}`;render({anim:true,dir:d});
}
function cardHTML(r,i,anim,td){
  const amt=sub(r),dy=num(r.dy),wd=wkDay(r.s),wknd=wd===0||wd===6,isToday=r.s.slice(0,10)===td;
  const title=esc(r.ad||r.rs),desc=r.ad?esc(r.rs):esc(r.nt),pc=phCounts[r.id]||0;
  return `<div class="c${anim?' enter':''}" data-id="${r.id}" role="button" tabindex="0" style="--d:${Math.min(i,14)}">
    <div class="d${wknd?' wknd':''}${isToday?' today':''}"><b>${+r.s.slice(8,10)||''}</b><small>周${wk(r.s)}</small></div>
    <div class="m">
      <div class="loc">${title}</div>
      ${desc?`<div class="t2">${desc}</div>`:''}
      <div class="meta">
        <span class="tag ${mdCls(r.md)}">${esc(r.md)}</span>
        ${r.pl&&r.md!=='公共交通'?`<span class="plate">${esc(r.pl)}</span>`:''}
        <span class="meta-txt">${esc(timeStr(r))}</span>
        ${pc?phBadge(pc):''}
      </div>
    </div>
    <div class="a">
      <div class="amt"><b class="${amt?'':'zero'}">¥${fmtN(amt)}</b><small>${dy?fmtN(dy)+' 天':'—'}</small></div>
      <svg class="ic chev" aria-hidden="true" viewBox="0 0 24 24"><path d="M9 18l6-6-6-6"/></svg>
    </div>
  </div>`;
}
function render(o={}){
  syncUserNav();syncMonLabel(o.dir||0);
  const cm=curMon(),tm=ymd().slice(0,7);
  $('#mtoday').hidden=cm===tm;
  const rs=inMonth(),list=$('#list');
  $('#bv').disabled=!rs.length;
  const totAmt=round2(rs.reduce((a,r)=>a+sub(r),0)),totDay=round2(rs.reduce((a,r)=>a+num(r.dy),0));
  countTo($('#k-cnt'),rs.length,v=>`${v}<small>次</small>`,1);
  countTo($('#k-day'),totDay,v=>`${fmtN(v)}<small>天</small>`,10);
  countTo($('#k-amt'),totAmt,v=>`<small>¥</small>${fmtN(v)}`,1);
  const kSub=$('#k-sub');
  if(rs.length){
    const dBy={'公车':0,'私车':0,'公共交通':0};
    rs.forEach(r=>{if(MODES.includes(r.md))dBy[r.md]+=num(r.dy)});
    kSub.textContent=`公车 ${fmtN(dBy['公车'])} 天 · 私车 ${fmtN(dBy['私车'])} 天 · 公共交通 ${fmtN(dBy['公共交通'])} 天`;
    kSub.hidden=false;
  }else kSub.hidden=true;
  const anim=(o.anim||firstRender)&&!reduced();firstRender=false;
  if(!rs.length){
    list.innerHTML=`<div class="empty"><svg class="ic empty-svg" aria-hidden="true" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/></svg><h2>本月暂无下乡记录</h2><p>点击底部“记一笔”记录行程、补贴与现场水印照片，数据保存在本机、离线可用</p></div>`;
    return;
  }
  const td=ymd();
  list.innerHTML=rs.map((r,i)=>cardHTML(r,i,anim,td)).join('');
  refreshPhCounts();
  if(o.hl){
    const el=list.querySelector(`.c[data-id="${o.hl}"]`);
    if(el){el.classList.remove('enter');void el.offsetWidth;el.classList.add('hl');
      try{el.scrollIntoView({block:'nearest',behavior:reduced()?'auto':'smooth'})}catch(e){}}
  }
}
async function refreshPhCounts(){
  try{
    const all=await phAll(),m={};all.forEach(p=>{m[p.rid]=(m[p.rid]||0)+1});phCounts=m;
    document.querySelectorAll('#list .c[data-id]').forEach(el=>{
      const n=m[el.dataset.id]||0,b=el.querySelector('.meta-ph');
      if(n){if(b){if(b.textContent!==String(n))b.innerHTML=PH_IC+n}else el.querySelector('.meta').insertAdjacentHTML('beforeend',phBadge(n))}
      else if(b)b.remove();
    });
  }catch(e){}
}

/* ---------------- 新增 / 编辑记录 ---------------- */
let cur=null,curId=0,edSnap='',edPhAdded=false,edHasDraft=false,dyManual=false,timeMulti=false,saving=false;
const DRE=/^(\d{4})-(\d{2})-(\d{2})$/;
function addDays(ds,n){const m=DRE.exec(ds||'');if(!m)return ymd();return ymd(new Date(+m[1],m[2]-1,+m[3]+n))}
function fmtDatePill(ds,compact){
  if(!DRE.test(ds||''))return '选择日期';
  const w=wk(ds+'T00:00');
  if(!compact)return `${ds} 周${w}`;
  const sd=$('#t-sd').value,ed=$('#t-ed').value;
  if(DRE.test(sd)&&DRE.test(ed)&&sd.slice(0,4)!==ed.slice(0,4))return ds.slice(2);
  return `${ds.slice(5)} 周${w}`;
}
function syncTimeUI(){
  $('#t-mode').querySelectorAll('button[data-m]').forEach(b=>{
    const on=(b.dataset.m==='multi')===timeMulti;
    b.classList.toggle('on',on);b.setAttribute('aria-pressed',String(on));
  });
  $('#t-ed-sep').hidden=!timeMulti;$('#t-dp-e').hidden=!timeMulti;
  $('#t-sd-txt').textContent=fmtDatePill($('#t-sd').value,timeMulti);
  $('#t-ed-txt').textContent=fmtDatePill($('#t-ed').value,true);
  const s=$('#s').value,e=$('#e').value;
  const same=!timeMulti&&TRE.test(s)&&TRE.test(e)&&s.slice(0,10)===e.slice(0,10);
  const st=same?s.slice(11,16):'',et=same?e.slice(11,16):'';
  $('#t-pre').querySelectorAll('button.tp-pre').forEach(b=>{
    const on=same&&st===b.dataset.s&&et===b.dataset.e;
    b.classList.toggle('on',on);b.setAttribute('aria-pressed',String(on));
  });
}
function syncTimeFromHidden(){
  const s=TRE.exec($('#s').value||''),e=TRE.exec($('#e').value||'');
  const sd=s?`${s[1]}-${s[2]}-${s[3]}`:'',ed=e?`${e[1]}-${e[2]}-${e[3]}`:'';
  $('#t-sd').value=sd;$('#t-sh').value=s?s[4]:'';$('#t-sm').value=s?s[5]:'';
  $('#t-ed').value=ed||sd;$('#t-eh').value=e?e[4]:'';$('#t-em').value=e?e[5]:'';
  timeMulti=Boolean(sd&&ed&&ed!==sd);
  syncTimeUI();
}
function normalizeTimeField(el,max,def=''){
  const d=el.value.replace(/\D/g,'').slice(0,2);
  if(d===''){el.value=def;return}
  el.value=pad(Math.min(max,Number(d)));
}
function normalizeTimeInputs(){
  const sh=$('#t-sh'),sm=$('#t-sm'),eh=$('#t-eh'),em=$('#t-em');
  normalizeTimeField(sh,23);
  normalizeTimeField(sm,59,sh.value!==''?'00':'');
  normalizeTimeField(eh,23);
  normalizeTimeField(em,59,eh.value!==''?'00':'');
  syncTimeToHidden(false);
}
function syncTimeToHidden(fromUser=true){
  const sd=$('#t-sd').value;
  if(!timeMulti&&sd)$('#t-ed').value=sd;
  const ed=timeMulti?$('#t-ed').value:sd;
  const sh=$('#t-sh').value.replace(/\D/g,''),sm=$('#t-sm').value.replace(/\D/g,'');
  const eh=$('#t-eh').value.replace(/\D/g,''),em=$('#t-em').value.replace(/\D/g,'');
  $('#s').value=DRE.test(sd)&&sh!==''&&sm!==''?`${sd}T${pad(Math.min(23,+sh))}:${pad(Math.min(59,+sm))}`:'';
  $('#e').value=DRE.test(ed)&&eh!==''&&em!==''?`${ed}T${pad(Math.min(23,+eh))}:${pad(Math.min(59,+em))}`:'';
  syncTimeUI();
  syncDur(fromUser);
}
function clearTimeErrs(){
  ['#t-sd','#t-ed','#t-sh','#t-sm','#t-eh','#t-em'].forEach(sel=>{const el=$(sel);if(el)el.removeAttribute('aria-invalid')});
  ['#t-row-date','#t-row-time'].forEach(sel=>{const r=$(sel);if(r)r.classList.remove('has-err')});
  $('#dur').classList.remove('err');
}
function firstInvalidTimeEl(which){
  const sd=which==='s',dVal=(sd?$('#t-sd'):(timeMulti?$('#t-ed'):$('#t-sd'))).value;
  const hEl=$(sd?'#t-sh':'#t-eh'),mEl=$(sd?'#t-sm':'#t-em');
  if(!DRE.test(dVal))return sd||!timeMulti?'#t-sd':'#t-ed';
  if(hEl.value.replace(/\D/g,'')==='')return sd?'#t-sh':'#t-eh';
  if(mEl.value.replace(/\D/g,'')==='')return sd?'#t-sm':'#t-em';
  return sd?'#t-sh':'#t-eh';
}
function parsePasteTime(txt){
  const s=String(txt||'').trim();
  const m=/(\d{1,2})\s*[:：.]\s*(\d{1,2})/.exec(s)||/^(\d{2})(\d{2})$/.exec(s)||/^(\d)(\d{2})$/.exec(s);
  if(!m)return null;
  return [pad(Math.min(23,+m[1])),pad(Math.min(59,+m[2]))];
}
const edState=()=>F.map(k=>$('#'+k).value).join('\u0001');
const noTfAllowed=(m,pv)=>m==='公车'||(m==='私车'&&pv!=='是');
function readDraft(){
  try{const d=JSON.parse(localStorage.getItem(DRAFT_KEY));return d&&typeof d==='object'&&d.data?d:null}
  catch(e){return null}
}
function writeDraft(){
  if(!isOpen('#ov'))return;
  const data={};F.forEach(k=>data[k]=$('#'+k).value);
  try{localStorage.setItem(DRAFT_KEY,JSON.stringify({mode:cur?'edit':'new',rid:curId,data,ts:Date.now()}))}catch(e){}
}
const saveDraftDebounced=debounce(writeDraft,300);
function clearDraft(){try{localStorage.removeItem(DRAFT_KEY)}catch(e){}edHasDraft=false}
function syncMoreSub(){
  const has=Boolean($('#nt').value.trim()||$('#ot').value.trim());
  $('#more-sub').textContent=has?'已填写':'备注 / 其他说明';
}
function clearFieldErr(sel){
  const el=$(sel);if(!el)return;
  el.removeAttribute('aria-invalid');
  const row=el.closest('.row');if(row)row.classList.remove('has-err');
}
function clearFieldErrs(){
  clearTimeErrs();
  ['#rs','#tf','#ml','#dy'].forEach(clearFieldErr);
  $('#err-rs').hidden=true;$('#err-rs').textContent='';
  $('#err-sub').hidden=true;$('#err-sub').textContent='';
}
function showFieldErr(errSel,inputSel,msg){
  const errEl=$(errSel),inp=inputSel?$(inputSel):null;
  if(errEl){errEl.textContent=msg;errEl.hidden=false;if(errSel==='#dur')errEl.classList.add('err')}
  if(inp){inp.setAttribute('aria-invalid','true');const row=inp.closest('.row');if(row)row.classList.add('has-err')}
  const target=inp||errEl;
  if(target)try{target.scrollIntoView({block:'center',behavior:reduced()?'auto':'smooth'})}catch(e){}
  if(inp&&!inp.disabled)try{inp.focus({preventScroll:true})}catch(e){}
}
function syncLiveSub(){
  const tf=$('#tf').value.trim(),ml=$('#ml').value.trim(),el=$('#sub-live');
  if(tf!==''||ml!==''){el.textContent=`补贴小计：¥${fmtN(num(tf)+num(ml))}`;el.hidden=false}
  else el.hidden=true;
  const dv=$('#dy').value.trim();
  $('#dyq').querySelectorAll('button').forEach(b=>b.classList.toggle('on',dv!==''&&num(b.dataset.d)===num(dv)));
}
function syncDur(fromUser=false){
  const s=pdt($('#s').value),e=pdt($('#e').value),el=$('#dur');
  if(isNaN(s)||isNaN(e)){el.hidden=true;el.textContent='';el.classList.remove('err');return}
  el.hidden=false;
  const h=(e-s)/36e5;
  if(h<=0){el.textContent='结束时间必须晚于开始时间，请调整';el.classList.add('err');return}
  el.classList.remove('err');
  const d=Math.floor(h/24),rh=Math.round((h-d*24)*10)/10;
  el.textContent='共计 '+(d?`${d} 天${rh?' '+rh+' 小时':''}`:`${rh} 小时`);
  if(fromUser&&!dyManual){
    const d0=new Date(s.getFullYear(),s.getMonth(),s.getDate()),d1=new Date(e.getFullYear(),e.getMonth(),e.getDate());
    const spanD=Math.round((d1-d0)/864e5);
    let sug;
    if(spanD===0){sug=h<=4.5?0.5:1}
    else{
      const sh=s.getHours()+s.getMinutes()/60,eh=e.getHours()+e.getMinutes()/60;
      sug=Math.max(0.5,spanD+(eh<=13?0.5:1)-(sh>=13?0.5:0));
    }
    $('#dy').value=String(sug);syncLiveSub();
  }
}
function syncTfLock(){
  const m=$('#md').value,pv=$('#pv').value,lock=noTfAllowed(m,pv),tf=$('#tf'),note=$('#tf-note');
  tf.disabled=lock;
  if(lock){
    tf.value='';clearFieldErr('#tf');
    note.textContent=m==='公车'?'公车不享受交通补贴，已自动清零':'私车交通补贴归车辆提供者，非车主已自动清零';
    note.hidden=false;
  }else{
    note.hidden=true;
  }
  syncLiveSub();
}
function togg(){
  const m=$('#md').value;
  $('#gp').hidden=m==='公共交通';$('#gv').hidden=m!=='私车';$('#cp-row').hidden=$('#pv').value!=='是';
  syncMd();syncPv();syncTfLock();
}
function edit(r){
  cur=r||null;curId=r?r.id:newId();edPhAdded=false;
  const dr=readDraft();
  const match=dr&&((!r&&dr.mode==='new')||(r&&dr.mode==='edit'&&Number(dr.rid)===Number(r.id)));
  let d=r;
  if(!d){
    const l=sortRecs([...recs]).pop()||{},m=curMon(),t=ymd(),day=t.slice(0,7)===m?t:`${m}-01`;
    d={s:day+'T08:30',e:day+'T17:30',md:MODES.includes(l.md)?l.md:'公车',pl:l.pl||'',pv:'否',dy:'1'};
  }
  if(match){if(!r&&Number(dr.rid)>0)curId=Number(dr.rid);d=dr.data;edHasDraft=true}
  else edHasDraft=false;
  dyManual=Boolean(r||match);
  F.forEach(k=>$('#'+k).value=d[k]??'');
  if(!MODES.includes($('#md').value))$('#md').value='公车';
  if($('#pv').value!=='是')$('#pv').value='否';
  syncTimeFromHidden();
  $('#ed-t').textContent=r?'编辑下乡记录':'新增下乡记录';
  $('#del-box').hidden=!r;
  clearFieldErrs();togg();syncTy();syncLiveSub();syncDur(false);
  $('#ed-more').open=Boolean($('#nt').value.trim()||$('#ot').value.trim());syncMoreSub();
  $('#pls').innerHTML=[...new Set(recs.map(x=>x.pl).filter(Boolean))].map(p=>`<option value="${esc(p)}">`).join('');
  $('#ads').innerHTML=[...new Set(recs.map(x=>x.ad).filter(Boolean))].reverse().slice(0,25).map(a=>`<option value="${esc(a)}">`).join('');
  $('#th').innerHTML='';$('#ph-cnt').textContent='';
  edSnap=edState();
  openOv('#ov');$('#ov .sc').scrollTop=0;
  thumbs();
  if(match)toast(r?'已恢复上次未保存的修改':'已恢复上次未保存的草稿','info',2200);
}
async function cancelEdit(){
  const sh=$('#ov .sh');if(sh)sh.style.transform='';
  if((edState()!==edSnap||edPhAdded||edHasDraft)&&!await uiConfirm(cur?'当前修改尚未保存，确定放弃吗？':'这条新记录尚未保存，确定放弃吗？',{ok:'放弃',danger:true}))return;
  clearDraft();
  closeOv('#ov');setTimeout(()=>revokeIn($('#th')),320);
  if(!cur){
    const id=curId;
    try{const a=await phAll();await Promise.all(a.filter(p=>p.rid==id).map(p=>phDel(p.id)))}catch(e){}
    refreshPhCounts();
  }
}
ovClose['#ov']=cancelEdit;
async function saveEdit(){
  if(saving)return;
  normalizeTimeInputs();
  clearFieldErrs();
  const o={};F.forEach(k=>o[k]=$('#'+k).value.trim());
  o.s=o.s.slice(0,16);o.e=o.e.slice(0,16);
  if(!TRE.test(o.s)||!TRE.test(o.e))return showFieldErr('#dur',!TRE.test(o.s)?firstInvalidTimeEl('s'):firstInvalidTimeEl('e'),'请填写完整的开始时间和结束时间');
  if(o.e<=o.s)return showFieldErr('#dur',timeMulti&&$('#t-ed').value<$('#t-sd').value?'#t-ed':'#t-eh','结束时间必须晚于开始时间，请调整');
  if(!o.rs)return showFieldErr('#err-rs','#rs','请填写具体下乡事由');
  for(const k of ['tf','ml','dy'])if(o[k]!==''){const n=Number(o[k]);if(!Number.isFinite(n)||n<0)return showFieldErr('#err-sub','#'+k,'补贴金额和天数需填写不小于 0 的数字');o[k]=String(n)}
  const cf=findConflicts(o,recs,cur?cur.id:null,false);
  if(cf.byTime.length){const x=cf.byTime[0];return showFieldErr('#dur','#t-sh',`与已有记录时间重叠：${fmtRange(x)}（${x.ad||x.rs}），请调整起止时间`)}
  if(o.md==='公共交通')o.pl='';
  if(o.md!=='私车'){o.pv='否';o.cp=''}
  if(o.pv!=='是')o.cp='';
  if(noTfAllowed(o.md,o.pv))o.tf='';
  saving=true;$('#ok').disabled=true;$('#ok-btm').disabled=true;
  try{
    const isNew=!cur,id=cur?cur.id:curId,backup=cur?{...cur}:null;
    if(cur)Object.assign(cur,o);else recs.push({id,...o});
    if(!save()){if(backup)Object.assign(cur,backup);else recs=recs.filter(r=>r.id!==id);return}
    clearDraft();
    closeOv('#ov');setTimeout(()=>revokeIn($('#th')),320);
    const m=o.s.slice(0,7),cm=curMon(),dir=m===cm?0:m>cm?1:-1;
    if(dir)$('#mon').value=m;
    render({anim:!!dir,dir,hl:id});
    toast(isNew?'已保存新记录':'记录已更新');
  }finally{saving=false;$('#ok').disabled=false;$('#ok-btm').disabled=false}
}
let pendingDel=null;
async function flushPendingDel(){
  if(!pendingDel)return;
  const id=pendingDel.rec.id;
  clearTimeout(pendingDel.timer);pendingDel=null;
  try{const a=await phAll();await Promise.all(a.filter(p=>p.rid==id).map(p=>phDel(p.id)))}catch(e){}
  refreshPhCounts();
}
async function delEdit(){
  if(!cur)return;
  if(!await uiConfirm('将删除这条记录及其关联照片（5 秒内可撤销）。',{title:'删除这条记录？',ok:'删除',danger:true}))return;
  await flushPendingDel();
  const removed={...cur};
  recs=recs.filter(r=>r!==cur);
  if(!save()){recs.push(removed);sortRecs(recs);return}
  clearDraft();
  closeOv('#ov');setTimeout(()=>revokeIn($('#th')),320);render();
  const timer=setTimeout(()=>flushPendingDel(),5000);
  pendingDel={rec:removed,timer};
  toast('已删除记录','info',5000,{label:'撤销',fn:()=>{
    if(!pendingDel||pendingDel.rec.id!==removed.id)return;
    clearTimeout(pendingDel.timer);pendingDel=null;
    recs.push(removed);sortRecs(recs);
    if(save()){render({hl:removed.id});toast('已恢复该条记录')}
  }});
}
$('#add').onclick=()=>edit();
$('#cx').onclick=()=>reqClose('#ov');
$('#ok').onclick=saveEdit;
$('#ok-btm').onclick=saveEdit;
$('#del').onclick=delEdit;
$('#md').onchange=()=>{togg();saveDraftDebounced()};$('#pv').onchange=()=>{togg();saveDraftDebounced()};
$('#dyq').onclick=e=>{const b=e.target.closest('button[data-d]');if(!b)return;dyManual=true;$('#dy').value=b.dataset.d;clearFieldErr('#dy');$('#err-sub').hidden=true;syncLiveSub();saveDraftDebounced()};
$('#dy').addEventListener('input',()=>{dyManual=true;clearFieldErr('#dy');$('#err-sub').hidden=true;syncLiveSub()});
['#tf','#ml'].forEach(s=>$(s).addEventListener('input',()=>{clearFieldErr(s);$('#err-sub').hidden=true;syncLiveSub()}));
$('#rs').addEventListener('input',()=>{clearFieldErr('#rs');$('#err-rs').hidden=true;$('#err-rs').textContent=''});
['#nt','#ot'].forEach(s=>$(s).addEventListener('input',syncMoreSub));
$('#ov .sc').addEventListener('input',saveDraftDebounced);
$('#ov .sc').addEventListener('change',saveDraftDebounced);
$('#t-pre').onclick=e=>{
  const b=e.target.closest('button.tp-pre');if(!b)return;
  const sd=DRE.test($('#t-sd').value)?$('#t-sd').value:ymd();
  const [sh,sm]=b.dataset.s.split(':'),[eh,em]=b.dataset.e.split(':');
  $('#t-sd').value=sd;$('#t-ed').value=sd;timeMulti=false;
  $('#t-sh').value=sh;$('#t-sm').value=sm;$('#t-eh').value=eh;$('#t-em').value=em;
  dyManual=false;$('#dy').value=b.dataset.dy;
  clearTimeErrs();clearFieldErr('#dy');$('#err-sub').hidden=true;
  syncTimeToHidden(false);syncLiveSub();saveDraftDebounced();
};
$('#t-mode').onclick=e=>{
  const b=e.target.closest('button[data-m]');if(!b)return;
  const toMulti=b.dataset.m==='multi';if(toMulti===timeMulti)return;
  const sd=DRE.test($('#t-sd').value)?$('#t-sd').value:ymd();
  $('#t-sd').value=sd;
  if(toMulti){if(!DRE.test($('#t-ed').value)||$('#t-ed').value<=sd)$('#t-ed').value=addDays(sd,1)}
  else $('#t-ed').value=sd;
  timeMulti=toMulti;clearTimeErrs();syncTimeToHidden(true);saveDraftDebounced();
};
['#t-sd','#t-ed'].forEach(sel=>{
  const el=$(sel);
  el.addEventListener('click',e=>{if(e.target.showPicker)try{e.target.showPicker()}catch(_){}});
  const onCh=()=>{
    clearTimeErrs();
    if(sel==='#t-sd'){
      const sd=$('#t-sd').value;
      if(!timeMulti)$('#t-ed').value=sd;
      else if(DRE.test(sd)&&DRE.test($('#t-ed').value)&&$('#t-ed').value<sd)$('#t-ed').value=sd;
    }
    syncTimeToHidden(true);
  };
  el.addEventListener('input',onCh);
  el.addEventListener('change',onCh);
});
function bindTimePair(hSel,mSel){
  const hEl=$(hSel),mEl=$(mSel);
  const attachFocus=el=>{
    let justFocused=false;
    el.addEventListener('focus',()=>{
      justFocused=true;
      setTimeout(()=>{if(document.activeElement===el)try{el.setSelectionRange(0,el.value.length)}catch(_){}},0);
    });
    el.addEventListener('mouseup',e=>{if(justFocused){e.preventDefault();justFocused=false}});
    el.addEventListener('keydown',()=>{justFocused=false});
    el.addEventListener('blur',()=>{justFocused=false});
  };
  const onPaste=e=>{
    const p=parsePasteTime((e.clipboardData||window.clipboardData)?.getData('text'));
    if(!p)return;
    e.preventDefault();
    hEl.value=p[0];mEl.value=p[1];
    clearTimeErrs();syncTimeToHidden(true);saveDraftDebounced();
  };
  const stepVal=(el,max,delta)=>{
    const cur=el.value.replace(/\D/g,'');
    const base=cur===''?(delta>0?-1:0):Number(cur);
    const mod=max+1;
    el.value=pad(((base+delta)%mod+mod)%mod);
    try{el.setSelectionRange(0,el.value.length)}catch(_){}
    clearTimeErrs();syncTimeToHidden(true);saveDraftDebounced();
  };
  attachFocus(hEl);attachFocus(mEl);
  hEl.addEventListener('paste',onPaste);mEl.addEventListener('paste',onPaste);
  hEl.addEventListener('input',e=>{
    const raw=hEl.value,hasCol=/[:：]/.test(raw),d=raw.replace(/\D/g,'').slice(0,2);
    hEl.value=d;clearTimeErrs();
    const isDel=/^delete/.test(e.inputType||'');
    if(hasCol&&d!==''){hEl.value=pad(Math.min(23,+d));syncTimeToHidden(true);mEl.focus();return}
    if(!isDel&&((d.length===1&&+d>=3)||d.length===2)){hEl.value=pad(Math.min(23,+d));syncTimeToHidden(true);mEl.focus();return}
    syncTimeToHidden(true);
  });
  mEl.addEventListener('input',e=>{
    const d=mEl.value.replace(/\D/g,'').slice(0,2);
    mEl.value=d;clearTimeErrs();
    const isDel=/^delete/.test(e.inputType||'');
    if(!isDel&&((d.length===1&&+d>=6)||d.length===2))mEl.value=pad(Math.min(59,+d));
    syncTimeToHidden(true);
  });
  hEl.addEventListener('blur',()=>{normalizeTimeField(hEl,23);syncTimeToHidden(true)});
  mEl.addEventListener('blur',()=>{normalizeTimeField(mEl,59,hEl.value.replace(/\D/g,'')!==''?'00':'');syncTimeToHidden(true)});
  hEl.addEventListener('keydown',e=>{
    if(e.key==='ArrowUp'){e.preventDefault();stepVal(hEl,23,1)}
    else if(e.key==='ArrowDown'){e.preventDefault();stepVal(hEl,23,-1)}
    else if(e.key==='ArrowRight'&&hEl.selectionStart===hEl.value.length&&hEl.selectionEnd===hEl.value.length){e.preventDefault();mEl.focus()}
  });
  mEl.addEventListener('keydown',e=>{
    if(e.key==='ArrowUp'){e.preventDefault();stepVal(mEl,59,1)}
    else if(e.key==='ArrowDown'){e.preventDefault();stepVal(mEl,59,-1)}
    else if((e.key==='Backspace'&&mEl.value==='')||(e.key==='ArrowLeft'&&mEl.selectionStart===0&&mEl.selectionEnd===0)){e.preventDefault();hEl.focus()}
  });
}
bindTimePair('#t-sh','#t-sm');
bindTimePair('#t-eh','#t-em');
$('#list').addEventListener('click',e=>{const c=e.target.closest('.c[data-id]');if(!c)return;const r=recs.find(x=>String(x.id)===c.dataset.id);if(r)edit(r)});
$('#list').addEventListener('keydown',e=>{if((e.key==='Enter'||e.key===' ')&&e.target.matches('.c[data-id]')){e.preventDefault();e.target.click()}});

/* ---------------- 设置 ---------------- */
let cfgSnap='';
const cfgState=()=>[$('#nm').value.trim(),$('#og').value.trim(),$('#ky').value.trim(),$('#rl').value,$('#jb').value.trim(),$('#asw').checked?'1':'0'].join('\u0001');
function syncKySub(){$('#ky-sub').textContent=$('#ky').value.trim()?'已填写':'免费定位不准时再填'}
function syncProf(){$('#jb-row').hidden=$('#rl').value!=='领导班子成员'}
function cfgOpen(){
  $('#nm').value=cfg.name||'';$('#og').value=cfg.org||DEF_ORG;$('#ky').value=cfg.key||'';
  $('#rl').value=ROLES.includes(cfg.rl)?cfg.rl:'普通员工';$('#jb').value=cfg.jb||'';
  $('#asw').checked=cfg.autoSavePh!==false;
  syncRl();syncProf();syncKySub();
  $('#cfg-adv').open=Boolean(cfg.key&&cfg.key.trim());
  cfgSnap=cfgState();
  openOv('#ov2');$('#ov2 .sc').scrollTop=0;
}
function syncActMenu(phMap=phCounts){
  const rs=inMonth(),mm=monNum(),n=rs.length,tot=recs.length;
  const phN=rs.reduce((a,r)=>a+(phMap[r.id]||0),0);
  $('#as-hd-exp').textContent=`导出 ${mm} 月报销资料`;
  $('#bx').disabled=!n;$('#bx-sub').textContent=n?`${n} 条记录`:'本月无记录';
  $('#bd').disabled=!n;$('#bd-sub').textContent=n?`${n} 份申报表`:'本月无记录';
  $('#bz').disabled=!n||!phN;$('#bz-sub').textContent=!n?'本月无记录':phN?`${phN} 张照片`:'本月无照片';
  $('#bsh').disabled=!tot;$('#bsh-sub').textContent=tot?`共 ${tot} 条可分享`:'暂无记录';
}
$('#bs').onclick=cfgOpen;
$('#bmore').onclick=()=>{
  if(exporting)return;
  syncActMenu();
  openOv('#ov-act');
  if(inMonth().length)refreshPhCounts().then(()=>{if(isOpen('#ov-act'))syncActMenu()});
};
$('#act-c').onclick=()=>closeOv('#ov-act');
$('#ov-act').addEventListener('click',e=>{if(e.target===$('#ov-act')||e.target.closest('.as-item:not(:disabled)'))closeOv('#ov-act')});
ovClose['#ov2']=async()=>{
  const sh=$('#ov2 .sh');if(sh)sh.style.transform='';
  if(cfgState()!==cfgSnap&&!await uiConfirm('设置修改尚未保存，确定放弃吗？',{ok:'放弃',danger:true}))return;
  pendingExport=null;closeOv('#ov2');
};
$('#cx2').onclick=()=>reqClose('#ov2');
$('#ky').addEventListener('input',syncKySub);
['#nm','#og'].forEach(s=>$(s).addEventListener('input',syncProf));$('#rl').onchange=syncProf;
$('#ok2').onclick=()=>{
  const nm=$('#nm').value.trim();
  cfg.name=nm;cfg.org=$('#og').value.trim()||DEF_ORG;cfg.key=$('#ky').value.trim();cfg.rl=$('#rl').value;cfg.jb=$('#jb').value.trim();
  cfg.autoSavePh=$('#asw').checked;
  if(!save())return;
  cfgSnap=cfgState();
  closeOv('#ov2');render();if(isOpen('#ovp'))pvDraw();
  const next=pendingExport;pendingExport=null;
  if(nm&&next){toast('设置已保存，继续导出…','info',1600);runExport(next);return}
  toast(nm?'设置已保存':'已保存，导出表格前请补充姓名',nm?'ok':'info');
};
$('#bk').onclick=async()=>{
  const data={format:'xiaxiang-backup',version:1,exportedAt:dtl(new Date()),recs,cfg};
  if(await out(new File([JSON.stringify(data,null,1)],`下乡记录备份-${ymd()}.json`,{type:'application/json'})))toast('已导出备份文件');
};
$('#rt').onclick=()=>$('#fi').click();
$('#fi').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  let d;try{d=JSON.parse(await f.text())}catch(x){return uiAlert('备份文件无法识别，请确认是有效的 JSON 文件')}
  if(!d||!Array.isArray(d.recs))return uiAlert('该文件中没有可恢复的记录');
  const list=d.recs.map(normRec).filter(Boolean),bad=d.recs.length-list.length;
  if(!await uiConfirm(`将用备份中的 ${list.length} 条记录覆盖当前全部 ${recs.length} 条记录${bad?`（另有 ${bad} 条格式无效将被忽略）`:''}。此操作不可撤销。`,{title:'恢复备份',ok:'覆盖恢复',danger:true}))return;
  const seen=new Set();
  list.forEach(r=>{if(!r.id||seen.has(r.id))r.id=newId();seen.add(r.id);lastId=Math.max(lastId,r.id)});
  recs=list;
  if(d.cfg&&typeof d.cfg==='object')cfg=Object.assign({},cfg,d.cfg);
  if(!save())return;
  closeOv('#ov2');render({anim:true});toast('已恢复备份数据');
};

/* ---------------- 照片：存储 ---------------- */
const db=new Promise((ok,no)=>{
  if(!window.indexedDB)return no(new Error('当前浏览器不支持本地照片存储'));
  const q=indexedDB.open('xx',1);
  q.onupgradeneeded=()=>{if(!q.result.objectStoreNames.contains('ph'))q.result.createObjectStore('ph',{keyPath:'id'})};
  q.onsuccess=()=>ok(q.result);q.onerror=()=>no(q.error);
});
db.catch(()=>{});
const tx=async(m,f)=>{const d=await db;return new Promise((ok,no)=>{
  const t=d.transaction('ph',m),r=f(t.objectStore('ph'));
  t.oncomplete=()=>ok(r.result);t.onerror=t.onabort=()=>no(t.error||r.error);
})};
const phAll=()=>tx('readonly',s=>s.getAll());
const phPut=p=>tx('readwrite',s=>s.put(p));
const phDel=id=>tx('readwrite',s=>s.delete(id));

/* ---------------- 照片：图像处理 ---------------- */
const loadImg=b=>new Promise((ok,no)=>{const i=new Image(),u=URL.createObjectURL(b);
  i.onload=()=>{URL.revokeObjectURL(u);ok(i)};i.onerror=()=>{URL.revokeObjectURL(u);no(new Error('图片无法解码'))};i.src=u});
const jpg=(c,q)=>new Promise((ok,no)=>c.toBlob(b=>b?ok(b):no(new Error('图片编码失败')),'image/jpeg',q));
function scaled(src,w,h,max){
  const k=Math.min(1,max/Math.max(w,h)),c=document.createElement('canvas');
  c.width=Math.max(1,Math.round(w*k));c.height=Math.max(1,Math.round(h*k));
  c.getContext('2d').drawImage(src,0,0,c.width,c.height);return c;
}
async function shrink(f,max=1600,q=.85){const i=await loadImg(f);return jpg(scaled(i,i.naturalWidth,i.naturalHeight,max),q)}
/* 绘制水印；thumb>0 时输出缩略图（省内存、加速列表） */
async function wm(p,thumb=0){
  if(p.nowm){if(!thumb)return p.blob;try{return await shrink(p.blob,thumb,.8)}catch(e){return p.blob}}
  const i=await loadImg(p.blob),c=scaled(i,i.naturalWidth,i.naturalHeight,2048);
  const x=c.getContext('2d');
  const fs=Math.max(16,Math.round(Math.min(c.width,c.height)/40)),lh=fs*1.5,pd=fs*.75,mg=fs*.9,lw=4*fs,vx=lw+fs*.7;
  x.font=`500 ${fs}px -apple-system,"PingFang SC","Microsoft YaHei",sans-serif`;x.textBaseline='middle';
  const maxV=Math.max(fs*4,c.width*.9-2*mg-2*pd-vx);
  const wrap=s=>String(s).split(/\r?\n/).filter(Boolean).flatMap(line=>{const o=[];let l='';for(const ch of line){if(l&&x.measureText(l+ch).width>maxV){o.push(l);l=ch}else l+=ch}if(l)o.push(l);return o});
  const R=[['拍摄时间',[String(p.time||'').replace(/-/g,'.').replace('T',' ')]]];
  if(p.addr){const L=wrap(p.addr);if(L.length)R.push(['地点',L])}
  if(p.lat!=null&&p.lng!=null)R.push(['经度',[`${Math.abs(p.lng).toFixed(6)}°${p.lng<0?'W':'E'}`]],['纬度',[`${Math.abs(p.lat).toFixed(6)}°${p.lat<0?'S':'N'}`]]);
  const n=R.reduce((a,r)=>a+r[1].length,0),vw=Math.max(...R.flatMap(r=>r[1].map(l=>x.measureText(l).width))),
    w=2*pd+vx+vw,h=n*lh+2*pd,bx=mg,by=c.height-mg-h,r=fs*.5;
  x.beginPath();x.moveTo(bx+r,by);x.arcTo(bx+w,by,bx+w,by+h,r);x.arcTo(bx+w,by+h,bx,by+h,r);x.arcTo(bx,by+h,bx,by,r);x.arcTo(bx,by,bx+w,by,r);x.closePath();
  x.fillStyle='rgba(255,255,255,.42)';x.fill();x.fillStyle='#111';let y=by+pd+lh/2;
  R.forEach(([k,L])=>{const s=k.split('');s.forEach((ch,j)=>x.fillText(ch,bx+pd+(s.length>1?j*(lw-fs)/(s.length-1):0),y));
    x.fillText(':',bx+pd+lw+fs*.1,y);L.forEach((l,j)=>x.fillText(l,bx+pd+vx,y+j*lh));y+=L.length*lh});
  if(thumb)return jpg(scaled(c,c.width,c.height,thumb),.8);
  return jpg(c,.88);
}
/* 读取 JPEG EXIF 中的拍摄时间与 GPS（相册导入时 lastModified 往往是导出时间而非拍摄时间） */
async function exif(f){
  try{
    const v=new DataView(await f.slice(0,256*1024).arrayBuffer());
    if(v.getUint16(0)!==0xFFD8)return null;
    let o=2;
    while(o+10<v.byteLength){
      const m=v.getUint16(o);if((m&0xFF00)!==0xFF00)break;
      if(m===0xFFDA)break;
      const len=v.getUint16(o+2);
      if(m===0xFFE1&&v.getUint32(o+4)===0x45786966)return parseTiff(v,o+10);
      o+=2+len;
    }
  }catch(e){}
  return null;
}
function parseTiff(v,t){
  const le=v.getUint16(t)===0x4949,u16=p=>v.getUint16(p,le),u32=p=>v.getUint32(p,le);
  if(u16(t+2)!==42)return null;
  const ifd=off=>{const n=u16(t+off),m={};for(let i=0;i<n;i++){const e=t+off+2+i*12;m[u16(e)]={cnt:u32(e+4),vo:e+8}}return m};
  const str=en=>{if(!en)return '';const p=en.cnt>4?t+u32(en.vo):en.vo;let s='';for(let i=0;i<en.cnt-1;i++){const c=v.getUint8(p+i);if(!c)break;s+=String.fromCharCode(c)}return s};
  const rat=en=>{if(!en)return null;const p=t+u32(en.vo),a=[];for(let i=0;i<en.cnt;i++){const d=u32(p+i*8+4);a.push(d?u32(p+i*8)/d:0)}return a};
  const r={},i0=ifd(u32(t+4));
  let ds='';
  if(i0[0x8769]){const ex=ifd(u32(i0[0x8769].vo));ds=str(ex[0x9003])||str(ex[0x9004])}
  ds=ds||str(i0[0x0132]);
  const m=/^(\d{4}):(\d{2}):(\d{2}) (\d{2}):(\d{2})/.exec(ds);
  if(m&&m[1]!=='0000')r.time=`${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}`;
  if(i0[0x8825]){
    const g=ifd(u32(i0[0x8825].vo)),la=rat(g[2]),lo=rat(g[4]);
    if(la&&lo&&la.length===3&&lo.length===3){
      let lat=la[0]+la[1]/60+la[2]/3600,lng=lo[0]+lo[1]/60+lo[2]/3600;
      if(str(g[1])==='S')lat=-lat;if(str(g[3])==='W')lng=-lng;
      if((lat||lng)&&Math.abs(lat)<=90&&Math.abs(lng)<=180){r.lat=lat;r.lng=lng}
    }
  }
  return r;
}

/* ---------------- 照片：定位与逆地理编码 ---------------- */
const geo=()=>new Promise(ok=>navigator.geolocation?navigator.geolocation.getCurrentPosition(q=>ok({lat:q.coords.latitude,lng:q.coords.longitude}),()=>ok(null),{enableHighAccuracy:true,timeout:10000,maximumAge:30000}):ok(null));
/* WGS-84 → GCJ-02（高德坐标系） */
function g2(lat,lng){const a=6378245,ee=0.00669342162296594323,P=Math.PI,S=Math.sin,x=lng-105,y=lat-35;
  let dl=-100+2*x+3*y+.2*y*y+.1*x*y+.2*Math.sqrt(Math.abs(x));dl+=(20*S(6*x*P)+20*S(2*x*P))*2/3+(20*S(y*P)+40*S(y/3*P))*2/3+(160*S(y/12*P)+320*S(y*P/30))*2/3;
  let dg=300+x+2*y+.1*x*x+.1*x*y+.1*Math.sqrt(Math.abs(x));dg+=(20*S(6*x*P)+20*S(2*x*P))*2/3+(20*S(x*P)+40*S(x/3*P))*2/3+(150*S(x/12*P)+300*S(x/30*P))*2/3;
  const rl=lat/180*P;let m=S(rl);m=1-ee*m*m;const sm=Math.sqrt(m);
  return[lat+dl*180/(a*(1-ee)/(m*sm)*P),lng+dg*180/(a/sm*Math.cos(rl)*P)]}
async function fetchJSON(u,ms=9000){
  const ac=window.AbortController?new AbortController():null,t=setTimeout(()=>ac&&ac.abort(),ms);
  try{const r=await fetch(u,ac?{signal:ac.signal}:{});if(!r.ok)throw new Error(r.status);return await r.json()}finally{clearTimeout(t)}
}
async function rev(lat,lng){try{
  if(cfg.key){const[a,b]=g2(lat,lng),j=await fetchJSON(`https://restapi.amap.com/v3/geocode/regeo?key=${encodeURIComponent(cfg.key)}&location=${b.toFixed(6)},${a.toFixed(6)}`);
    const s=j.regeocode&&j.regeocode.formatted_address;if(typeof s==='string'&&s)return s}
  const j=await fetchJSON(`https://nominatim.openstreetmap.org/reverse?format=jsonv2&accept-language=zh&lat=${lat}&lon=${lng}`);
  return String(j.display_name||'').split(/,\s*/).filter(s=>s&&!/^\d+$/.test(s)&&s!=='中国').reverse().join('');
}catch(e){return ''}}

/* ---------------- 照片：缩略图列表 ---------------- */
let tk=0;
function revokeIn(el){(el._urls||[]).forEach(u=>URL.revokeObjectURL(u));el._urls=[]}
async function thumbs(){
  const my=++tk,box=$('#th');let a=[];
  try{a=(await phAll()).filter(p=>p.rid==curId).sort((u,v)=>u.time<v.time?-1:u.time>v.time?1:u.id-v.id)}catch(e){}
  if(my!==tk)return;
  revokeIn(box);
  $('#ph-cnt').textContent=a.length?`${a.length} 张`:'';
  box.innerHTML=a.map((p,i)=>`<button type="button" class="tb sk" aria-label="查看${esc(p.type)}照片" style="animation-delay:${Math.min(i,8)*30}ms"><span class="tb-lb">${esc(p.type)}</span></button>`).join('');
  const els=[...box.children];
  els.forEach((d,i)=>d.onclick=()=>pv(a[i]));
  for(let i=0;i<a.length;i++){
    if(my!==tk)return;
    const d=els[i];
    try{
      const u=URL.createObjectURL(await wm(a[i],420));
      if(my!==tk){URL.revokeObjectURL(u);return}
      box._urls.push(u);
      const img=new Image();img.alt='';img.onload=()=>d.classList.remove('sk');img.onerror=()=>{d.classList.remove('sk');d.classList.add('err')};
      img.src=u;d.prepend(img);
    }catch(e){d.classList.remove('sk');d.classList.add('err')}
  }
}

/* ---------------- 照片：单张编辑 ---------------- */
let ph=null,phLoc=null,prevTk=0,phSnap='';
const phState=()=>[$('#pty').value,$('#wsw').checked?'1':'0',$('#pt').value.slice(0,16),$('#pa').value.trim()].join('\u0001');
function setPi(b){const i=$('#pi');if(i._u)URL.revokeObjectURL(i._u);i._u=b?URL.createObjectURL(b):'';if(b)i.src=i._u;else i.removeAttribute('src')}
function dropPh(){ph=null;phSnap='';closeOv('#ov3');setTimeout(()=>setPi(null),320)}
function pv(p){
  ph={...p};phLoc=null;
  const isNewCam=!ph.saved&&!ph.alb;
  $('#pty').value=ph.type;syncPty();$('#pt').value=ph.time||'';$('#pa').value=ph.addr||'';
  $('#pd-box').hidden=!ph.saved;$('#gw').hidden=false;$('#wsw').checked=!ph.nowm;$('#wmf').hidden=!!ph.nowm;
  $('#pasw-box').hidden=!isNewCam;$('#pasw').checked=cfg.autoSavePh!==false;$('#psave-box').hidden=isNewCam;$('#psave').textContent='存入相册';
  phSnap=phState();
  setPi(null);openOv('#ov3');$('#ov3 .sc').scrollTop=0;prev();
}
async function prev(){
  const p=ph;if(!p)return;
  p.type=$('#pty').value;p.time=$('#pt').value.slice(0,16)||p.time;p.addr=$('#pa').value.trim();
  p._wm=null;p._albumSaved=false;
  if(ph===p)$('#psave').textContent='存入相册';
  const my=++prevTk;
  try{const b=await wm(p);if(my===prevTk&&ph===p){p._wm=b;setPi(b)}}catch(e){if(my===prevTk&&ph===p)setPi(null)}
}
async function saveToAlbum(p,auto=false){
  const b=p._wm||await wm(p);
  const ext=p.nowm?(p.ext||'jpg'):'jpg';
  const name=`${(p.time||ymd()).slice(0,10)}_${p.type||'照片'}.${ext}`;
  const file=new File([b],name,{type:b.type||'image/jpeg'});
  if(navigator.canShare&&navigator.canShare({files:[file]})){
    try{await navigator.share({files:[file]});return 'ok'}
    catch(e){
      if(e&&e.name==='AbortError')return 'cancel';
      if(auto)return 'blocked';
    }
  }
  const u=URL.createObjectURL(file),a=document.createElement('a');
  a.href=u;a.download=file.name;a.rel='noopener';document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(u),60000);
  return 'download';
}
function fill(){
  const p=ph;if(!p)return Promise.resolve();if(phLoc)return phLoc;
  const btn=$('#pg'),ta=$('#pa'),before=ta.value;
  btn.classList.add('busy');ta.placeholder='正在定位…';
  phLoc=(async()=>{try{
    if(p.lat==null){
      const g=await geo();
      if(!g){if(ph===p)toast('无法获取定位，请检查定位权限或手动填写地址','err',3000);return}
      p.lat=g.lat;p.lng=g.lng;if(ph===p)await prev();
    }
    const a=await rev(p.lat,p.lng);
    if(ph!==p)return;
    if(a){if(ta.value===before){ta.value=a;await prev()}}
    else toast('已获取坐标，但未能解析地址，可手动填写','info',3000);
  }finally{btn.classList.remove('busy');ta.placeholder='水印地点（可手动修改）';phLoc=null}})();
  return phLoc;
}
async function pick(f){
  if(!f)return;
  let blob;try{blob=await shrink(f)}catch(e){return uiAlert('无法读取这张照片，请重试')}
  const d=new Date(),nw=!!cfg.nw;
  pv({id:newPhId(),rid:curId,type:$('#ty').value,blob,time:dtl(d),addr:'',lat:null,lng:null,alb:0,nowm:nw,saved:0});
  if(!nw)fill();
}
$('#cam').onclick=()=>$('#fc').click();
$('#alb').onclick=()=>$('#fa').click();
$('#fc').onchange=e=>{const f=e.target.files[0];e.target.value='';pick(f)};
$('#fa').onchange=e=>{const fs=[...e.target.files];e.target.value='';if(fs.length)bOpen(fs)};
ovClose['#ov3']=async()=>{
  if(ph&&(!ph.saved||phState()!==phSnap)){
    if(!await uiConfirm(ph.saved?'照片修改尚未保存，确定放弃吗？':'这张照片尚未保存，确定放弃吗？',{ok:'放弃',danger:true}))return;
  }
  dropPh();
};
$('#pc').onclick=()=>reqClose('#ov3');
$('#pt').onchange=prev;$('#pa').onchange=prev;$('#pa').addEventListener('input',debounce(prev,450));$('#pty').onchange=prev;
$('#pg').onclick=()=>fill();
$('#wsw').onchange=()=>{if(!ph)return;ph.nowm=!$('#wsw').checked;cfg.nw=ph.nowm;save();$('#wmf').hidden=ph.nowm;prev();if(!ph.nowm&&!ph.addr&&ph.lat==null)fill()};
$('#psave').onclick=async()=>{
  const p=ph,b=$('#psave');if(!p||b.disabled)return;
  b.disabled=true;
  try{
    if(phLoc)await phLoc.catch(()=>{});
    if(!p._wm)await prev();
    const res=await saveToAlbum(p,false);
    if(res==='ok'||res==='download'){
      p._albumSaved=true;
      if(ph===p)b.textContent='已存入相册（可再次存入）';
      if(res==='download')toast('已保存带水印照片');
    }
  }finally{b.disabled=false}
};
$('#po').onclick=async()=>{
  const p=ph,b=$('#po');if(!p||b.disabled)return;
  b.disabled=true;
  try{
    if(phLoc){b.classList.add('busy');await phLoc.catch(()=>{})}
    if(!p._wm)await prev();
    const wmSnap=p._wm;
    if(p.orig){if(p.nowm){p.blob=p.orig;p.ext=extOf(p.orig)}delete p.orig}
    const wasNew=!p.saved;p.saved=1;
    const toStore={...p};delete toStore._wm;delete toStore._albumSaved;
    try{await phPut(toStore)}catch(e){return uiAlert('照片保存失败：'+(e&&e.message||'存储不可用'))}
    if(wasNew&&!cur)edPhAdded=true;
    writeDraft();
    const shouldAuto=wasNew&&!p.alb&&!p._albumSaved&&$('#pasw').checked;
    dropPh();thumbs();refreshPhCounts();
    if(shouldAuto){
      const res=await saveToAlbum({...toStore,_wm:wmSnap},true);
      if(res==='blocked')toast('已保存，可点开照片“存入相册”','info',2600);
      else if(res==='cancel')toast('照片已保存，未存入相册','info',2200);
      else toast('照片已保存');
    }else toast('照片已保存');
  }finally{b.disabled=false;b.classList.remove('busy')}
};
$('#pd').onclick=async()=>{
  if(!ph)return;
  if(!await uiConfirm('确定删除这张照片吗？',{ok:'删除',danger:true}))return;
  try{await phDel(ph.id)}catch(e){}
  dropPh();thumbs();refreshPhCounts();toast('照片已删除');
};

/* ---------------- 照片：相册批量导入 ---------------- */
let bf=[],bl=null;
function bOpen(fs){
  bf=fs;bl=null;
  $('#bty').textContent=$('#ty').value;$('#bsw').checked=!cfg.nw;$('#bwf').hidden=!!cfg.nw;$('#bad').value='';
  $('#bt').textContent=`导入 ${fs.length} 张照片`;
  const box=$('#bth');revokeIn(box);
  box.innerHTML=fs.slice(0,9).map((f,i)=>`<div class="tb sk" style="animation-delay:${i*30}ms"><img alt=""></div>`).join('')
    +(fs.length>9?`<div class="tb" style="display:flex;align-items:center;justify-content:center;font-size:12px;color:var(--t2)">…共 ${fs.length} 张</div>`:'');
  box.querySelectorAll('img').forEach((img,i)=>{const u=URL.createObjectURL(fs[i]);box._urls.push(u);
    img.onload=()=>img.parentNode.classList.remove('sk');
    img.onerror=()=>{img.parentNode.classList.remove('sk');img.parentNode.classList.add('err')};img.src=u});
  openOv('#ov4');
}
ovClose['#ov4']=()=>{if($('#bo').disabled)return;closeOv('#ov4');setTimeout(()=>revokeIn($('#bth')),320)};
$('#bc').onclick=()=>reqClose('#ov4');
$('#bsw').onchange=()=>{cfg.nw=!$('#bsw').checked;save();$('#bwf').hidden=cfg.nw};
$('#bg').onclick=async()=>{
  const b=$('#bg');if(b.classList.contains('busy'))return;b.classList.add('busy');
  try{
    const g=await geo();if(!g){toast('无法获取定位，请检查定位权限或手动填写地址','err',3000);return}
    bl=g;const a=await rev(g.lat,g.lng);
    if(a)$('#bad').value=a;else toast('已获取坐标，但未能解析地址，可手动填写','info',3000);
  }finally{b.classList.remove('busy')}
};
$('#bo').onclick=async()=>{
  const b=$('#bo'),c=$('#bc');if(b.disabled)return;
  const nw=!!cfg.nw,ad=nw?'':$('#bad').value.trim(),ty=$('#ty').value;
  b.disabled=true;c.disabled=true;b.classList.add('busy');let ok=0,fail=0;
  try{
    for(let k=0;k<bf.length;k++){
      const f=bf[k];b.textContent=`${k+1}/${bf.length}`;
      try{
        const ex=await exif(f),d=new Date(f.lastModified||Date.now());
        const lat=ex&&ex.lat!=null?ex.lat:(bl?bl.lat:null),lng=ex&&ex.lng!=null?ex.lng:(bl?bl.lng:null);
        await phPut({id:newPhId(),rid:curId,type:ty,blob:nw?f:await shrink(f),time:(ex&&ex.time)||dtl(d),addr:ad,lat,lng,alb:1,nowm:nw,ext:nw?extOf(f):'jpg',saved:1});
        ok++;
      }catch(e){fail++}
    }
  }finally{
    b.disabled=false;c.disabled=false;b.classList.remove('busy');b.textContent='导入';
  }
  if(ok&&!cur)edPhAdded=true;
  if(ok)writeDraft();
  ovClose['#ov4']();thumbs();refreshPhCounts();
  if(fail)uiAlert(`成功导入 ${ok} 张，另有 ${fail} 张无法读取（可能是不支持的格式）。`);else toast(`已导入 ${ok} 张照片`);
};

/* ---------------- 导出：通用 ---------------- */
async function out(f){
  if(navigator.canShare&&navigator.canShare({files:[f]})){
    try{await navigator.share({files:[f]});return true}catch(e){if(e&&e.name==='AbortError')return false}
  }
  const u=URL.createObjectURL(f),a=document.createElement('a');
  a.href=u;a.download=f.name;a.rel='noopener';document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(u),60000);return true;
}
const scripts={};
function loadScript(src){
  if(!scripts[src])scripts[src]=new Promise((ok,no)=>{const s=document.createElement('script');s.src=src;s.async=true;
    s.onload=ok;s.onerror=()=>{delete scripts[src];s.remove();no(new Error('load'))};document.head.appendChild(s)});
  return scripts[src];
}
async function needJSZip(){
  if(window.JSZip)return;
  for(const u of JSZIP_SRC){try{await loadScript(u);if(window.JSZip)return}catch(e){}}
  throw new Error('压缩组件加载失败，请联网后重试');
}
async function needExcel(){
  if(window.ExcelJS)return;
  for(const u of EXCEL_SRC){try{await loadScript(u);if(window.ExcelJS)return}catch(e){}}
  throw new Error('Excel 组件加载失败，请联网后重试');
}
let pendingExport=null,exporting=false;
function needName(resumeFn){
  if(cfg.name)return true;
  if(resumeFn)pendingExport=resumeFn;
  uiAlert('请先在“设置”里填写姓名，导出的表格需要用到。').then(cfgOpen);
  return false;
}
async function runExport(fn){
  if(exporting)return;
  exporting=true;
  const b=$('#bmore'),sp=b&&b.querySelector('span');
  if(b){b.disabled=true;b.classList.add('busy')}
  if(sp)sp.textContent='导出中…';
  try{await fn()}
  catch(e){console.error(e);hideToast();uiAlert('操作失败：'+(e&&e.message||e))}
  finally{
    exporting=false;
    if(b){b.disabled=false;b.classList.remove('busy')}
    if(sp)sp.textContent='导出与分享';
  }
}
function guard(btn,fn){
  return async()=>{
    if(btn.classList.contains('busy'))return;
    const t=setTimeout(()=>btn.classList.add('busy'),120);
    try{await fn()}catch(e){console.error(e);hideToast();uiAlert('操作失败：'+(e&&e.message||e))}
    finally{clearTimeout(t);btn.classList.remove('busy')}
  };
}

/* ---------------- 导出：Excel 汇总表 ---------------- */
const HEAD=['序号','姓名','下乡起止时间','具体事由','交通方式\n（公共交通、私车、公车）','车牌号\n（私车、公车填写）','是否\n车辆提供者','随行人员\n（车辆提供者填写）','交通补贴\n/元','伙食补贴\n/元','补贴小计\n/元','天数','备注'];
const COLW=[6.1,9.3,35.4,29,11.3,14.4,13,26.1,11.4,11.3,10.9,18.9,19];
const NOTE='备注：使用或乘坐公车不享受交通补贴，使用或乘坐私车交通补贴统一补贴给车辆提供者。';
async function exp(){
  if(!needName(exp))return;
  const rs=inMonth();if(!rs.length){uiAlert('该月份没有记录');return}
  toast('正在生成 Excel…','busy',0);
  await needExcel();
  const mm=monNum(),n=rs.length,t=3+n,wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Sheet1');
  ws.pageSetup={paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,printTitlesRow:'2:2'};
  COLW.forEach((w,i)=>ws.getColumn(i+1).width=w);
  const T='Times New Roman',S='宋体',FS='仿宋';
  const put=(a,v,f,sz=14)=>{const c=ws.getCell(a);c.value=v;c.font={name:f,size:sz}};
  const lines=(s,w)=>String(s||'').split('\n').reduce((a,l)=>a+Math.max(1,Math.ceil(l.length/w)),0);
  ws.mergeCells('A1:M1');put('A1',`${org()}${mm}月份下乡汇总表`,S,24);ws.getRow(1).height=40;
  HEAD.forEach((h,i)=>put(String.fromCharCode(65+i)+'2',h,T));
  ws.getRow(2).height=75;
  const dy={'私车':0,'公车':0,'公共交通':0};
  rs.forEach((r,i)=>{
    const k=3+i,pub=r.md==='公共交通';
    put('A'+k,i+1,T);if(!i)put('B'+k,cfg.name,FS)
    put('C'+k,`${cn(r.s)}至\n${cn(r.e)}`,T);put('D'+k,r.rs,FS);put('E'+k,r.md,FS);
    put('F'+k,pub?'':r.pl,S);put('G'+k,pub?'':r.md==='公车'?'否':r.pv,S);put('H'+k,r.cp,FS);
    put('I'+k,num(r.tf),T);put('J'+k,num(r.ml),T);
    put('K'+k,{formula:`SUM(I${k}:J${k})`,result:sub(r)},T);
    put('L'+k,num(r.dy),T);put('M'+k,r.nt,S);
    if(MODES.includes(r.md))dy[r.md]+=num(r.dy);
    ws.getRow(k).height=Math.max(2,lines(r.rs,14),lines(r.nt,9),lines(r.cp,12))*18.75;
  });
  if(n>1)ws.mergeCells(`B3:B${2+n}`);
  ws.mergeCells(`C${t}:H${t}`);put('C'+t,'小计',T);
  const sm={I:round2(rs.reduce((a,r)=>a+num(r.tf),0)),J:round2(rs.reduce((a,r)=>a+num(r.ml),0)),K:round2(rs.reduce((a,r)=>a+sub(r),0))};
  ['I','J','K'].forEach(c=>put(c+t,{formula:`SUM(${c}3:${c}${t-1})`,result:sm[c]},T));
  put('L'+t,`私车：${fmtN(dy['私车'])}天，\n公车：${fmtN(dy['公车'])}天，\n公共交通：${fmtN(dy['公共交通'])}天。`,FS);ws.getRow(t).height=78;
  ws.mergeCells(`A${t+1}:M${t+7}`);
  put('A'+(t+1),'汇总人签字：'+' '.repeat(46)+'公司分管领导签字：'+' '.repeat(39)+'单位负责人签字：',T);
  for(let i=1;i<=7;i++)ws.getRow(t+i).height=15;
  ws.mergeCells(`A${t+8}:M${t+8}`);
  put('A'+(t+8),NOTE,FS,16);ws.getRow(t+8).height=20.25;
  const bd={style:'thin'};
  for(let r=1;r<=t+8;r++)for(let c=1;c<=13;c++){const x=ws.getCell(r,c);
    x.alignment={horizontal:'center',vertical:'middle',wrapText:true};
    if(r>=2&&r<=t+7)x.border={top:bd,left:bd,bottom:bd,right:bd}}
  const buf=await wb.xlsx.writeBuffer();
  hideToast();
  const f=new File([buf],`${safeName(cfg.name)}${mm}月份下乡汇总表.xlsx`,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  if(await out(f))toast('已生成 Excel 汇总表');
}

/* ---------------- 导出：照片压缩包 ---------------- */
async function zipOut(){
  if(!needName(zipOut))return;
  toast('正在准备照片…','busy',0);
  await needJSZip();
  const rs=inMonth(),all=await phAll(),mm=monNum(),nm=safeName(cfg.name),days={};
  rs.forEach(r=>all.filter(p=>p.rid==r.id).forEach(p=>(days[r.s.slice(0,10)]=days[r.s.slice(0,10)]||[]).push({...p,per:+r.s.slice(11,13)<12?'上午':'下午'})));
  const total=Object.values(days).reduce((a,x)=>a+x.length,0);
  if(!total){hideToast();uiAlert('该月份没有照片');return}
  const z=new JSZip(),dir=z.folder(`${nm}${mm}月份下乡照片`),used=new Set();let n=0;
  for(const d of Object.keys(days).sort()){
    const g={};
    days[d].sort((u,v)=>u.time<v.time?-1:u.time>v.time?1:u.id-v.id).forEach(p=>(g[p.type]=g[p.type]||[]).push(p));
    for(const k in g){
      const a=g[k],u=k!=='加油'&&a.length>1&&new Set(a.map(p=>p.per)).size===a.length;
      for(const [i,p] of a.entries()){
        toast(`正在处理照片 ${n+1}/${total}…`,'busy',0);
        const ext=p.nowm?(p.ext||'jpg'):'jpg';
        let base=`${d}_${u?p.per+k:k+(a.length>1?i+1:'')}`,name=`${base}.${ext}`,j=2;
        while(used.has(name))name=`${base}(${j++}).${ext}`;
        used.add(name);
        try{dir.file(name,await wm(p));n++}catch(e){}
      }
    }
  }
  if(!n){hideToast();uiAlert('照片读取失败，未能生成压缩包');return}
  toast('正在压缩…','busy',0);
  const blob=await z.generateAsync({type:'blob'});
  hideToast();
  if(await out(new File([blob],`${nm}${mm}月份下乡照片.zip`,{type:'application/zip'})))toast(`已打包 ${n} 张照片`);
}

/* ---------------- 表单模板（Word 与 HTML 预览共用） ---------------- */
const xmlT=s=>esc(String(s??'').replace(/\r\n?/g,'\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,''));
const WD={
  para:(s,o={})=>`<w:p><w:pPr>${o.pb?'<w:pageBreakBefore/>':''}<w:spacing w:before="0" w:after="${o.a||0}" w:line="360" w:lineRule="auto"/><w:jc w:val="${o.j||'left'}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>${o.b?'<w:b/>':''}<w:sz w:val="${o.s||24}"/></w:rPr>${xmlT(s).split('\n').map(l=>`<w:t xml:space="preserve">${l}</w:t>`).join('<w:br/>')}</w:r></w:p>`,
  tc:(w,L,o={})=>`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.sp?`<w:gridSpan w:val="${o.sp}"/>`:''}${o.vm?`<w:vMerge${o.vm==='r'?' w:val="restart"':''}/>`:''}<w:vAlign w:val="center"/></w:tcPr>${[].concat(L).map(l=>WD.para(l,{j:o.j||'center'})).join('')}</w:tc>`,
  tr:(h,c)=>`<w:tr><w:trPr><w:trHeight w:val="${h}" w:hRule="atLeast"/></w:trPr>${c}</w:tr>`,
  tbl:(g,rows)=>`<w:tbl><w:tblPr><w:tblW w:w="${g.reduce((a,b)=>a+b)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${['top','left','bottom','right','insideH','insideV'].map(s=>`<w:${s} w:val="single" w:sz="6" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${g.map(w=>`<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`
};
const HT={
  para:(s,o={})=>`<p style="margin:0 0 ${(o.a||0)/15}px;text-align:${o.j||'left'};font-size:${(o.s||24)*2/3}px;line-height:1.5;white-space:pre-wrap;${o.b?'font-weight:bold':''}">${esc(s).replace(/([\u2611\u2610])/g,'$1&#xFE0E;')||'&nbsp;'}</p>`,
  tc:(w,L,o={})=>o.vm==='c'?'':`<td style="border-right:var(--bdw,1px) solid #000;border-bottom:var(--bdw,1px) solid #000;padding:2px 4px;vertical-align:middle;word-break:break-word"${o.sp?` colspan="${o.sp}"`:''}${o.vm==='r'?' rowspan="2"':''}>${[].concat(L).map(l=>HT.para(l,{j:o.j||'center'})).join('')}</td>`,
  tr:(h,c)=>`<tr style="height:${h/15}px">${c}</tr>`,
  tbl:(g,rows)=>`<table style="border-collapse:separate;border-spacing:0;border-top:var(--bdw,1px) solid #000;border-left:var(--bdw,1px) solid #000;table-layout:fixed;width:${g.reduce((a,b)=>a+b)/15}px;margin:0 auto"><colgroup>${g.map(w=>`<col style="width:${w/15}px">`).join('')}</colgroup>${rows}</table>`
};
const ck=b=>b?'\u2611':'\u2610';
const G1=[2000,2500,1700,2872],G2=[1800,2900,1500,2872],G3=[1800,2400,1800,3072];
const span=r=>sameDay(r)?`${dt(r.s)}${tm(r.s)}至${tm(r.e)}`:`${cn(r.s)}至${cn(r.e)}`;
function formA(r,i,R){const{para,tc,tr,tbl}=R;
  return para('附件1',{s:21,pb:i>0})+para(`${org()}下乡申请表`,{j:'center',s:36,b:1,a:200})+tbl(G1,
    tr(560,tc(2000,'申请人')+tc(2500,cfg.name)+tc(1700,'申请时间')+tc(2872,dt(r.s)))+
    tr(560,tc(2000,'下乡地点')+tc(2500,r.ad)+tc(1700,'公里数')+tc(2872,''))+
    tr(560,tc(2000,'详细时间')+tc(7072,sameDay(r)?`${tm(r.s)}出发 — ${tm(r.e)}返回`:`${cn(r.s)}出发 — ${cn(r.e)}返回`,{sp:3}))+
    tr(1400,tc(2000,'下乡事由')+tc(7072,r.rs,{sp:3,j:'left'}))+
    tr(1300,tc(2000,'使用车辆')+tc(2500,[ck(r.md==='公共交通')+'公共交通',ck(r.md==='私车')+'私车',ck(r.md==='公车')+'公车'],{j:'left'})+tc(1700,'车 牌')+tc(2872,r.md==='公共交通'?'':r.pl))+
    tr(1800,tc(2000,cfg.rl==='科室负责人'?'分管领导意见':'科室负责人意见')+tc(7072,'',{sp:3})));
}
function formB(r,i,R){const{para,tc,tr,tbl}=R;
  return para('附件3',{s:21,pb:i>0})+para(`${org()}下乡补助审批表`,{j:'center',s:36,b:1,a:200})+tbl(G3,
    tr(560,tc(1800,'下乡人')+tc(2400,cfg.name)+tc(1800,'下乡时间')+tc(3072,span(r)))+
    tr(900,tc(1800,'下乡事由')+tc(7272,r.rs,{sp:3,j:'left'}))+
    tr(700,tc(1800,'下乡行程')+tc(7272,r.ad,{sp:3,j:'left'}))+
    tr(560,tc(1800,'用车情况',{vm:'r'})+tc(7272,'公司派车或经公司批准租车'+ck(r.md==='公车'),{sp:3}))+
    tr(560,tc(1800,'',{vm:'c'})+tc(7272,'接待单位提供车辆'+ck(0)+'\u3000\u3000私车'+ck(r.md==='私车'),{sp:3}))+
    tr(560,tc(1800,'用餐补助')+tc(2400,fmtN(num(r.ml))+'元')+tc(1800,'交通补助')+tc(3072,fmtN(num(r.tf))+'元'))+
    tr(560,tc(1800,'报销金额合计')+tc(7272,fmtN(sub(r))+'元',{sp:3,j:'left'}))+
    tr(900,tc(1800,'其他事项说明')+tc(7272,r.ot,{sp:3,j:'left'}))+
    tr(700,tc(1800,'下乡人签字')+tc(2400,'')+tc(1800,'证明人签字')+tc(3072,''))+
    tr(900,tc(1800,'分管领导签字')+tc(7272,'',{sp:3}))+
    tr(560,tc(9072,'备注：本表由下乡人如实填报，并对真实性负责。',{sp:4,j:'left'})));
}
function formC(r,i,R){const{para,tc,tr,tbl}=R;
  return para('附件2',{s:21,pb:i>0})+para(`${org()}领导班子成员下乡报备表`,{j:'center',s:36,b:1,a:200})+tbl(G2,
    tr(700,tc(1800,'姓名（签字）')+tc(2900,'')+tc(1500,'职务')+tc(2872,cfg.jb))+
    tr(700,tc(1800,'下乡时间')+tc(2900,span(r))+tc(1500,'随行人数')+tc(2872,''))+
    tr(1400,tc(1800,'下乡事由')+tc(7272,r.rs,{sp:3,j:'left'}))+
    tr(700,tc(1800,'使用车辆')+tc(7272,ck(r.md==='公共交通')+'公共交通\u3000\u3000'+ck(r.md==='私车')+'私车\u3000\u3000'+ck(r.md==='公车')+'公车',{sp:3})));
}
const XH='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
function docx(body){
  const z=new JSZip();
  z.file('[Content_Types].xml',XH+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels',XH+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/document.xml',XH+`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  return z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
async function formsOut(){
  if(!needName(formsOut))return;
  const rs=inMonth();if(!rs.length){uiAlert('该月份没有记录');return}
  toast('正在生成申报表…','busy',0);
  await needJSZip();
  const z=new JSZip(),mm=monNum();
  if(cfg.rl==='领导班子成员')z.file('领导班子成员下乡报备表.docx',await docx(rs.map((r,i)=>formC(r,i,WD)).join('')));
  else z.file('下乡申请表.docx',await docx(rs.map((r,i)=>formA(r,i,WD)).join('')));
  z.file('下乡补助审批表.docx',await docx(rs.map((r,i)=>formB(r,i,WD)).join('')));
  const blob=await z.generateAsync({type:'blob'});
  hideToast();
  if(await out(new File([blob],`${safeName(cfg.name)}${mm}月份下乡申报表.zip`,{type:'application/zip'})))toast('已生成申报表 Word 压缩包');
}
$('#bx').onclick=()=>runExport(exp);
$('#bz').onclick=()=>runExport(zipOut);
$('#bd').onclick=()=>runExport(formsOut);

/* ---------------- 预览 ---------------- */
function sumHTML(rs){
  const n=rs.length,dy={'私车':0,'公车':0,'公共交通':0},td=(v,x='')=>`<td${x?' '+x:''}>${esc(v)}</td>`,sm=f=>round2(rs.reduce((a,r)=>a+f(r),0));
  const b=rs.map((r,i)=>{const pub=r.md==='公共交通';if(MODES.includes(r.md))dy[r.md]+=num(r.dy);
    const nm=i?'':td(cfg.name,n>1?`rowspan="${n}" class="f-f sum-merge"`:'class="f-f"');
    return `<tr data-id="${r.id}">${td(i+1,'class="f-t"')}${nm}${td(`${cn(r.s)}至\n${cn(r.e)}`,'class="f-t"')}${td(r.rs,'class="f-f"')}${td(r.md,'class="f-f"')}${td(pub?'':r.pl,'class="f-s"')}${td(pub?'':r.md==='公车'?'否':r.pv,'class="f-s"')}${td(r.cp,'class="f-f"')}${td(num(r.tf),'class="f-t"')}${td(num(r.ml),'class="f-t"')}${td(sub(r),'class="f-t"')}${td(num(r.dy),'class="f-t"')}${td(r.nt,'class="f-s"')}</tr>`}).join('');
  return `<div class="sum-paper" style="width:${Math.round(COLW.reduce((a,c)=>a+c)*7)+48}px"><div style="text-align:center;font:400 32px var(--f-song);padding:12px">${esc(org())}${monNum()}月份下乡汇总表</div>`
    +`<table class="st"><colgroup>${COLW.map(w=>`<col style="width:${Math.round(w*7)}px">`).join('')}</colgroup><tr style="height:100px">${HEAD.map(h=>td(h,'class="f-t"')).join('')}</tr>${b}`
    +`<tr style="height:104px">${td('')}${td('')}${td('小计','colspan="6" class="f-t"')}${td(sm(r=>num(r.tf)),'class="f-t"')}${td(sm(r=>num(r.ml)),'class="f-t"')}${td(sm(sub),'class="f-t"')}${td(`私车：${fmtN(dy['私车'])}天，\n公车：${fmtN(dy['公车'])}天，\n公共交通：${fmtN(dy['公共交通'])}天。`,'class="f-f"')}${td('')}</tr>`
    +`<tr><td colspan="13" class="f-t" style="height:140px;white-space:pre">汇总人签字：${' '.repeat(30)}公司分管领导签字：${' '.repeat(26)}单位负责人签字：</td></tr></table>`
    +`<p style="font:21px var(--f-fang);text-align:center;margin:10px 0 0">${NOTE}</p></div>`;
}
/* 用 transform 缩放（而非 zoom），并按缩放比例补偿线宽，保证 iPhone 上框线清晰 */
function fitStage(st,inner,z,bw){
  st.style.setProperty('--bdw',bw+'px');st.firstElementChild.style.transform=`scale(${z})`;
  st.style.width=Math.ceil(inner.offsetWidth*z)+'px';st.style.height=Math.ceil(inner.offsetHeight*z)+'px';
}
let pidx=0,pvZoomed=false;
function pvDraw(dir=0){
  const rs=inMonth(),k=$('#pvk').value,c=$('#pvc'),w=Math.max(240,c.clientWidth-24);
  $('#pv-exp').textContent=k==='下乡汇总表'?'导出 Excel':'导出申报表';
  const warn=!cfg.name?`<div class="pv-warn"><span>尚未填写姓名，表内姓名栏为空</span><button type="button" id="pv-setnm">去填写</button></div>`:'';
  if(!rs.length){
    c.innerHTML=warn+'<div class="empty"><svg class="ic empty-svg" aria-hidden="true" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/></svg><h2>该月份没有可预览的记录</h2><p>请先新增下乡记录后再查看汇总表或申报表</p></div>';
    $('#pvn').hidden=true;$('#pv-exp').disabled=true;
    const sb=$('#pv-setnm');if(sb)sb.onclick=cfgOpen;
    return;
  }
  $('#pv-exp').disabled=false;
  if(k==='下乡汇总表'){
    $('#pvn').hidden=true;
    c.innerHTML=warn+`<div class="pv-tip"><span>${pvZoomed?'点击任意行可直接编辑':'左右滑动查看各列 · 点击行可编辑'}</span><div class="pv-acts"><button type="button" id="pv-zm">${pvZoomed?'放大查看':'查看全表'}</button></div></div><div class="pv-scroll"><div class="pv-stage"><div class="pv-scale">${sumHTML(rs)}</div></div></div>`;
    const sb=$('#pv-setnm');if(sb)sb.onclick=cfgOpen;
    const st=c.querySelector('.pv-stage'),inner=st.querySelector('.sum-paper'),fit=Math.min(1,w/inner.offsetWidth),z=pvZoomed?fit:Math.max(.52,fit);
    fitStage(st,inner,z,z<.35?2.5:z<.7?2:1);
    $('#pv-zm').onclick=()=>{pvZoomed=!pvZoomed;pvDraw()};
    return;
  }
  pidx=Math.max(0,Math.min(pidx,rs.length-1));
  const f=k==='下乡补助审批表'?formB:k.startsWith('领导')?formC:formA;
  c.innerHTML=warn+`<div class="pv-tip"><span>${pvZoomed?'拖动查看细节':'左右滑动可切换上/下一份'}</span><div class="pv-acts"><button type="button" id="pve">编辑此条</button><button type="button" id="pv-zm">${pvZoomed?'适应屏幕':'放大查看'}</button></div></div><div class="pv-stage${dir>0?' pg-l':dir<0?' pg-r':''}"><div class="pv-scale"><div class="pgx">${f(rs[pidx],0,HT)}</div></div></div>`;
  const sb=$('#pv-setnm');if(sb)sb.onclick=cfgOpen;
  const st=c.querySelector('.pv-stage'),inner=st.querySelector('.pgx'),fit=Math.min(1,w/inner.offsetWidth),z=pvZoomed?Math.max(.88,fit):fit;
  fitStage(st,inner,z,z<.65?2:1);
  $('#pve').onclick=()=>{const r=inMonth()[pidx];if(r){closeOv('#ovp');edit(r)}};
  $('#pv-zm').onclick=()=>{pvZoomed=!pvZoomed;pvDraw()};
  $('#pvn').hidden=false;
  $('#pvl').textContent=`第 ${pidx+1} / ${rs.length} 份`;
  $('#pvp').disabled=pidx<=0;$('#pvx').disabled=pidx>=rs.length-1;
}
function pvGo(d){const n=inMonth().length,i=pidx+d;if(i<0||i>=n)return;pidx=i;pvDraw(d);$('#pvc').scrollTop=0}
$('#bv').onclick=()=>{
  const appName=cfg.rl==='领导班子成员'?'领导班子成员下乡报备表':'下乡申请表';
  const appBtn=$('#pvk-app');
  if(appBtn){appBtn.dataset.v=appName;appBtn.textContent=cfg.rl==='领导班子成员'?'报备表':'申请表'}
  $('#pvk').innerHTML=['下乡汇总表',appName,'下乡补助审批表'].map(k=>`<option>${k}</option>`).join('');
  syncPvk();
  pidx=0;pvZoomed=false;openOv('#ovp');$('#pvc').scrollTop=0;pvDraw();
};
$('#pvk').onchange=()=>{pidx=0;pvZoomed=false;$('#pvc').scrollTop=0;pvDraw()};
$('#pvb').onclick=()=>closeOv('#ovp');
$('#pvp').onclick=()=>pvGo(-1);
$('#pvx').onclick=()=>pvGo(1);
$('#pv-exp').onclick=guard($('#pv-exp'),()=>runExport(()=>$('#pvk').value==='下乡汇总表'?exp():formsOut()));
$('#pvc').addEventListener('click',e=>{if(e.target.closest('td.sum-merge'))return;const tr=e.target.closest('tr[data-id]');if(!tr)return;const r=recs.find(x=>String(x.id)===tr.dataset.id);if(r){closeOv('#ovp');edit(r)}});
{let p0=null;const c=$('#pvc');
  c.addEventListener('touchstart',e=>{if($('#pvk').value==='下乡汇总表'||pvZoomed||e.touches.length!==1){p0=null;return}p0=[e.touches[0].clientX,e.touches[0].clientY]},{passive:true});
  c.addEventListener('touchend',e=>{if(!p0)return;const t=e.changedTouches[0],dx=t.clientX-p0[0],dy=t.clientY-p0[1];p0=null;
    if(Math.abs(dx)>60&&Math.abs(dx)>Math.abs(dy)*1.6)pvGo(dx<0?1:-1)},{passive:true});
}
window.addEventListener('resize',debounce(()=>{if(isOpen('#ovp'))pvDraw()},160));

/* ---------------- 分享 ---------------- */
let shScope='month',shSel=new Set();
const shPool=()=>shScope==='month'?inMonth():[...recs].sort((a,b)=>a.s<b.s?1:a.s>b.s?-1:0);
const CHK='<span class="pick-chk"><svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></svg></span>';
function renderSh(){
  const pool=shPool();
  segSet($('#sh-scope'),shScope);
  $('#sh-list').innerHTML=pool.length?pool.map(r=>`<div class="pick-item${shSel.has(r.id)?' on':''}" data-id="${r.id}" role="checkbox" tabindex="0" aria-checked="${shSel.has(r.id)}">${CHK}
      <div class="pick-m"><div class="pick-t">${esc(r.s.slice(0,10))} · ${esc(r.ad||r.rs)}</div>
      <div class="pick-s">${esc(r.rs)} · ${esc(r.md)}${r.pl?' '+esc(r.pl):''} · ¥${fmtN(sub(r))}</div></div></div>`).join('')
    :'<div class="empty" style="padding:32px 16px"><p>当前范围暂无可分享的记录</p></div>';
  const allOn=pool.length>0&&pool.every(r=>shSel.has(r.id));
  $('#sh-all').textContent=allOn?'取消全选':'全选';
  $('#sh-ok').textContent=`分享 (${shSel.size})`;$('#sh-ok').disabled=shSel.size===0;
}
$('#bsh').onclick=()=>{
  if(!recs.length){toast('还没有可分享的记录','info');return}
  shScope='month';shSel=new Set(inMonth().map(r=>r.id));
  if(!shSel.size){shScope='all';shSel=new Set(recs.map(r=>r.id))}
  renderSh();openOv('#ov-sh');$('#ov-sh .sc').scrollTop=0;
};
$('#sh-c').onclick=()=>closeOv('#ov-sh');
$('#sh-scope').onclick=e=>{const b=e.target.closest('button[data-v]');if(!b||b.dataset.v===shScope)return;shScope=b.dataset.v;renderSh()};
$('#sh-all').onclick=()=>{const pool=shPool(),allOn=pool.length>0&&pool.every(r=>shSel.has(r.id));pool.forEach(r=>allOn?shSel.delete(r.id):shSel.add(r.id));renderSh()};
$('#sh-list').onclick=e=>{const it=e.target.closest('.pick-item');if(!it)return;const id=Number(it.dataset.id);shSel.has(id)?shSel.delete(id):shSel.add(id);renderSh()};
$('#sh-list').addEventListener('keydown',e=>{if(e.key!=='Enter'&&e.key!==' ')return;const it=e.target.closest('.pick-item');if(!it)return;e.preventDefault();it.click()});
$('#sh-ok').onclick=async()=>{
  const chosen=sortRecs(recs.filter(r=>shSel.has(r.id)));
  if(!chosen.length)return toast('请先选择要分享的记录','info');
  const pkg={format:'xiaxiang-share',version:1,exportedAt:new Date().toISOString().slice(0,19),from:{name:cfg.name||'',org:cfg.org||''},recs:chosen};
  const ok=await out(new File([JSON.stringify(pkg,null,2)],`下乡记录分享${cfg.name?'-'+safeName(cfg.name):''}-${ymd()}.json`,{type:'application/json'}));
  if(ok){closeOv('#ov-sh');toast(`已导出 ${chosen.length} 条记录分享文件`)}
};

/* ---------------- 冲突检测与合并导入 ---------------- */
const isOverlap=(a,b)=>Boolean(a&&b&&a.s&&a.e&&b.s&&b.e&&a.s<b.e&&b.s<a.e);
function findConflicts(item,list,excludeId=null,checkId=true){
  const byId=[],byTime=[];
  for(const r of list){
    if(excludeId!=null&&String(r.id)===String(excludeId))continue;
    if(checkId&&item.id&&String(r.id)===String(item.id))byId.push(r);
    else if(isOverlap(item,r))byTime.push(r);
  }
  return {byId,byTime,all:[...byId,...byTime]};
}
let imData=[],imSel=new Set(),imDupMode='skip',imBad=0,imFrom={name:'未署名',org:''};
function renderIm(){
  const comp=$('#im-comp').checked;let cfCnt=0;
  segSet($('#im-dup'),imDupMode);
  const rows=imData.map((r,idx)=>{
    const cf=findConflicts(r,recs,null,!comp),hasT=cf.byTime.length>0,hasI=cf.byId.length>0;
    if(hasT||hasI)cfCnt++;
    const cls=hasT?'st-err':hasI?'st-dup':'st-new',txt=hasT?'时间冲突':hasI?'已存在':'新增';
    const warn=hasT?`<div class="pick-warn"><svg class="ic" aria-hidden="true" viewBox="0 0 24 24"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><path d="M12 9v4M12 17h.01"/></svg><span>与本地 ${esc(fmtRange(cf.byTime[0]))}（${esc(cf.byTime[0].ad||cf.byTime[0].rs)}）时间重叠</span></div>`:'';
    return `<div class="pick-item${imSel.has(idx)?' on':''}" data-idx="${idx}" role="checkbox" tabindex="0" aria-checked="${imSel.has(idx)}">${CHK}
      <div class="pick-m"><div class="pick-t">${esc(fmtRange(r))} · ${esc(r.ad||r.rs)}</div>
      <div class="pick-s">${esc(r.rs)} · ${esc(r.md)}${r.pl?' '+esc(r.pl):''} · ¥${fmtN(sub(r))}</div>${warn}</div>
      <span class="st-tag ${cls}">${txt}</span></div>`;
  }).join('');
  $('#im-meta').innerHTML=`来源：<b>${esc(imFrom.name)}</b>${imFrom.org?'（'+esc(imFrom.org)+'）':''}<br>共 <b>${imData.length}</b> 条有效记录（新增 <b>${imData.length-cfCnt}</b> 条，冲突 <b>${cfCnt}</b> 条）${imBad?`<br>另有 <b>${imBad}</b> 条格式无效，已自动忽略`:''}`;
  $('#im-dup-row').hidden=cfCnt===0;
  $('#im-list').innerHTML=rows;
  $('#im-all').textContent=imData.length>0&&imSel.size===imData.length?'取消全选':'全选';
  $('#im-ok').textContent=`导入 (${imSel.size})`;$('#im-ok').disabled=imSel.size===0;
}
$('#bim').onclick=()=>$('#fim').click();
$('#fim').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  let d;try{d=JSON.parse(await f.text())}catch(x){return uiAlert('分享文件无法识别，请确认是有效的 JSON 文件')}
  const raw=Array.isArray(d)?d:(d&&Array.isArray(d.recs)?d.recs:null);
  if(!raw||!raw.length)return uiAlert('文件中没有可导入的下乡记录');
  imData=raw.map(normRec).filter(Boolean);imBad=raw.length-imData.length;
  if(!imData.length)return uiAlert('文件中的记录格式均无效，无法导入');
  imSel=new Set(imData.map((_,i)=>i));imDupMode='skip';$('#im-comp').checked=false;
  const fr=d&&!Array.isArray(d)?(d.from||d.cfg||{}):{};
  imFrom={name:String(fr.name||'未署名'),org:String(fr.org||'')};
  renderIm();openOv('#ov-im');$('#ov-im .sc').scrollTop=0;
};
$('#im-c').onclick=()=>closeOv('#ov-im');
$('#im-dup').onclick=e=>{const b=e.target.closest('button[data-v]');if(!b||b.dataset.v===imDupMode)return;imDupMode=b.dataset.v;renderIm()};
$('#im-comp').onchange=renderIm;
$('#im-all').onclick=()=>{imSel=imSel.size===imData.length?new Set():new Set(imData.map((_,i)=>i));renderIm()};
$('#im-list').onclick=e=>{const it=e.target.closest('.pick-item');if(!it)return;const i=Number(it.dataset.idx);imSel.has(i)?imSel.delete(i):imSel.add(i);renderIm()};
$('#im-list').addEventListener('keydown',e=>{if(e.key!=='Enter'&&e.key!==' ')return;const it=e.target.closest('.pick-item');if(!it)return;e.preventDefault();it.click()});
$('#im-ok').onclick=async()=>{
  const comp=$('#im-comp').checked,picked=imData.filter((_,i)=>imSel.has(i));
  for(let i=0;i<picked.length;i++)for(let j=i+1;j<picked.length;j++)if(isOverlap(picked[i],picked[j]))
    return uiAlert(`勾选的记录之间存在时间重叠：\n${fmtRange(picked[i])}（${picked[i].ad||picked[i].rs}）\n与\n${fmtRange(picked[j])}（${picked[j].ad||picked[j].rs}）\n\n请取消勾选其中一条后再导入。`,'无法导入');
  let added=0,updated=0,skipped=0;const moves=[];
  for(const raw of picked){
    const cf=findConflicts(raw,recs,null,!comp),item={...raw};
    if(comp){if(item.md==='私车'){item.pv='否';item.cp='';item.tf='0'}item.id=newId()}
    else{item.id=raw.id||newId();lastId=Math.max(lastId,item.id)}
    if(cf.all.length){
      if(imDupMode==='skip'){skipped++;continue}
      const drop=new Set(cf.all);recs=recs.filter(r=>!drop.has(r));
      cf.all.forEach(x=>{if(x.id!==item.id)moves.push([x.id,item.id])});
      updated++;
    }else added++;
    recs.push(item);
  }
  if(!save())return;
  /* 被覆盖记录的照片迁移到新记录，避免成为孤儿数据 */
  if(moves.length){try{const all=await phAll();for(const [from,to] of moves)for(const p of all)if(p.rid==from)await phPut({...p,rid:to})}catch(e){}}
  closeOv('#ov-im');render({anim:true});
  const msg=[added?`新增 ${added} 条`:'',updated?`覆盖 ${updated} 条`:'',skipped?`跳过 ${skipped} 条`:''].filter(Boolean).join('，');
  toast(msg?`同步完成：${msg}`:'未导入任何记录',msg?'ok':'info',2800);
};

/* ---------------- 弹层通用绑定 ---------------- */
['#ov','#ov2','#ov3','#ov4','#ov-sh','#ov-im','#ovp'].forEach(s=>{
  const el=$(s);el.addEventListener('click',e=>{if(e.target===el)reqClose(s)});bindDrag(s);
  const sc=el.querySelector('.sc'),h=el.querySelector('.sh-h');
  if(sc&&!el.classList.contains('full')){
    if(h)sc.addEventListener('scroll',()=>h.classList.toggle('scrolled',sc.scrollTop>6),{passive:true});
    sc.addEventListener('focusin',e=>{
      if(!e.target.matches('input:not([type=checkbox]):not([type=file]),textarea'))return;
      setTimeout(()=>{if(document.activeElement===e.target)try{e.target.scrollIntoView({block:'center',behavior:'smooth'})}catch(_){}},280);
    });
  }
});

/* ---------------- 月份切换 ---------------- */
$('#mon').onchange=()=>{if(!/^\d{4}-\d{2}$/.test($('#mon').value))$('#mon').value=ymd().slice(0,7);render({anim:true})};
$('#mon').onclick=e=>{if(e.target.showPicker)try{e.target.showPicker()}catch(_){}};
$('#mprev').onclick=()=>stepMonth(-1);
$('#mnext').onclick=()=>stepMonth(1);
$('#mtoday').onclick=()=>{const t=ymd().slice(0,7),cm=curMon();if(cm===t)return;$('#mon').value=t;render({anim:true,dir:t>cm?1:-1})};
{let x0=null,y0=0;const h=$('#hero');
  h.addEventListener('touchstart',e=>{if(e.touches.length!==1||e.target.closest('input,button')){x0=null;return}x0=e.touches[0].clientX;y0=e.touches[0].clientY},{passive:true});
  h.addEventListener('touchend',e=>{if(x0==null)return;const t=e.changedTouches[0],dx=t.clientX-x0,dy=t.clientY-y0;x0=null;
    if(Math.abs(dx)>56&&Math.abs(dx)>Math.abs(dy)*1.6)stepMonth(dx<0?1:-1)},{passive:true});
}

/* ---------------- 初始化 ---------------- */
async function cleanOrphanPhotos(){
  try{
    const keep=new Set(recs.map(r=>String(r.id)));
    const dr=readDraft();if(dr&&dr.rid)keep.add(String(dr.rid));
    const all=await phAll();
    await Promise.all(all.filter(p=>!keep.has(String(p.rid))).map(p=>phDel(p.id)));
  }catch(e){}
}
$('#ver').textContent=`版本：${APP_VER}`;
$('#mon').value=ymd().slice(0,7);
render();
cleanOrphanPhotos();
{
  const nav=$('#nav');
  if(nav){
    let raf=0;
    const syncNav=()=>{raf=0;nav.classList.toggle('scrolled',window.scrollY>8)};
    window.addEventListener('scroll',()=>{if(!raf)raf=requestAnimationFrame(syncNav)},{passive:true});
    syncNav();
  }
}
if('serviceWorker' in navigator){
  const hadCtrl=Boolean(navigator.serviceWorker.controller);
  let refreshed=false;
  navigator.serviceWorker.addEventListener('controllerchange',()=>{if(hadCtrl&&!refreshed)$('#upd').hidden=false});
  $('#upd').onclick=()=>{refreshed=true;$('#upd').hidden=true;location.reload()};
  navigator.serviceWorker.register('sw.js').then(reg=>{
    document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible')reg.update().catch(()=>{})});
  }).catch(()=>{});
}
{
  const warm=()=>{
    const nc=navigator.connection;
    if(nc&&(nc.saveData||/2g/.test(nc.effectiveType||'')))return;
    ['jszip.min.js','exceljs.min.js'].forEach(u=>fetch(u).catch(()=>{}));
  };
  if(window.requestIdleCallback)requestIdleCallback(warm,{timeout:4000});
  else setTimeout(warm,2500);
}
if(navigator.storage&&navigator.storage.persist)navigator.storage.persist().catch(()=>{});
