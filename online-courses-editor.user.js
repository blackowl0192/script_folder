// ==UserScript==
// @name         online-courses-editor
// @namespace    yourcourse.local.tools
// @version      1.6.2
// @description  Курсы, преподаватели и Enrollments: независимые очереди в едином окне.
// @match        https://*/wp-admin/*
// @match        https://*/wp-login.php*
// @updateURL    https://raw.githubusercontent.com/blackowl0192/script_folder/main/online-courses-editor.user.js
// @downloadURL  https://raw.githubusercontent.com/blackowl0192/script_folder/main/online-courses-editor.user.js
// @run-at       document-idle
// @noframes
// @require      https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_getTab
// @grant        GM_saveTab
// @grant        GM_registerMenuCommand
// @grant        unsafeWindow
// ==/UserScript==

/* Скрипт подключается к любому wp-admin, но работает только на включённых сайтах:
 * встроенный список DEFAULT_SITES ниже плюс сайты, добавленные через меню Tampermonkey
 * («Включить на этом сайте») или во вкладке «Сводка» → «Сайты».
 * На остальных сайтах скрипт ничего не делает, кроме пункта меню для включения.
 */
(() => {
  'use strict';
  // === Единственный список сайтов. Новый сайт можно добавить здесь или без правки кода: через меню. ===
  const DEFAULT_SITES=['yourcourse.shop','yourlibrarium.com','learnmarket.net','bestseminar.net','educationwebs.com','easycourses.pro','boostprofy.com'];
  const SITES_KEY='yc.unified.manager.extra-sites.v1';
  const VERSION=(typeof GM_info!=='undefined'&&GM_info?.script?.version)||'';
  const extraSites=()=>{const v=GM_getValue(SITES_KEY,[]);return Array.isArray(v)?v.filter(h=>typeof h==='string'):[];};
  const allSites=()=>[...new Set([...DEFAULT_SITES,...extraSites()])];
  const siteEnabled=h=>allSites().includes(h);
  const validHost=h=>/^(?=.{3,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/.test(h);
  function addSite(h){h=String(h||'').trim().toLowerCase().replace(/^https?:\/\//,'').replace(/[/?#].*$/,'').replace(/^www\./,'');if(!validHost(h))throw new Error('Некорректный домен: '+h);if(!siteEnabled(h))GM_setValue(SITES_KEY,[...extraSites(),h]);return h;}
  function removeSite(h){GM_setValue(SITES_KEY,extraSites().filter(x=>x!==h));}
  if(location.protocol!=='https:'||!(location.pathname.startsWith('/wp-admin/')||location.pathname==='/wp-login.php'))return;
  if(!siteEnabled(location.hostname)){
    if(location.pathname.startsWith('/wp-admin/'))GM_registerMenuCommand('Включить Course Manager на '+location.hostname,()=>{
      if(!confirm('Включить Course Manager на '+location.hostname+'? Очереди этого сайта будут храниться отдельно. Страница перезагрузится.'))return;
      addSite(location.hostname);location.reload();
    });
    return;
  }
  if(extraSites().includes(location.hostname))GM_registerMenuCommand('Отключить Course Manager на '+location.hostname,()=>{
    if(!confirm('Отключить Course Manager на '+location.hostname+'? Сохранённые очереди не удаляются.'))return;
    removeSite(location.hostname);location.reload();
  });
  if(document.getElementById('yc-unified-manager'))return;
  const KEY='yc.unified.manager.ui.v1';
  const LOCK='yc.unified.manager.operation.v1.'+location.hostname;
  GM_getTab(tabInfo=>{
  if(document.getElementById('yc-unified-manager'))return;
  const tab=tabInfo.ycTabId||crypto.randomUUID();
  tabInfo.ycTabId=tab;GM_saveTab(tabInfo);
  let heartbeat=null,owner=null,courses=null,enrollments=null;
  const host=document.createElement('div');host.id='yc-unified-manager';
  host.style.cssText='position:fixed;z-index:2147483646;inset:0;pointer-events:none';
  document.documentElement.append(host);
  const root=host.attachShadow({mode:'open'});
  root.innerHTML=`<style>
    :host{all:initial;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#182438;color-scheme:light}
    *{box-sizing:border-box}button{font:inherit;cursor:pointer;border:1px solid #d9e1eb;border-radius:9px;padding:7px 10px;background:#fff;color:#26354c;font-weight:600}button:hover{background:#f0f4fa}button:focus-visible{outline:2px solid #4f7df3}
    [hidden]{display:none!important}.window{pointer-events:auto;position:fixed;right:22px;bottom:20px;width:730px;height:720px;min-width:min(320px,100vw - 16px);min-height:220px;max-width:calc(100vw - 16px);max-height:calc(100vh - 24px);background:#fff;box-shadow:0 18px 70px #0f233b40;border:1px solid #dae2ee;border-radius:16px;display:flex;flex-direction:column;overflow:hidden;resize:both}
    .window.full{inset:12px!important;width:auto!important;height:auto!important;max-width:none;max-height:none;resize:none}.header{background:#14263e;color:white;padding:12px 16px;display:flex;align-items:center;gap:8px;cursor:move;touch-action:none;flex-shrink:0}.header b{font-size:16px;flex:1}.header button{background:#ffffff13;color:white;border-color:#ffffff22;padding:4px 9px}.nav{display:flex;gap:6px;padding:8px 12px;border-bottom:1px solid #dce5f2;flex-shrink:0;flex-wrap:wrap}.nav button{flex:1}.nav button.on{background:#eaf1ff;color:#2458ce;border-color:#3269e8}.status{padding:5px 14px;color:#61728a;font-size:11px;background:#f5f7fb;flex-shrink:0}.content{display:flex;flex:1;min-height:0;overflow:hidden}.slot{display:flex;flex:1;min-width:0;min-height:0}.error{margin:8px 12px;padding:9px;background:#fff0ee;color:#a13e2e;border-radius:8px;flex-shrink:0;max-height:100px;overflow:auto}.window.standalone{inset:0!important;width:auto!important;height:auto!important;max-width:none;max-height:none;border-radius:0;border:0;resize:none;box-shadow:none}.window.standalone .header{cursor:default}.header .tabbtn{font-size:12px}.pill.remote{background:#1f6f4f;border-color:#1f6f4f}.pill{pointer-events:auto;position:fixed;right:22px;bottom:20px;background:#14263e;color:#fff;padding:12px 18px;border-color:#14263e;border-radius:14px;box-shadow:0 8px 30px #0f233b55;transition:background .15s,box-shadow .15s,transform .15s}button.pill:hover,button.pill:focus-visible{background:#3468df;border-color:#3468df;color:#fff;box-shadow:0 10px 34px #3468df66;transform:translateY(-1px)}.backups{padding:10px 16px;display:flex;gap:12px;flex-wrap:wrap;color:#61728a}.backups input{max-width:100%}.summary{flex-direction:column;overflow:auto;padding:12px 14px;gap:10px}.summary table{border-collapse:collapse;width:100%;font-size:12px}.summary th{text-align:left;color:#7c899b;font-size:10px;text-transform:uppercase;padding:6px;background:#f7f9fc}.summary td{padding:7px 6px;border-bottom:1px solid #edf1f6;vertical-align:top}.summary .cur{background:#eff5ff}.summary .ok{color:#16835e;font-weight:700}.summary .bad{color:#b04439;font-weight:700}.summary .run{color:#2458ce;font-weight:700}.summary small{color:#7a889a}.summary .row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.summary input{border:1px solid #dce3ed;border-radius:8px;padding:7px;font:inherit;flex:1;min-width:160px}.summary h4{margin:6px 0 0;font-size:13px}.summary a{color:#2b63d4}
  </style><section class="window" id="window"><header class="header" id="drag"><b>Course Manager · ${location.hostname}${VERSION?` <small style="opacity:.6;font-weight:400">v${VERSION}</small>`:''}</b><button id="tab-open" class="tabbtn" title="Открыть панель в отдельной вкладке браузера">⧉ Отдельная вкладка</button><button id="tab-close" class="tabbtn" hidden title="Закрыть отдельную вкладку и вернуть панель на страницы">✕ Закрыть вкладку</button><button id="reset-pos" title="Сбросить положение">⌖</button><button id="full" title="На весь экран">⛶</button><button id="min" title="Свернуть">−</button></header>
  <nav class="nav"><button data-section="courses">Управление курсами</button><button data-section="enrollments">Управление Enrollments</button><button data-section="summary">Сводка по сайтам</button></nav>
  <div class="status" id="status"></div><div class="error" id="error" hidden></div>
  <div class="content"><div class="slot" id="courses"></div><div class="slot" id="enrollments" hidden></div><div class="slot summary" id="summary" hidden></div></div></section><button class="pill" id="pill" hidden>Course Manager · открыть панель</button>`;
  const get=id=>root.getElementById(id),panel=get('window');
  let saved={};try{saved=JSON.parse(localStorage.getItem(KEY)||'{}');}catch{}
  // === Отдельная вкладка: панель на весь экран в своей вкладке, на остальных страницах она свёрнута. ===
  const STANDALONE_KEY='yc.unified.standalone.'+location.hostname,STANDALONE_FLAG='yc.unified.standalone';
  {const u=new URL(location.href);if(u.searchParams.get('yc')==='tab'){sessionStorage.setItem(STANDALONE_FLAG,'1');u.searchParams.delete('yc');history.replaceState(null,'',u.pathname+u.search+u.hash);}}
  let IS_STANDALONE=sessionStorage.getItem(STANDALONE_FLAG)==='1',remote=null,peek=false;
  let selected=['enrollments','summary'].includes(saved.section)?saved.section:'courses';
  const enrollAvailable=location.pathname==='/wp-admin/admin.php'&&new URL(location.href).searchParams.get('page')==='enrollments';
  const error=message=>{get('error').textContent=message;get('error').hidden=false;};
  function persistUI(){
    if(IS_STANDALONE){Object.assign(saved,{section:selected});localStorage.setItem(KEY,JSON.stringify({...JSON.parse(localStorage.getItem(KEY)||'{}'),section:selected}));return;}
    const box=panel.getBoundingClientRect();
    if(!panel.hidden&&!panel.classList.contains('full'))Object.assign(saved,{x:box.left,y:box.top,width:box.width,height:box.height});
    Object.assign(saved,{section:selected,collapsed:panel.hidden});
    localStorage.setItem(KEY,JSON.stringify(saved));
  }
  function place(x,y){
    panel.style.left=Math.max(0,Math.min(innerWidth-panel.offsetWidth,x))+'px';
    panel.style.top=Math.max(0,Math.min(innerHeight-50,y))+'px';
    panel.style.right='auto';panel.style.bottom='auto';
  }
  function show(){panel.hidden=false;get('pill').hidden=true;persistUI();}
  function select(section){
    selected=section;
    get('courses').hidden=section!=='courses';get('enrollments').hidden=section!=='enrollments';get('summary').hidden=section!=='summary';
    if(section==='summary')renderSummary();
    root.querySelectorAll('[data-section]').forEach(b=>{b.classList.toggle('on',b.dataset.section===section);b.setAttribute('aria-pressed',String(b.dataset.section===section));});
    get('status').textContent=section==='courses'?location.hostname+' · Курсы и преподаватели · переходы очереди доступны':section==='summary'?'Очереди курсов и преподавателей на всех включённых сайтах':enrollAvailable?location.hostname+' · Tutor LMS Enrollments':location.hostname+' · Enrollments: запуск доступен на странице Tutor LMS → Enrollments';
    persistUI();
  }
  // === Сводка по всем сайтам: читает общие очереди Tampermonkey, ничего не меняет. ===
  const siteSuffix=h=>h==='yourcourse.shop'?'':'.'+h;
  function queueStats(data){
    const rows=Array.isArray(data?.rows)?data.rows:[],c=st=>rows.filter(r=>st.includes(r.status)).length;
    return {total:rows.length,done:c(['done']),pending:c(['pending','opening','filling','saving','verifying']),errors:c(['error']),review:c(['review']),running:!!data?.running,paused:!!data?.paused,file:data?.filename||'',updated:data?.updated||''};
  }
  function statsCell(st){
    if(!st.total)return '<small>нет очереди</small>';
    const parts=[`<span class="ok">${st.done}</span>/${st.total} готово`];
    if(st.pending)parts.push(`${st.pending} в очереди`);
    if(st.errors)parts.push(`<span class="bad">${st.errors} ошиб.</span>`);
    if(st.review)parts.push(`<span class="bad">${st.review} проверить</span>`);
    if(st.running)parts.push('<span class="run">работает</span>');else if(st.paused)parts.push('пауза');
    return parts.join(' · ')+(st.file?`<br><small>${escShell(st.file)}${st.updated?' · '+new Date(st.updated).toLocaleString():''}</small>`:'');
  }
  const escShell=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  function renderSummary(){
    const box=get('summary'),extra=extraSites();
    const rows=allSites().map(h=>{
      const c=queueStats(GM_getValue('yc.course.manager.v1'+siteSuffix(h),null)),t=queueStats(GM_getValue('yc.course.manager.tutors.v1'+siteSuffix(h),null));
      return `<tr class="${h===location.hostname?'cur':''}"><td><a href="https://${escShell(h)}/wp-admin/" target="_blank" rel="noopener">${escShell(h)}</a>${h===location.hostname?'<br><small>текущий сайт</small>':''}</td><td>${statsCell(c)}</td><td>${statsCell(t)}</td><td>${extra.includes(h)?`<button data-remove-site="${escShell(h)}" title="Отключить сайт">✕</button>`:'<small>встроен</small>'}</td></tr>`;
    }).join('');
    box.innerHTML=`<div class="row"><b style="flex:1">Очереди на всех сайтах</b><button id="summary-refresh">↻ Обновить</button></div>
      <table><thead><tr><th style="width:24%">Сайт</th><th>Курсы</th><th>Преподаватели</th><th style="width:44px"></th></tr></thead><tbody>${rows}</tbody></table>
      <small>Данные берутся из хранилища Tampermonkey этого браузера. Enrollments хранит список во вкладке браузера, поэтому в сводку не попадает.</small>
      <h4>Добавить сайт</h4><div class="row"><input id="site-new" placeholder="example.com"><button id="site-add">Добавить</button></div><small id="site-msg"></small>
      <small>Сайт должен быть на WordPress с Tutor LMS. Также можно открыть его wp-admin и выбрать в меню Tampermonkey «Включить Course Manager на …».</small>`;
    box.querySelector('#summary-refresh').onclick=renderSummary;
    box.querySelector('#site-add').onclick=()=>{let text;try{const h=addSite(box.querySelector('#site-new').value);text='Сайт '+h+' включён. Откройте его wp-admin, чтобы начать работу.';}catch(e){text=e.message;}renderSummary();get('site-msg').textContent=text;};
    box.querySelectorAll('[data-remove-site]').forEach(b=>b.onclick=()=>{const h=b.dataset.removeSite;if(!confirm('Отключить '+h+'? Очереди сайта сохранятся в Tampermonkey.'))return;removeSite(h);renderSummary();});
  }
  // === WordPress REST: nonce для запросов от имени вошедшего администратора. ===
  let restNoncePromise=null;
  function restNonce(){
    if(!restNoncePromise)restNoncePromise=(async()=>{
      const w=unsafeWindow;let n=w.wpApiSettings?.nonce||w.wp?.apiFetch?.nonceMiddleware?.nonce||'';
      if(!n){try{const r=await fetch(location.origin+'/wp-admin/admin-ajax.php?action=rest-nonce',{credentials:'same-origin'});const t=(await r.text()).trim();if(r.ok&&/^[a-f0-9]{6,20}$/i.test(t))n=t;}catch{}}
      if(!n){restNoncePromise=null;throw new Error('Не удалось получить доступ к WordPress REST API. Обновите страницу wp-admin и проверьте вход.');}
      return n;
    })();
    return restNoncePromise;
  }
  async function rest(path,options={}){
    const send=async()=>fetch(location.origin+'/wp-json/'+path.replace(/^\//,''),{credentials:'same-origin',...options,headers:{'X-WP-Nonce':await restNonce(),...(options.headers||{})}});
    let r=await send(),body=null;try{body=await r.clone().json();}catch{}
    if(r.status===403&&body?.code==='rest_cookie_invalid_nonce'){restNoncePromise=null;r=await send();body=null;try{body=await r.json();}catch{}}
    if(!r.ok)throw new Error(`REST ${r.status}: ${body?.message||r.statusText}`);
    return body;
  }
  // Имя файла без расширения и суффиксов WordPress (-scaled, -150x150, -1).
  const mediaStem=src=>{try{return decodeURIComponent(String(src||'').split(/[?#]/)[0].split('/').pop()||'').replace(/\.[a-z0-9]{2,5}$/i,'').replace(/(?:-(?:\d+x\d+|scaled|rotated))+$/gi,'').toLowerCase();}catch{return '';}};
  async function findMedia(stem){
    stem=String(stem).toLowerCase();
    const items=await rest('wp/v2/media?per_page=50&search='+encodeURIComponent(stem)+'&_fields=id,source_url,title');
    return (items||[]).filter(m=>mediaStem(m.source_url)===stem||String(m.title?.rendered||'').trim().toLowerCase()===stem);
  }
  async function uploadMedia(file){
    return rest('wp/v2/media',{method:'POST',body:file,headers:{'Content-Type':file.type||'application/octet-stream','Content-Disposition':'attachment; filename="'+(/^[\x20-\x7e]+$/.test(file.name)?file.name.replace(/["\\]/g,'_'):encodeURIComponent(file.name))+'"'}});
  }
  async function pool(items,limit,fn){let i=0;const workers=Array.from({length:Math.min(limit,items.length)},async()=>{while(i<items.length){const k=i++;await fn(items[k],k);}});await Promise.all(workers);}
  // Enrollments может работать в нескольких окнах сразу (потоки), поэтому у каждого окна своя метка
  // в общей карте ENROLL_LOCKS. Курсы и Enrollments по-прежнему не работают одновременно.
  const ENROLL_LOCKS=LOCK+'.enroll';
  const enrollLocks=()=>{const m=GM_getValue(ENROLL_LOCKS,{});const now=Date.now(),out={};for(const [k,v] of Object.entries(m&&typeof m==='object'?m:{}))if(v>now)out[k]=v;return out;};
  function occupiedByOther(module){
    const lock=GM_getValue(LOCK,null);
    if(owner&&owner!==module)return true;
    if(module==='enrollments')return !!(courses?.isBusy()||(lock&&lock.expires>Date.now()&&lock.module!=='enrollments'));
    return !!((module==='courses'&&Unified.enrollmentBusy)||Object.keys(enrollLocks()).some(k=>k!==tab)||
      (lock&&lock.expires>Date.now()&&(lock.tab!==tab||lock.module!==module)));
  }
  function beat(){
    if(owner==='enrollments'){const m=enrollLocks();m[tab]=Date.now()+25000;GM_setValue(ENROLL_LOCKS,m);return;}
    const lock=GM_getValue(LOCK,null);
    if(owner&&lock?.tab===tab&&lock.module===owner)GM_setValue(LOCK,{tab,module:owner,expires:Date.now()+25000});
  }
  function claim(module){
    if(occupiedByOther(module))throw new Error('Другая очередь уже работает. Остановите её и дождитесь завершения текущего действия.');
    owner=module;
    if(module==='enrollments')beat();else GM_setValue(LOCK,{tab,module,expires:Date.now()+25000});
    if(!heartbeat)heartbeat=setInterval(beat,4000);
  }
  function check(module){
    if(module==='enrollments'){if(owner!=='enrollments')throw new Error('Управление операцией потеряно. Продолжите вручную.');beat();return;}
    const lock=GM_getValue(LOCK,null);
    if(lock?.tab!==tab||lock.module!==module||lock.expires<=Date.now())throw new Error('Управление операцией потеряно. Проверьте другую вкладку и продолжите вручную.');
  }
  function release(module){
    if(owner!==module)return;
    if(module==='enrollments'){const m=enrollLocks();delete m[tab];GM_setValue(ENROLL_LOCKS,m);}
    else{const lock=GM_getValue(LOCK,null);if(lock?.tab===tab&&lock.module===module)GM_setValue(LOCK,null);}
    owner=null;clearInterval(heartbeat);heartbeat=null;
  }
  const Unified={courseSlot:get('courses'),enrollAvailable,tab,rest,restNonce,findMedia,uploadMedia,mediaStem,pool,VERSION,courseRoot:null,enrollmentBusy:false,error,
    sleep:ms=>new Promise(resolve=>setTimeout(resolve,ms)),
    enrollRoot:get('enrollments').attachShadow({mode:'open'}),claim,check,release,occupiedByOther,show,
    registerCourses(api){
      courses=api;
      for(const [id,tutors] of [['settings',false],['t-settings',true]]){
        const label=document.createElement('label');label.className='setting';label.textContent='Восстановить резервную копию JSON ';
        const input=document.createElement('input');input.type='file';input.accept='.json';
        input.addEventListener('change',()=>api.restoreBackup(input.files[0],tutors));label.append(input);Unified.courseRoot.getElementById(id).append(label);
      }
    },
    registerEnrollments(api){enrollments=api;},
    tryClaimEnrollment(){try{claim('enrollments');return true;}catch(e){error('Enrollments: '+e.message);return false;}}
  };
  root.querySelectorAll('[data-section]').forEach(b=>b.addEventListener('click',()=>select(b.dataset.section)));
  get('min').onclick=()=>{persistUI();panel.hidden=true;get('pill').hidden=false;peek=false;persistUI();};get('pill').onclick=()=>{if(remote)peek=true;show();};
  get('full').onclick=()=>{panel.classList.toggle('full');if(!panel.classList.contains('full')&&Number.isFinite(saved.x))place(saved.x,saved.y);};
  get('reset-pos').onclick=()=>{panel.classList.remove('full');panel.style.cssText='';saved={section:selected};persistUI();};
  function standaloneElsewhere(){const v=GM_getValue(STANDALONE_KEY,null);return v&&v.until>Date.now()&&v.tab!==tab?v:null;}
  function progressLine(){
    const es=enrollments?.getState?.();
    if(es&&es.titles?.length&&(selected==='enrollments'||['running','manual_course','manual_students'].includes(es.status)))return `${es.index}/${es.titles.length}`;
    const q=queueStats(GM_getValue('yc.course.manager.v1'+siteSuffix(location.hostname),null));
    return q.total?`${q.done}/${q.total}`:'';
  }
  const baseTitle=document.title;
  function standaloneBeat(){
    if(!IS_STANDALONE)return;
    const progress=progressLine();
    GM_setValue(STANDALONE_KEY,{tab,until:Date.now()+9000,progress});
    document.title=(progress?`[${progress}] `:'')+'Course Manager · '+location.hostname;
  }
  function applyLayout(){
    panel.classList.toggle('standalone',IS_STANDALONE);
    if(IS_STANDALONE){panel.classList.remove('full');panel.style.cssText='';}
    for(const id of ['tab-open','full','min','reset-pos'])get(id).hidden=IS_STANDALONE;
    get('tab-close').hidden=!IS_STANDALONE;
  }
  function updateRemote(){
    if(IS_STANDALONE){remote=null;return;}
    const info=standaloneElsewhere(),was=!!remote;remote=info;
    get('tab-open').disabled=!!info;
    if(info&&!was&&!peek){panel.hidden=true;get('pill').hidden=false;}
    if(!info&&was){peek=false;if(!saved.collapsed){panel.hidden=false;get('pill').hidden=true;}}
    const pill=get('pill');pill.classList.toggle('remote',!!info);
    pill.textContent=info?`Course Manager открыт в отдельной вкладке${info.progress?' · '+info.progress:''} · показать здесь`:'Course Manager · открыть панель';
  }
  get('tab-open').onclick=()=>{
    if(standaloneElsewhere()){error('Отдельная вкладка уже открыта: найдите вкладку «Course Manager · '+location.hostname+'».');return;}
    const u=new URL(selected==='enrollments'?location.origin+'/wp-admin/admin.php?page=enrollments&action=add_new':location.href);
    u.searchParams.set('yc','tab');
    let w=null;try{w=window.open(u.href,'_blank');}catch{}
    if(!w){error('Браузер заблокировал новую вкладку. Разрешите всплывающие окна для '+location.hostname+'.');return;}
    GM_setValue(STANDALONE_KEY,{tab:'opening',until:Date.now()+15000,progress:''});
    peek=false;updateRemote();
  };
  get('tab-close').onclick=()=>{
    const es=enrollments?.getState?.();
    if((courses?.isBusy()||['running','manual_course','manual_students'].includes(es?.status))&&!confirm('В этой вкладке идёт обработка. Закрыть вкладку? Работа прервётся на текущем шаге, продолжить можно из любой вкладки сайта.'))return;
    GM_setValue(STANDALONE_KEY,null);sessionStorage.removeItem(STANDALONE_FLAG);IS_STANDALONE=false;document.title=baseTitle;
    try{window.close();}catch{}
    setTimeout(()=>{applyLayout();show();error('Браузер не дал закрыть вкладку автоматически, закройте её вручную. Здесь панель вернулась в обычный режим.');},400);
  };
  let drag=null;
  get('drag').addEventListener('pointerdown',e=>{if(e.button!==0||e.target.closest('button')||panel.classList.contains('full')||IS_STANDALONE)return;const b=panel.getBoundingClientRect();drag={id:e.pointerId,x:e.clientX-b.left,y:e.clientY-b.top};e.currentTarget.setPointerCapture(e.pointerId);e.preventDefault();});
  get('drag').addEventListener('pointermove',e=>{if(drag?.id===e.pointerId)place(e.clientX-drag.x,e.clientY-drag.y);});
  for(const event of ['pointerup','pointercancel'])get('drag').addEventListener(event,e=>{if(drag?.id!==e.pointerId)return;drag=null;persistUI();});
  window.addEventListener('resize',()=>{if(!panel.classList.contains('full')){const b=panel.getBoundingClientRect();place(b.left,b.top);persistUI();}});
  if(Number.isFinite(saved.width))panel.style.width=Math.max(300,Math.min(innerWidth-16,saved.width))+'px';
  if(Number.isFinite(saved.height))panel.style.height=Math.max(220,Math.min(innerHeight-24,saved.height))+'px';
  if(Number.isFinite(saved.x)&&Number.isFinite(saved.y))place(saved.x,saved.y);
  if(saved.collapsed&&!IS_STANDALONE){panel.hidden=true;get('pill').hidden=false;}
  applyLayout();
  if(IS_STANDALONE){panel.hidden=false;get('pill').hidden=true;standaloneBeat();}
  updateRemote();
  setInterval(()=>{if(IS_STANDALONE)standaloneBeat();else updateRemote();},3000);
  select(selected);
  if(typeof ResizeObserver==='function')new ResizeObserver(()=>{if(!drag&&!panel.hidden&&!panel.classList.contains('full'))persistUI();}).observe(panel);
  // Startup failures are isolated; operation errors still use each module's journal.
  try{
    /* Установка: Tampermonkey → заменить исходный скрипт целиком → Ctrl+S.
 * Режим «Курсы»: импортируйте Excel (очередь перемешивается автоматически) и нажмите «Один курс»
 * либо «Начать». Режим «Преподаватели»: Excel с url_edit, login, name, bio, img.
 * На странице /wp-admin/users.php?role=tutor_instructor выбирайте вкладку «Преподаватели».
 * Сайты задаются в DEFAULT_SITES в начале файла или через меню. Загружайте Excel только для текущего сайта.
 * Очереди и настройки для каждого домена независимы, ваши данные yourcourse.shop сохранены.
 * Инструкции доступны во вкладке «Как работать» отдельно для курсов и преподавателей.
 * Description содержит HTML. Пустые поля пропускаются; Sale Price очищается всегда.
 * «Стоп» не отменяет уже отправленный Update. После сохранения страница обновляется:
 * только повторное чтение сохранённых данных даёт статус «Выполнено».
 * Состояние хранится в Tampermonkey локально. Не удаляйте скрипт до экспорта отчёта.
 * При новом запуске браузера продолжение вручную. Обе очереди запускаются по очереди в одной вкладке.
 * Данные Excel не отправляются сторонним сервисам. SheetJS загружается при установке.
 */

(() => {
  'use strict';
  const ORIGIN = location.origin;
  // The site list lives only in the shell (DEFAULT_SITES + sites enabled from the menu).
  if(location.protocol!=='https:'||(typeof siteEnabled==='function'&&!siteEnabled(location.hostname)))return;
  // Keep original yourcourse.shop keys so upgrading from 1.1.5 does not erase queues.
  // GM storage is shared across @match sites; other domains MUST use namespaced keys.
  const SITE_SUFFIX = location.hostname==='yourcourse.shop'?'':'.'+location.hostname;
  const KEY = 'yc.course.manager.v1'+SITE_SUFFIX, LEASE = KEY + '.lease', TICKET = KEY + '.ticket';
  const EXPORT_PREFIX = location.hostname.replace(/[^a-z0-9.-]/gi,'_')+'-';
  const LABEL = {pending:'В очереди', opening:'Открывается', filling:'Заполняется', saving:'Сохраняется', verifying:'Проверяется', done:'Выполнено', error:'Ошибка', review:'Проверить', skipped:'Пропущено'};
  const ACTIVE = new Set(['opening','filling','saving','verifying']);
  const sleep = Unified.sleep;
  const uid = () => crypto.randomUUID();
  const DOCUMENT_ID = uid();
  const esc = s => String(s ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const fail = (message, fatal=false) => Object.assign(new Error(message),{fatal});
  const STOP = Symbol('stop'), CANCEL = Symbol('preview-cancel');
  const empty = () => ({version:1, rows:[], logs:[], running:false, owner:null, index:-1, phase:'idle', filename:'', settings:{delay:3, stopOnError:false}, updated:''});
  let state = GM_getValue(KEY, null) || empty();
  let starting=false;
  let tabId, busy=false, leaving=false, halted=false, single=false, leaseTimer, panel, root;
  let page=0, filter='all', search='', activeTab='queue', book=null, importName='', expanded=false;

  function price(value) {
    // Excel may display price as "3.42€", "€ 3,42" or "3.42 EUR".
    // Keep a decimal string with a dot and exactly two fraction digits for Tutor LMS.
    let s=String(value ?? '').trim();
    if(!s) return null;
    s=s.replace(/\p{Sc}/gu,'').replace(/\b(?:EUR|USD|GBP|MDL|RON|RUB)\b/gi,'')
       .replace(/[\s\u00a0\u202f\u2007\u2009]/g,'');
    if(!/^\d+(?:[.,]\d{1,2})?$/.test(s)) {
      throw fail('Некорректная цена: допустимо число с максимум двумя десятичными знаками (например 3.42€, 3,42 € или €3.42).');
    }
    const [a,b='']=s.replace(',','.').split('.');
    if(a.length>9) throw fail('Слишком большая цена.');
    return `${String(Number(a))}.${b.padEnd(2,'0')}`;
  }
  function slug(value) {
    const map={а:'a',б:'b',в:'v',г:'g',д:'d',е:'e',ё:'e',ж:'zh',з:'z',и:'i',й:'y',к:'k',л:'l',м:'m',н:'n',о:'o',п:'p',р:'r',с:'s',т:'t',у:'u',ф:'f',х:'kh',ц:'ts',ч:'ch',ш:'sh',щ:'shch',ъ:'',ы:'y',ь:'',э:'e',ю:'yu',я:'ya',і:'i',ї:'yi',є:'ye'};
    return String(value).toLowerCase().replace(/[а-яёіїє]/g,c=>map[c]).normalize('NFKD').replace(/[\u0300-\u036f]/g,'').replace(/&/g,' and ').replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'');
  }
  function courseURL(value) {
    let u; try {u=new URL(String(value).trim());} catch {throw fail('Некорректный Course URL.');}
    if(u.origin!==ORIGIN || u.pathname!=='/wp-admin/admin.php' || u.searchParams.get('page')!=='create-course' || !/^\d+$/.test(u.searchParams.get('course_id')||'')) throw fail('Course URL должен вести на текущий сайт '+location.hostname+'/wp-admin/admin.php?page=create-course&course_id=…; ссылки с другого сайта запрещены.');
    return {id:u.searchParams.get('course_id'), url:`${ORIGIN}/wp-admin/admin.php?page=create-course&course_id=${u.searchParams.get('course_id')}`};
  }
  function normalizeHeader(s){return String(s??'').toLowerCase().replace(/[\s_\-]+/g,'');}
  function cleanHTML(h) {
    const d=new DOMParser().parseFromString(String(h),'text/html');
    if(d.querySelector('script,iframe,object,embed,form,base,meta,link')) throw fail('Description содержит активные HTML-элементы. Удалите script/iframe/form и подобные теги.');
    for(const e of d.body.querySelectorAll('*')) for(const a of e.attributes) {
      if(/^on/i.test(a.name)||(/^(href|src|action|xlink:href)$/i.test(a.name)&&/^\s*(javascript|vbscript|data):/i.test(a.value))) throw fail('Description содержит обработчик события или небезопасный адрес.');
    }
    return String(h);
  }
  function htmlSignature(h) {
    const d=new DOMParser().parseFromString(String(h),'text/html');
    const walk=n=>{
      if(n.nodeType===3)return n.nodeValue.replace(/\u00a0/g,' ').replace(/\s+/g,' ');
      if(n.nodeType!==1)return '';
      let tag=n.tagName.toLowerCase(); if(tag==='b')tag='strong';if(tag==='i')tag='em';
      const attrs=[...n.attributes].filter(a=>!/^data-mce-|^id$/.test(a.name)).map(a=>[a.name,a.value]).sort((a,b)=>a[0].localeCompare(b[0]));
      return `<${tag}${attrs.map(([k,v])=>` ${k}=${JSON.stringify(v)}`).join('')}>${[...n.childNodes].map(walk).join('').trim()}</${tag}>`;
    };
    let v=[...d.body.childNodes].map(walk).join('').trim();
    if(!d.body.children.length && v)v=`<p>${v}</p>`;
    return v.replace(/>\s+</g,'><');
  }
  function textSignature(h){return new DOMParser().parseFromString(h,'text/html').body.textContent.replace(/\s+/g,' ').trim();}
  function visible(e){return !!(e && e.isConnected && e.getClientRects().length && getComputedStyle(e).visibility!=='hidden');}
  function one(selector,scope=document,required=true){const a=[...scope.querySelectorAll(selector)].filter(visible);if(a.length===1)return a[0];if(required)throw fail(`Ожидался один элемент ${selector}, найдено: ${a.length}`);return null;}
  function authCheck(){if(location.pathname.includes('wp-login.php')||document.querySelector('#loginform'))throw fail('Требуется вход администратора. Войдите и нажмите «Продолжить».',true);}
  function owned(){const l=GM_getValue(LEASE,null);return l && l.tab===tabId && l.expires>Date.now();}
  function guard(allowStop=false){Unified.check('courses');authCheck();if(!owned())throw fail('Управление очередью перешло другой вкладке.',true);if(halted&&!allowStop)throw STOP;}
  function persist(){state.updated=new Date().toISOString();GM_setValue(KEY,state);}
  function log(level,message,row=null){state.logs.push({time:new Date().toISOString(),level,row:row?.excelRow||'',course:row?.id||'',stage:state.phase,message:String(message).slice(0,1600)});if(state.logs.length>1500)state.logs.splice(0,state.logs.length-1500);persist();render();}
  function stage(r,status,message){guard(status==='saving'||status==='verifying');r.status=status;state.phase=status;r.message=message;log('info',message,r);}
  async function waitFor(fn,label,timeout=25000,allowStop=false){const start=Date.now();while(Date.now()-start<timeout){guard(allowStop);const v=fn();if(v)return v;await sleep(250);}throw fail(`Время ожидания истекло: ${label}`);}
  function nativeValue(e,value){
    const proto=e.tagName==='TEXTAREA'?unsafeWindow.HTMLTextAreaElement.prototype:unsafeWindow.HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto,'value').set.call(e,String(value));
    e.dispatchEvent(new unsafeWindow.Event('input',{bubbles:true}));e.dispatchEvent(new unsafeWindow.Event('change',{bubbles:true}));e.dispatchEvent(new unsafeWindow.Event('blur',{bubbles:true}));
  }
  async function field(selector,value){guard();const e=one(selector);e.focus();nativeValue(e,value);await sleep(250);guard();if(one(selector).value!==String(value))throw fail(`Поле не приняло значение: ${selector}`);}
  function editorRef(){const a=[...document.querySelectorAll('textarea[data-cy="tutor-tinymce"]')];if(a.length!==1)throw fail(`Найдено редакторов описания: ${a.length}; нужен один.`);return a[0];}
  function editorButton(id,mode){return [...document.querySelectorAll(`button.switch-${mode}`)].find(b=>b.dataset.wpEditorId===id&&visible(b));}
  function tiny(id){return unsafeWindow.tinymce?.get(id);}
  async function readDescription(allowStop=false){
    const ta=editorRef();const ed=tiny(ta.id);
    if(ed && !ed.isHidden())return ed.getContent();
    if(visible(ta))return ta.value;
    const b=editorButton(ta.id,'html');if(!b)throw fail('Не найдена кнопка Text для Description.');
    guard(allowStop);b.click();await waitFor(()=>visible(ta),'режим Text',10000,allowStop);return ta.value;
  }
  async function writeDescription(value){
    let ta=editorRef();const id=ta.id;
    const textButton=editorButton(id,'html');if(!textButton)throw fail('Не найдена кнопка Text.');
    guard();textButton.click();await waitFor(()=>visible(ta),'текстовое поле Description');
    ta=editorRef();nativeValue(ta,value);await sleep(300);guard();
    const vb=editorButton(id,'tmce');if(!vb)throw fail('Не найдена кнопка Visual.');vb.click();
    await waitFor(()=>{const e=tiny(editorRef().id);return e&&!e.isHidden()&&e.initialized?e:null;},'Visual / TinyMCE',20000);
    // Notify the visual editor's own integration. Do not dispatch a second native
    // textarea change after Visual: it can race the controlled form's state.
    for(let attempt=0;attempt<2;attempt++){
      guard();const ed=tiny(editorRef().id);
      if(!ed||ed.isHidden())throw fail('Visual перестал быть активным. Update не нажат.');
      ed.setContent(value,{format:'html'});
      const html=ed.getContent();
      if(htmlSignature(html)!==htmlSignature(value))throw fail(descriptionMismatch(value,html,'Visual изменил разметку'));
      ed.setDirty?.(true);
      ed.fire('input');ed.fire('change',{level:{content:html},lastLevel:null});ed.fire('keyup',{key:'',keyCode:0});
      ed.save();ed.fire('blur');
      // Re-acquire the editor after the host framework has processed its events.
      let stable=true;
      for(let n=0;n<4;n++){
        await sleep(300);guard();const current=tiny(editorRef().id);
        if(!current||current.isHidden()||htmlSignature(current.getContent())!==htmlSignature(html)){stable=false;break;}
      }
      if(stable)return html;
      log('warn','Описание изменилось после синхронизации Visual. Повторяем синхронизацию один раз.',state.rows[state.index]);
    }
    throw fail(descriptionMismatch(value,await readDescription(),'Описание сбрасывается после Visual'));
  }
  function descriptionMismatch(expected,actual,label){
    const a=textSignature(expected),b=textSignature(actual);
    let at=0;while(at<Math.min(a.length,b.length)&&a[at]===b[at])at++;
    return `${label}. ${a===b?'Текст совпадает, отличается HTML-разметка.':`Текст различается: ожидалось ${a.length} символов, получено ${b.length}; первое различие на позиции ${at+1}.`} Update не нажат.`;
  }
  function publicLink(){return one('a[data-cy="course-slug"]',document,false);}
  function linkSlug(){const a=publicLink();if(!a)return '';try{return decodeURIComponent(new URL(a.href).pathname.split('/').filter(Boolean).pop()||'');}catch{return '';}}
  function editSlugButton(){
    const a=publicLink();if(!a)throw fail('Не найдена ссылка Course URL.');
    let p=a.parentElement;
    for(let depth=0;p&&depth<5;depth++,p=p.parentElement){
      const buttons=[...p.querySelectorAll('button')].filter(b=>visible(b)&&b.querySelector('svg')&&!b.matches('[data-cy="dropdown-trigger"],[data-cy="course-builder-submit-button"]'));
      if(buttons.length===1)return buttons[0];
      // Match the supplied pencil geometry only within the URL block.
      const pencils=buttons.filter(b=>[...b.querySelectorAll('path')].some(path=>(path.getAttribute('d')||'').startsWith('M15.9288 4.20041')));
      if(pencils.length===1)return pencils[0];
      if(buttons.length>1)throw fail('Несколько кнопок рядом с URL. Не удалось однозначно найти карандаш.');
    }
    throw fail('Не найдена кнопка редактирования URL.');
  }
  function slugSave(input){let p=input.parentElement;for(let i=0;p&&i<6;i++,p=p.parentElement){const bs=[...p.querySelectorAll('button')].filter(b=>visible(b)&&/^(Save|Сохранить)$/i.test(b.textContent.trim()));if(bs.length===1)return bs[0];if(bs.length>1)break;}throw fail('Не найдена однозначная кнопка Save рядом с post_name.');}
  async function writeSlug(value){
    if(linkSlug()===value)return;
    let input=one('input[name="post_name"]',document,false);
    if(!input){guard();editSlugButton().click();input=await waitFor(()=>one('input[name="post_name"]',document,false),'поле slug');}
    await field('input[name="post_name"]',value);guard();slugSave(input).click();
    await waitFor(()=>!one('input[name="post_name"]',document,false)&&linkSlug()===value,'сохранение slug',20000);
  }
  function imageKey(src){
    if(!src)return '';try{const u=new URL(src,ORIGIN);return u.origin+decodeURIComponent(u.pathname).replace(/-\d+x\d+(?=\.[^.]+$)/,'');}catch{return String(src);}
  }
  // Compare real image identity rather than exact thumbnail/CDN URL.
  function courseImageStem(src){
    if(!src)return '';
    try{
      const name=decodeURIComponent(String(src).split(/[?#]/)[0].split('/').pop()||'');
      return name.replace(/\.(?:jpe?g|png|webp|gif|avif)$/i,'')
        .replace(/(?:-(?:\d+x\d+|scaled|rotated))+$/gi,'').toLowerCase();
    }catch{return '';}
  }
  function sameCourseImage(actual,expected){
    const a=courseImageStem(actual),b=courseImageStem(expected);
    return !!(a&&b&&a===b);
  }
  function imagePreview(preferredKey=''){
    const all=[...document.querySelectorAll('[data-cy="media-preview"]')];
    const marked=all.filter(e=>e.querySelector('[data-cy="replace-media"]'));
    if(marked.length>1)throw fail('Несколько блоков обложки. Нельзя однозначно выбрать изображение.');
    if(marked.length===1)return marked[0].querySelector('img')?.getAttribute('src')||'';
    // Tutor LMS may replace the preview block and omit the button temporarily.
    const withImages=all.filter(e=>e.querySelector('img[src]'));
    if(withImages.length===1)return withImages[0].querySelector('img').getAttribute('src')||'';
    if(preferredKey){
      const matches=withImages.filter(e=>courseImageStem(e.querySelector('img').getAttribute('src'))===String(preferredKey).toLowerCase());
      if(matches.length===1)return matches[0].querySelector('img').getAttribute('src')||'';
    }
    return '';
  }
  function imageMatch(item,key){
    let filename='';try{filename=imageKey(item.querySelector('img')?.src).split('/').pop().replace(/\.[^.]+$/,'');}catch{}
    return (item.getAttribute('aria-label')||'').trim()===key||filename===key;
  }
  async function writeImage(key,r){
    guard();const old=one('.media-modal',document,false);
    if(old){one('.media-modal-close',old).click();await waitFor(()=>!one('.media-modal',document,false),'закрытие старого окна медиатеки');}
    // У курса без обложки Tutor LMS показывает не Replace Image, а пустой блок с кнопкой Upload Thumbnail
    // (data-cy="upload-media"). Тот же data-cy у Upload Video (Intro Video), его исключаем.
    // Блок может появиться не сразу, поэтому ждём до 10 секунд.
    const coverButton=()=>{
      const replace=[...document.querySelectorAll('[data-cy="media-preview"] [data-cy="replace-media"]')];
      if(replace.length)return replace.length===1?replace[0]:null;
      const all=[...document.querySelectorAll('[data-cy="upload-media"]')].filter(e=>!/video|видео/i.test(e.textContent));
      const shown=all.filter(visible),pool=shown.length?shown:all;
      const named=pool.filter(e=>/thumbnail|миниатюр|обложк|изображ|image/i.test(e.textContent));
      if(pool.length===1)return pool[0];
      if(named.length===1)return named[0];
      // Несколько похожих кнопок: берём ту, что в поле Featured Image.
      const featured=named.filter(e=>{for(let p=e.parentElement,n=0;p&&n<6;p=p.parentElement,n++){const l=p.querySelector('label');if(l)return /featured image|изображение записи|миниатюр|обложк/i.test(l.textContent);}return false;});
      return featured.length===1?featured[0]:null;
    };
    let button=null;
    try{button=await waitFor(coverButton,'кнопка Replace Image или Upload Thumbnail',10000);}
    catch(e){
      if(!/Время ожидания истекло/.test(e.message||''))throw e;
      const seen=[...document.querySelectorAll('[data-cy="replace-media"],[data-cy="upload-media"]')].map(b=>`${b.dataset.cy}:"${b.textContent.trim()}"${visible(b)?'':' (скрыта)'}`).slice(0,8).join(', ')||'нет';
      throw fail('Не найдена единственная кнопка Replace Image или Upload Thumbnail. Найдены: '+seen+'. Update не нажат.');
    }
    const buttons=[button];
    if(button.dataset.cy==='upload-media')log('info','Обложки у курса нет: используем кнопку «'+button.textContent.trim()+'»',r);
    log('info',`Меняем картинку: поиск img=${key}`,r);guard();buttons[0].click();
    const modal=await waitFor(()=>one('.media-modal',document,false),'окно медиатеки');
    let input=one('#media-search-input',modal,false);
    if(!input){const tabs=[...modal.querySelectorAll('.media-router button,.media-router a')].filter(e=>visible(e)&&/^(Media Library|Медиафайлы|Библиотека файлов)$/i.test(e.textContent.trim()));if(tabs.length===1)tabs[0].click();input=await waitFor(()=>one('#media-search-input',modal,false),'поиск медиатеки');}
    input.focus();nativeValue(input,key);input.dispatchEvent(new unsafeWindow.KeyboardEvent('keyup',{bubbles:true,key:'Enter'}));
    await sleep(1200);guard();let stable='',since=0;
    const item=await waitFor(()=>{
      if(one('#media-search-input',modal,false)?.value!==key)return null;
      if([...modal.querySelectorAll('.spinner.is-active,.media-progress-bar')].some(visible)){since=0;return null;}
      const items=[...modal.querySelectorAll('.attachments .attachment')].filter(visible),matches=items.filter(e=>imageMatch(e,key));
      if(matches.length>1)throw fail(`Найдено несколько картинок img=${key}. Update не нажат.`);
      if(items.length!==1||matches.length!==1){since=0;return null;}
      const signature=items[0].getAttribute('data-id')+'|'+items[0].querySelector('img')?.src;
      if(signature!==stable||!since){stable=signature;since=Date.now();return null;}
      return Date.now()-since>=800?items[0]:null;
    },`единственная картинка img=${key}: не найдена или поиск неоднозначен`,30000);
    guard();if(item.getAttribute('aria-checked')!=='true'){const preview=item.querySelector('.attachment-preview');if(!preview)throw fail('Не найдено превью картинки.');preview.click();}
    await waitFor(()=>item.getAttribute('aria-checked')==='true','выбор картинки');
    if(modal.querySelectorAll('.attachments .attachment[aria-checked="true"]').length!==1)throw fail('Выбрано несколько файлов. Update не нажат.');
    const expected=imageKey(item.querySelector('img')?.src);if(!expected)throw fail('Не удалось прочитать адрес картинки.');
    const select=one('.media-button-select',modal);if(select.disabled)throw fail('Select недоступна.');guard();select.click();
    await waitFor(()=>!visible(modal),'закрытие медиатеки');
    let previewSrc='';
    try{
      previewSrc=await waitFor(()=>{
        const src=imagePreview(key);
        return sameCourseImage(src,expected)?src:null;
      },'новая обложка',30000);
    }catch(e){
      if(!/Время ожидания истекло/.test(e.message||''))throw e;
      const previews=[...document.querySelectorAll('[data-cy="media-preview"] img')]
        .map(img=>img.getAttribute('src')||'').slice(0,5);
      throw fail('Выбор фото выполнен, но новая обложка не подтверждена. img='+key+'; ожидалось: '+expected+'; превью: '+JSON.stringify(previews)+'. Update не нажат.');
    }
    if(imageKey(previewSrc)!==expected)
      log('info','Превью использует другой размер, формат или CDN: '+previewSrc+'. Имя изображения совпадает с img='+key+'.',r);
    log('info','Картинка '+key+' подтверждена по имени файла. Заполняем остальные поля.',r);
    return expected;
  }
  async function ready(allowStop=false){
    await waitFor(()=>one('input[name="post_title"]',document,false)&&one('input[name="course_price"]',document,false)&&one('input[name="course_sale_price"]',document,false)&&one('button[data-cy="course-builder-submit-button"]',document,false),'поля Tutor LMS',45000,allowStop);
    await sleep(700);guard(allowStop);
  }
  function currentCourse(){try{return courseURL(location.href).id;}catch{return '';}}
  async function snapshot(allowStop=false){return {title:one('input[name="post_title"]').value,price:one('input[name="course_price"]').value,sale:one('input[name="course_sale_price"]').value,html:await readDescription(allowStop),slug:linkSlug(),url:publicLink()?.href||'',image:imageKey(imagePreview())};}
  function differences(actual,expected,persisted=false){const errors=[];
    if(expected.image!==undefined&&!sameCourseImage(actual.image,expected.image))errors.push('Изображение курса');
    if(actual.title!==expected.title)errors.push('Title');
    const sale=String(actual.sale??'').trim();
    if(sale!==''&&!(persisted&&state.settings.acceptZeroSale&&/^0+(?:[.,]0+)?$/.test(sale)))errors.push(`Sale Price не пустое (значение: ${JSON.stringify(sale)})`);
    try{if(price(actual.price)!==price(expected.price))errors.push('Regular Price');}catch{errors.push('Regular Price');}
    if(htmlSignature(actual.html)!==htmlSignature(expected.html))errors.push('Description / HTML');
    if(actual.slug!==expected.slug)errors.push('slug');return errors;
  }
  function navigate(url){
    guard(true);
    const r=state.rows[state.index];
    if(r?.status==='verifying')r.verifyFromDocument=DOCUMENT_ID;
    persist();
    sessionStorage.setItem(TICKET,JSON.stringify({tab:tabId,at:Date.now(),url,run:state.run}));
    leaving=true;
    // If a beforeunload prompt or navigation failure prevents leaving, unlock the UI.
    let departed=false;
    window.addEventListener('pagehide',()=>{departed=true;},{once:true});
    setTimeout(()=>{
      if(departed||!leaving||!owned())return;
      leaving=false;busy=false;halted=true;state.running=false;sessionStorage.removeItem(TICKET);
      log('error','Переход не завершился за 20 секунд. Если браузер спрашивает о выходе со страницы, подтвердите переход. Иначе обновите страницу вручную и нажмите «Продолжить».',r);
      release();render();
    },20000);
    if(new URL(url,location.href).href===location.href)location.reload();
    else location.assign(url);
  }
  function release(){Unified.disconnectCourses?.();clearInterval(leaseTimer);if(owned())GM_setValue(LEASE,null);Unified.release('courses');}
  async function acquire(){
    Unified.claim('courses');
    const old=GM_getValue(LEASE,null);
    if(old&&old.expires>Date.now()&&old.tab!==tabId)throw fail('Очередь работает в другой вкладке. Остановите её там или подождите 20 секунд после закрытия.');
    GM_setValue(LEASE,{tab:tabId,expires:Date.now()+20000});await sleep(180);
    if(!owned())throw fail('Не удалось получить управление очередью.');
    Unified.check('courses');
    Unified.observeCourses?.();
    leaseTimer=setInterval(()=>{if(!owned()){halted=true;clearInterval(leaseTimer);return;}GM_setValue(LEASE,{tab:tabId,expires:Date.now()+20000});},4000);
  }
  async function betweenCourses(){
    const end=Date.now()+state.settings.delay*1000;
    while(Date.now()<end){guard();await sleep(Math.min(200,end-Date.now()));}
    guard();
  }
  function stop(asPause=false){
    state.paused=asPause;
    if(state.owner!==tabId || !busy){state.running=false;halted=true;persist();release();render();return;}
    halted=true;state.running=false;persist();render();
    log('info',`${asPause?'Пауза':'Стоп'} запрошена. Новые действия прекращаются; уже отправленный Update будет проверен. Следующий курс не откроется.`);
  }
  async function run(){
    if(busy)return;busy=true;leaving=false;
    try{
      while(true){
        guard();
        let i=state.index;
        if(i<0||!state.rows[i]||!ACTIVE.has(state.rows[i].status))i=state.rows.findIndex(r=>r.status==='pending');
        if(i<0){state.running=false;state.phase='idle';state.index=-1;persist();log('info','Очередь завершена. Можно скачать отчёт.');break;}
        state.index=i;const r=state.rows[i];
        try{
          if(currentCourse()!==r.id||(['pending','filling'].includes(r.status)&&r.dirtyDocument===DOCUMENT_ID)){stage(r,'opening',currentCourse()===r.id?'Перезагружаем редактор после отменённых изменений':'Переход к редактору');navigate(r.url);return;}
          log('info','Ожидаем поля редактора (до 45 секунд)',r);
          await ready(state.phase==='verifying'||state.phase==='saving');
          if(r.expected && ['saving','verifying'].includes(r.status)){
            stage(r,'verifying','Читаем значения после перезагрузки');
            const actual=await snapshot(true);
            if(r.slug && actual.slug.startsWith(r.expected.slug+'-') && /^\d+$/.test(actual.slug.slice(r.expected.slug.length+1))){
              log('warn',`WordPress добавил суффикс к slug: ${actual.slug}. Фактический адрес сохранён в отчёте.`,r);
              r.expected.slug=actual.slug;
            }
            const mismatch=differences(actual,r.expected,true);
            r.actualSale=actual.sale;r.actualImage=actual.image;
            if(String(actual.sale).trim()!==''&&state.settings.acceptZeroSale&&/^0+(?:[.,]0+)?$/.test(String(actual.sale).trim()))log('warn',`Сайт вернул Sale Price = ${actual.sale}. Ноль принят по включённой настройке; перед Update поле очищалось.`,r);
            r.actualURL=actual.url;r.checked=new Date().toISOString();
            if(mismatch.length){r.status='review';r.message=`После загрузки не совпали: ${mismatch.join(', ')}. Повторное сохранение не выполнялось.`;log('error',r.message,r);}
            else{r.status='done';r.message='Сохранение подтверждено повторной загрузкой';log('ok',r.message,r);}
            state.phase='idle';state.index=-1;persist();
            if(single||halted||(r.status==='review'&&state.settings.stopOnError)){state.running=false;persist();break;}
            await betweenCourses();continue;
          }
          stage(r,'filling','Проверка курса и заполнение полей');r.dirtyDocument=DOCUMENT_ID;
          r.before=await snapshot();persist();
          let selectedImage;if(r.img)selectedImage=await writeImage(r.img,r);
          if(r.title)await field('input[name="post_title"]',r.title);
          if(r.slug)await writeSlug(r.slug);
          await field('input[name="course_sale_price"]','');
          if(r.price!==null)await field('input[name="course_price"]',r.price);
          // Description is last: price/title updates can re-render a controlled editor.
          await sleep(500);guard();
          let normalized=r.before.html;
          if(r.description){log('info','Цены заполнены. Синхронизируем Description: Text → Visual',r);normalized=await writeDescription(r.description);}
          guard();
          r.expected={title:r.title||r.before.title,slug:r.slug||r.before.slug,html:normalized,price:r.price??r.before.price,sale:'',...(r.img?{image:selectedImage}:{})};
          const filled=await snapshot(), mismatch=differences(filled,r.expected);
          if(mismatch.length)throw fail(`Проверка заполнения: ${mismatch.join(', ')}. ${mismatch.includes('Description / HTML')?descriptionMismatch(r.expected.html,filled.html,'Повторное чтение Description'):''}`);
          guard();
          if(!r.description){
            const ta=editorRef();
            if(visible(ta)){
              const vb=editorButton(ta.id,'tmce');if(!vb)throw fail('Не найдена кнопка Visual.');vb.click();
              const ed=await waitFor(()=>{const e=tiny(ta.id);return e&&!e.isHidden()&&e.initialized?e:null;},'Visual перед Update',20000);
              if(htmlSignature(ed.getContent())!==htmlSignature(r.expected.html))throw fail('Visual изменил существующее описание. Update не нажат.');
            }
          }
          guard();
          if(single&&state.settings.preview!==false){
            log('info','Предпросмотр: поля заполнены, ждём подтверждения перед Update',r);
            if(!await previewChanges(r))throw CANCEL;
            guard();
          }
          // snapshot does not switch a working Visual editor back to Text.
          const button=one('button[data-cy="course-builder-submit-button"]');
          if(button.disabled||button.getAttribute('aria-disabled')==='true')throw fail('Кнопка Update недоступна.');
          stage(r,'saving','Отправляем Update');r.saveAt=Date.now();r.saveDocument=DOCUMENT_ID;persist();
          button.click();
          // Wait for busy state to finish, or use a conservative delay when the site exposes none.
          let sawBusy=false, idleSince=0;const started=Date.now();
          while(Date.now()-started<45000){
            guard(true);const b=one('button[data-cy="course-builder-submit-button"]',document,false);
            const working=!b||b.disabled||b.getAttribute('aria-busy')==='true'||/updating|saving|сохранение/i.test(b.textContent);
            if(working){sawBusy=true;idleSince=0;}else if(!idleSince)idleSince=Date.now();
            if(sawBusy&&idleSince&&Date.now()-idleSince>1500&&Date.now()-started>3000)break;
            if(!sawBusy&&Date.now()-started>12000)break;
            await sleep(300);
          }
          if(sawBusy&&!idleSince)throw fail('Update не завершился за 45 секунд. Результат требует проверки.');
          stage(r,'verifying','Перезагрузка для проверки сохранения');
          state.stopAfterVerify=halted||single;persist();
          navigate(r.url);return;
        }catch(e){
          if(e===STOP)throw e;
          if(e===CANCEL){r.status='pending';delete r.expected;r.message='Предпросмотр отменён: Update не нажат, изменения в редакторе не сохранены.';state.phase='idle';state.index=-1;state.running=false;persist();log('info',r.message,r);break;}
          r.status=r.expected&&r.saveAt?'review':'error';r.message=e.message||String(e);state.phase='idle';state.index=-1;persist();log('error',r.message,r);
          if(e.fatal||halted||single||state.settings.stopOnError){state.running=false;persist();break;}
          await betweenCourses();
        }
      }
    }catch(e){if(e!==STOP)log('error',e.message||String(e));state.running=false;persist();}
    finally{if(!leaving){busy=false;state.running=false;persist();release();render();}}
  }
  // Предпросмотр «было → станет» перед Update в режиме «Один курс».
  async function previewChanges(r){
    const b=r.before||{},x=r.expected||{};
    const short=h=>{const t=textSignature(h||'');return t.length>400?t.slice(0,400)+'…':t;};
    const line=(name,before,after,changed)=>`<tr class="${changed?'chg':''}"><td>${name}</td><td>${before}</td><td>${after}</td></tr>`;
    const img=src=>src?`<img src="${esc(src)}" alt=""><br><small class="mono">${esc(courseImageStem(src))}</small>`:'—';
    const rows=[
      line('Title',esc(b.title||'—'),esc(x.title||'—'),b.title!==x.title),
      line('Slug',esc(b.slug||'—'),esc(x.slug||'—'),b.slug!==x.slug),
      line('Regular Price',esc(b.price||'—'),esc(x.price||'—'),String(b.price||'')!==String(x.price||'')),
      line('Sale Price',esc(b.sale||'—'),'— (очищается)',String(b.sale||'').trim()!==''),
      line('Description',`${esc(short(b.html))}<br><small>${textSignature(b.html||'').length} симв.</small>`,`${esc(short(x.html))}<br><small>${textSignature(x.html||'').length} симв.</small>`,htmlSignature(b.html||'')!==htmlSignature(x.html||'')),
      ...(x.image!==undefined?[line('Обложка',img(b.image),img(x.image),!sameCourseImage(b.image,x.image))]:[])
    ].join('');
    root.querySelector('.preview')?.remove();
    const d=document.createElement('div');d.className='detail preview';
    d.innerHTML=`<header><b>Предпросмотр · строка ${r.excelRow} · ID ${esc(r.id)}</b></header><p class="hint">Поля уже заполнены в редакторе, Update ещё не нажат. Изменённые поля выделены. Проверьте результат и на самой странице.</p><table class="cmp"><thead><tr><th style="width:110px">Поле</th><th>Было</th><th>Станет</th></tr></thead><tbody>${rows}</tbody></table><div class="actions"><button class="primary" data-ok>✓ Сохранить (Update)</button><button class="danger" data-cancel>Отменить</button></div>`;
    let answer=null;d.querySelector('[data-ok]').onclick=()=>{answer=true;};d.querySelector('[data-cancel]').onclick=()=>{answer=false;};
    panel.append(d);Unified.show?.();
    try{while(answer===null){guard();await sleep(200);}}finally{d.remove();}
    return answer;
  }
  async function start(oneOnly=false,automatic=false){
    if(starting)return;
    if(tBusy){message('Очередь преподавателей уже работает. Остановите её перед запуском курсов.');return;}
    if(busy){message('Уже выполняется: '+(state.rows[state.index]?.message||state.phase)+'. Для остановки нажмите «Стоп».');return;}
    state=GM_getValue(KEY,empty());
    starting=true;
    try{
      authCheck();await acquire();halted=false;single=oneOnly;
      if(!automatic)state.paused=false;
      state.owner=tabId;state.run=automatic?state.run:uid();state.running=true;
      if(state.stopAfterVerify){single=true;state.stopAfterVerify=false;}
      state.single=single;
      // A resumed interrupted save is verified on a fresh page before any new mutation.
      const r=state.rows[state.index];
      if(!automatic&&r&&['saving','verifying'].includes(r.status)&&r.expected){
        const previousDocument=r.verifyFromDocument||r.saveDocument;
        state.phase='verifying';r.status='verifying';
        if(!previousDocument||previousDocument===DOCUMENT_ID||currentCourse()!==r.id){
          busy=true;log('info','Возобновление: загружаем курс заново для проверки, без повторного Update',r);
          persist();navigate(r.url);return;
        }
        log('info','Возобновление на новой странице: проверяем сохранённые поля',r);
      }
      state.single=single;persist();render();await run();
    }catch(e){state.running=false;persist();release();log('error',e.message||String(e));}
    finally{starting=false;}
  }

  const css=`
    :host{all:initial;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#182438;color-scheme:light}
    *{box-sizing:border-box}button,input,select{font:inherit}button{cursor:pointer;border:1px solid #d9e1eb;border-radius:9px;padding:8px 12px;background:#fff;color:#26354c;font-weight:600}button:hover{background:#f0f4fa}button:disabled{opacity:.42;cursor:default}button:focus-visible,input:focus,select:focus{outline:2px solid #4f7df3;outline-offset:2px}
    .panel{position:fixed;right:22px;bottom:20px;width:710px;height:650px;max-width:calc(100vw - 24px);max-height:calc(100vh - 40px);background:#fff;box-shadow:0 18px 70px #0f233b40;border:1px solid #dae2ee;border-radius:16px;display:flex;flex-direction:column;overflow:hidden;resize:both}
    .panel.full{inset:24px;width:auto;height:auto;max-width:none;max-height:none;resize:none}.head{background:#14263e;color:white;padding:16px 18px;display:flex;align-items:center;gap:12px;cursor:move;touch-action:none}.logo{height:36px;width:36px;background:#4275ed;display:grid;place-items:center;border-radius:10px;font-size:18px;font-weight:800}.head b{font-size:16px;letter-spacing:.2px}.head small{color:#b1c2d9;display:block;font-size:11px}.head .spacer{flex:1}.icon{background:#ffffff13;color:#fff;border-color:#ffffff22;padding:4px 9px}
    .topmodes{display:flex;flex-shrink:0;padding:0 16px;background:#f5f7fb;border-bottom:1px solid #dce5f2;gap:10px}.topmodes button{flex:1;border:none;border-bottom:3px solid transparent;border-radius:0;background:transparent;padding:12px 8px;color:#64758e}.topmodes button.on{color:#2458ce;border-bottom-color:#3269e8;background:#eaf1ff}.body{display:flex;flex-direction:column;min-height:0;flex:1}.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;padding:14px 16px 10px}.card{border:1px solid #e4eaf2;border-radius:10px;padding:9px 12px;background:#fafbfd}.card b{display:block;font-size:21px;line-height:1.25}.card span{font-size:11px;color:#68778c}.card.done b{color:#16835e}.card.bad b{color:#bd4f39}
    .progress{height:5px;background:#eaf0f8;margin:0 16px;border-radius:5px;overflow:hidden}.progress i{height:100%;display:block;background:#4076ed;transition:width .3s}.current{padding:10px 16px;display:flex;gap:8px;align-items:center;color:#586b83;min-height:42px}.dot{height:8px;width:8px;background:#93a1b3;border-radius:50%;flex:none}.dot.run{background:#3974ee;box-shadow:0 0 0 4px #e5edff}.current span:last-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .actions{display:flex;gap:7px;flex-wrap:wrap;padding:0 16px 12px}.primary{background:#3468df!important;border-color:#3468df!important;color:white}.danger{color:#b04439;border-color:#eabcb6;background:#fff7f6}.tabs{display:flex;overflow-x:auto;flex-shrink:0;padding:0 16px;border-bottom:1px solid #e4eaf2;gap:18px}.tabs button{flex-shrink:0;border:0;border-radius:0;padding:10px 0;color:#7a889a;background:none;font-size:12px}.tabs button.on{color:#265cce;border-bottom:2px solid #3468df}
    .view{padding:12px 16px;min-height:0;flex:1;overflow:auto}.hidden{display:none!important}.tools{display:flex;gap:8px;margin-bottom:10px}input,select{border:1px solid #dce3ed;border-radius:8px;background:#fff;padding:8px;color:#22324a;min-width:0}input[type=search]{flex:1}table{border-collapse:collapse;width:100%;table-layout:fixed;font-size:12px}th{text-align:left;color:#7c899b;font-size:10px;text-transform:uppercase;letter-spacing:.5px;padding:8px 6px;background:#f7f9fc;position:sticky;top:0}td{padding:10px 6px;border-bottom:1px solid #edf1f6;vertical-align:top}tr.currentrow{background:#eff5ff}td .title{font-weight:600;line-height:1.4;display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}td small{color:#8290a2;display:block;font-size:10px}td button{padding:3px 7px;font-size:11px}.badge{font-size:10px;padding:3px 7px;border-radius:6px;display:inline-block;white-space:nowrap;background:#eef2f7;color:#62738a}.badge.done{background:#e4f5ec;color:#147c55}.badge.error,.badge.review{background:#fff0e8;color:#b24b28}.badge.filling,.badge.opening,.badge.saving,.badge.verifying{background:#e7efff;color:#2b62ce}
    .foot{padding:10px 16px;border-top:1px solid #e4eaf2;display:flex;align-items:center;gap:8px;background:#fafbfd;font-size:11px;color:#7a889a}.foot span{flex:1}.foot button{padding:4px 8px;font-size:11px}.empty{text-align:center;padding:28px 16px;color:#77869b}.empty b{display:block;color:#31435c;font-size:16px;margin-bottom:6px}.drop{border:2px dashed #c4d2e9;border-radius:12px;text-align:center;padding:20px;margin:4px 0 12px;background:#f7faff}.drop.over{border-color:#3468df;background:#eaf1ff}.drop label{cursor:pointer;color:#2b63d4;font-weight:700}.drop small{display:block;margin-top:5px;color:#7b8a9e}.mapping{display:grid;grid-template-columns:120px 1fr;gap:8px;align-items:center}.mapping label{color:#61728a}.hint{font-size:12px;color:#6d7e94;margin:10px 0}.notice{padding:10px 12px;background:#fff7e8;border:1px solid #f0d8aa;border-radius:9px;color:#835e24;font-size:12px;margin-bottom:10px}.setting{display:flex;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid #edf1f6}.setting input[type=number]{width:80px}.setting div{flex:1}.setting small{display:block;color:#7a899c}.logline{display:grid;grid-template-columns:65px 50px 1fr;gap:8px;padding:8px 0;border-bottom:1px solid #edf1f6;font-size:11px;overflow-wrap:anywhere}.logline time{color:#8a97a8}.logline.error{color:#a83f2f}.logline.ok{color:#147c55}.help h3{font-size:13px;color:#263d5c}.help p,.help li{color:#61728a;font-size:12px}.help ol{padding-left:20px}.pill{position:fixed;right:22px;bottom:20px;border-radius:14px;background:#14263e;color:#fff;padding:12px 18px;box-shadow:0 8px 30px #0f233b40}button.pill:hover,button.pill:focus-visible{background:#24466b;color:#fff;border-color:#5680ae}.detail{position:absolute;inset:70px 12px 12px;background:white;z-index:4;border:1px solid #ccd8e9;box-shadow:0 10px 40px #14263e33;border-radius:12px;padding:16px;overflow:auto}.detail header{display:flex;justify-content:space-between;gap:10px}.detail pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#f5f7fb;padding:10px;border-radius:8px;font:11px/1.6 monospace}.detail a{color:#2965dc;overflow-wrap:anywhere}.errorbox{position:absolute;bottom:54px;left:16px;right:16px;z-index:8;padding:12px;background:#fff0ee;border:1px solid #e8b9af;border-radius:10px;color:#a13e2e;box-shadow:0 6px 20px #0002}.errorbox button{float:right;padding:0 6px}.mono{font-family:monospace}.btn{display:inline-block;cursor:pointer;border:1px solid #d9e1eb;border-radius:9px;padding:8px 12px;background:#fff;color:#26354c;font-weight:600}.btn:hover{background:#f0f4fa}.box{border:1px solid #e4eaf2;border-radius:12px;padding:12px;margin:12px 0;background:#fafbfd}.box b{display:block;margin-bottom:4px}.box small{display:block;color:#7b8a9e;margin-bottom:8px}.check{font-size:12px;margin-top:10px}.check table td{padding:5px 6px}.check .sum{padding:8px 10px;border-radius:8px;margin-bottom:8px;background:#eef8f3;color:#16654a}.check .sum.bad{background:#fff0ee;color:#a13e2e}.check .warn td:last-child{color:#946200}.check .err td:last-child{color:#b04439}.cmp td{word-break:break-word}.cmp tr.chg td{background:#fffbe8}.cmp tr.chg td:first-child{font-weight:700}.cmp img{max-width:120px;max-height:80px;border-radius:6px}.preview .actions{padding:12px 0 0}
    @media(max-width:550px){.panel{right:8px;bottom:8px;max-width:calc(100vw - 16px)}.actions button{font-size:11px;padding:7px}.stats{gap:4px}.card{padding:7px}.tabs{gap:12px}}
  `;

  Unified.css=css;
  async function restoreBackup(file, tutors=false){
    if(!file || !(tutors?tEditable():editable()) || Unified.occupiedByOther('courses'))return;
    try{
      if(file.size>25*1024*1024)throw fail('Резервная копия больше 25 МБ.');
      const data=JSON.parse(await file.text());
      if(data.version!==1||!Array.isArray(data.rows)||!Array.isArray(data.logs)||!data.settings)throw fail('Неверный формат резервной копии.');
      for(const row of data.rows){
        if(!row||typeof row!=='object'||!Object.hasOwn(LABEL,row.status)||typeof row.key!=='string')throw fail('Некорректная строка очереди.');
        if(!row.invalid){
          const parsed=tutors?tURL(row.url):courseURL(row.url);
          if(parsed.id!==row.id)throw fail('ID строки не совпадает с URL.');
        }
      }
      if(!confirm('Восстановить очередь, журнал и настройки из JSON? Текущая очередь этого раздела будет заменена. Автоматический запуск отключён.'))return;
      data.running=false;data.owner=null;data.paused=true;
      if(tutors){tState={...tEmpty(),...data};tPersist();tRender();}
      else{state={...empty(),...data};persist();render();}
      message('Резервная копия восстановлена. Проверьте очередь и нажмите «Продолжить».');
    }catch(e){message('Восстановление JSON: '+e.message);}
  }

  function mount(){
    const host=document.createElement('div');host.id='yc-course-manager';host.style.cssText='position:fixed;z-index:2147483646;inset:0;pointer-events:none';Unified.courseSlot.append(host);host.style.cssText='display:flex;flex:1;min-height:0;position:relative';
    root=host.attachShadow({mode:'open'});
    root.innerHTML=`<style>${css}:host>section,:host>button{pointer-events:auto}</style><button class="pill hidden" id="pill">Курсы · открыть панель</button><section class="panel" id="panel">
      <header class="head" id="drag"><div class="logo">C</div><div><b>Course Manager</b><small>${esc(location.hostname)} · TUTOR LMS${Unified.VERSION?' · v'+esc(Unified.VERSION):''}</small></div><span class="spacer"></span><button class="icon" id="full" title="На весь экран">⛶</button><button class="icon" id="min" title="Свернуть">—</button></header>
      <div class="body"><div class="stats"><div class="card"><b id="total">0</b><span>Курсов в файле</span></div><div class="card done"><b id="done">0</b><span>Проверено и готово</span></div><div class="card"><b id="pending">0</b><span>В очереди / работе</span></div><div class="card bad"><b id="errors">0</b><span>Ошибки / проверка</span></div></div>
      <div class="progress"><i id="bar"></i></div><div class="current"><i class="dot" id="dot"></i><span id="current">Загрузите файл с курсами</span></div>
      <div class="actions"><button class="primary" id="start">▶ Начать</button><button id="one">Один курс</button><button id="pause">Ⅱ Пауза</button><button class="danger" id="stop">■ Стоп</button><button id="retry">Повторить ошибки</button><button id="report">↓ Отчёт</button></div>
      <nav class="tabs"><button data-tab="queue" class="on">Очередь</button><button data-tab="processed">Обработанные</button><button data-tab="import">Импорт Excel</button><button data-tab="mdel">Удаление картинок</button><button data-tab="log">Журнал</button><button data-tab="settings">Настройки</button><button data-tab="help">Как работать</button></nav>
      <div class="view" id="queue"><div class="tools"><input type="search" id="search" placeholder="Название или ID курса…"><select id="filter"><option value="all">Все статусы</option><option value="pending">В очереди</option><option value="done">Выполнено</option><option value="error">Ошибки и проверка</option><option value="skipped">Пропущено</option></select></div><div id="rows"></div></div>
      <div class="view hidden" id="import"><div class="tools"><button id="template">↓ Шаблон Excel</button><span style="flex:1"></span><button class="danger" id="resetAll">Очистить форму и всю историю</button></div><div class="drop" id="drop"><label for="file">Выбрать Excel-файл</label><input id="file" type="file" accept=".xlsx,.xls,.csv" hidden><small>Или перетащите сюда · .xlsx / .xls / .csv</small><small id="filename">Данные читаются локально в браузере</small></div><div id="mapping" class="hidden"><div class="mapping"><label>Лист</label><select id="sheet"></select><label>Название</label><select id="mapTitle"></select><label>Курс (ссылка, ID или slug)</label><select id="mapURL"></select><label>HTML-описание</label><select id="mapDescription"></select><label>Обычная цена</label><select id="mapPrice"></select><label>Картинка img (необязательно)</label><select id="mapImg"></select></div><p class="hint">Курс можно указать ссылкой редактора с course_id, просто числовым ID, публичной ссылкой на курс или его slug: ID будет найден на текущем сайте. Цены 3.42€, €3,42 или 3.42 EUR станут 3.42; в WordPress передаётся только число. Пустые значения не заменяют существующие поля. img необязателен: цифры в текстовом формате Excel. Картинка заменяется первой. Порядок очереди (перемешивать или как в Excel) задаётся в «Настройках»; исходные номера строк Excel сохраняются.</p><div class="tools"><button id="check">Проверить файл</button><label class="hint" style="margin:0;align-self:center"><input type="checkbox" id="checkImages" checked> и картинки в медиатеке</label><span style="flex:1"></span><button class="primary" id="load">Загрузить в очередь</button></div><div id="checkResult" class="check"></div></div><p class="hint">Новая загрузка заменяет текущую очередь. Перед этим можно скачать отчёт. Заголовки должны находиться в первой строке.</p>${uploaderHTML('c')}</div>
      <div class="view hidden" id="mdel"><div class="notice">Удаление из медиатеки необратимо: файлы удаляются навсегда, без корзины. Очередь курсов этот раздел не меняет.</div><div class="drop" id="md-drop"><label for="md-file">Выбрать Excel-файл</label><input id="md-file" type="file" accept=".xlsx,.xls,.csv" hidden><small>Или перетащите сюда · картинки ищутся по столбцу img</small><small id="md-filename">Файл не выбран</small></div><div id="md-mapping" class="hidden"><div class="mapping"><label>Лист</label><select id="md-sheet"></select><label>Столбец img</label><select id="md-col"></select></div></div><p class="hint">Или вставьте значения img вручную, по одному в строке:</p><textarea id="md-list" rows="4" style="width:100%;box-sizing:border-box;border:1px solid #dce3ed;border-radius:8px;padding:8px;font:12px monospace" placeholder="46020317267655"></textarea><p class="hint">Ищется файл, имя которого без расширения и суффиксов WordPress (-150x150, -scaled) точно совпадает со значением img. Сначала нажмите «Найти», проверьте список, снимите галочки с лишнего и только потом удаляйте.</p><div class="tools"><button id="md-find">Найти в медиатеке</button><span style="flex:1"></span><button id="md-report" disabled>↓ Отчёт</button><button class="danger" id="md-delete" disabled>Удалить выбранные</button></div><div id="md-result" class="check"></div></div>
      <div class="view hidden" id="log"><div class="tools"><button id="downloadLog">↓ Скачать журнал</button><span class="hint">Последние 1500 событий</span></div><div id="logs"></div></div>
      <div class="view hidden" id="settings"><label class="setting"><div>Пауза между курсами<small>Секунды после проверки сохранения</small></div><input id="delay" type="number" min="1" max="60" value="3"></label><label class="setting"><input id="stopOnError" type="checkbox"><div>Останавливаться при любой ошибке<small>Потеря авторизации всегда останавливает очередь</small></div></label><label class="setting"><input id="shuffle" type="checkbox"><div>Перемешивать курсы при импорте<small>Выключите, чтобы очередь шла в порядке строк Excel. Действует на следующий импорт.</small></div></label><label class="setting"><input id="preview" type="checkbox"><div>Предпросмотр в режиме «Один курс»<small>Перед Update показать «было → станет» и дождаться подтверждения</small></div></label><label class="setting"><input id="acceptZeroSale" type="checkbox"><div>При проверке принимать Sale Price = 0<small>Только если сайт возвращает ноль вместо пустого поля. Перед Update поле всё равно очищается.</small></div></label><div class="setting"><div>Slug из Title<small>Генерируется автоматически, если Title заполнен</small></div><span class="badge done">Включено</span></div><div class="setting"><div>Очищать Sale Price<small>Для каждого обрабатываемого курса, включая значение 0</small></div><span class="badge done">Всегда</span></div><p class="hint">После Update страница перезагружается. «Выполнено» появляется только после сверки сохранённых полей. По умолчанию требуется пустое Sale Price. При необходимости разрешите нулевое значение переключателем выше. Ненулевая скидка всегда считается расхождением.</p><button id="backup">↓ Резервная копия JSON</button></div>
      <div class="view help hidden" id="help"><h3>Курсы — как работать</h3><ol><li>Откройте админ-панель сайта <strong>${esc(location.hostname)}</strong> и войдите с правами на редактирование курсов.</li><li>На вкладке «Курсы» откройте «Импорт Excel», выберите файл и лист. Сопоставьте Title, Course URL, Description, Regular Price; img необязателен.</li><li>Курс указывается ссылкой редактора <code>page=create-course&amp;course_id=…</code>, числовым ID, публичной ссылкой или slug курса на <strong>${esc(location.hostname)}</strong>. Чужие домены отклоняются. Кнопка «Проверить файл» заранее покажет ошибки и отсутствующие картинки. Готовый шаблон: «↓ Шаблон Excel».</li><li>Нажмите «Загрузить в очередь»: по умолчанию курсы перемешиваются (можно выключить в «Настройках»), номер исходной строки Excel сохраняется в журнале и отчёте. Затем нажмите «Один курс»: перед Update откроется предпросмотр «было → станет». Если результат правильный, нажмите «Начать» для остальных.</li><li>Скрипт обновит заголовок, slug, цену, HTML и, если указан img, обложку; Sale Price очищается. После Update он перезагрузит редактор и сверит сохранение.</li><li>В конце скачайте «Отчёт»; подробности ошибок доступны через «⋯» и «Журнал».</li></ol><h3>Пауза и ошибки</h3><p>Используйте «Пауза» или «Стоп» для прекращения новых действий. Уже отправленное сохранение может завершиться; после возобновления оно сначала проверяется. Не редактируйте запись вручную во время автоматизации. При ошибках используйте «Повторить ошибки» только после проверки причины.</p><h3>Описание и изображения</h3><p>Description содержит HTML. Изображение img — числовое имя файла в медиатеке (не WordPress attachment ID). Картинки можно заранее загрузить в медиатеку прямо отсюда: «Импорт Excel» → «Картинки в медиатеку». Пустые значения не перезаписывают существующие поля, кроме Sale Price. Изменение slug само по себе не создаёт редирект со старого адреса.</p><h3>Несколько сайтов</h3><p>На каждом домене своя очередь, журнал и настройки. Для работы с другим сайтом сначала откройте его wp-admin и импортируйте отдельный Excel с адресами именно этого сайта. Данные и история ${esc(location.hostname)} не будут смешаны с другими сайтами.</p></div>
      <footer class="foot"><span id="footer">Очередь сохраняется автоматически</span><button id="prev">←</button><span id="pages" style="flex:none">1 / 1</span><button id="next">→</button></footer></div></section>`;
    panel=root.getElementById('panel');
    const embedded=document.createElement('style');
    embedded.textContent='.panel,.panel.full{position:relative;inset:auto;width:100%;height:100%;max-width:none;max-height:none;resize:none;border:0;border-radius:0;box-shadow:none;flex:1;min-height:0}.head,#pill{display:none!important}.panel>.topmodes{flex-shrink:0}.detail{inset:12px;}.errorbox{bottom:12px}';
    root.append(embedded);
    Unified.courseRoot=root;
    
    tMount();
    Unified.registerCourses({isBusy:()=>busy||tBusy, restoreBackup});
    const on=(id,event,fn)=>root.getElementById(id).addEventListener(event,fn);
    on('start','click',()=>start(false));on('one','click',()=>start(true));on('stop','click',()=>stop(false));on('pause','click',()=>stop(true));on('resetAll','click',resetAll);
    on('min','click',()=>{panel.classList.add('hidden');root.getElementById('pill').classList.remove('hidden');});
    const show=()=>{panel.classList.remove('hidden');root.getElementById('pill').classList.add('hidden');};
    on('pill','click',show);GM_registerMenuCommand('Открыть Course Manager',()=>Unified.show());
    on('full','click',()=>{expanded=!expanded;panel.classList.toggle('full',expanded);panel.style.left='';panel.style.top='';});
    root.querySelectorAll('[data-tab]').forEach(b=>b.addEventListener('click',()=>tab(b.dataset.tab)));
    on('search','input',e=>{search=e.target.value;page=0;renderRows();});on('filter','change',e=>{filter=e.target.value;page=0;renderRows();});
    on('prev','click',()=>{page=Math.max(0,page-1);renderRows();});on('next','click',()=>{page++;renderRows();});
    on('file','change',e=>readFile(e.target.files[0]));on('sheet','change',mapping);
    const drop=root.getElementById('drop');drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});drop.addEventListener('dragleave',()=>drop.classList.remove('over'));drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('over');readFile(e.dataTransfer.files[0]);});
    on('load','click',loadQueue);on('check','click',checkFile);on('template','click',()=>downloadTemplate('course'));bindUploader('c');bindMediaDelete();on('report','click',report);on('downloadLog','click',downloadLog);
    on('backup','click',()=>download(JSON.stringify(state,null,2),EXPORT_PREFIX+'course-manager-backup.json','application/json'));
    on('retry','click',()=>{if(!editable())return;let n=0;state.rows.forEach(r=>{if(r.status==='error'&&!r.invalid){r.status='pending';r.message='Повторная попытка';delete r.expected;delete r.saveAt;n++;}});persist();log('info',`Возвращено в очередь: ${n}`);});
    on('delay','change',e=>{if(!editable())return;state.settings.delay=Math.min(60,Math.max(1,Number(e.target.value)||3));e.target.value=state.settings.delay;persist();});
    on('acceptZeroSale','change',e=>{if(!editable())return;state.settings.acceptZeroSale=e.target.checked;persist();});
    on('shuffle','change',e=>{if(!editable())return;state.settings.shuffle=e.target.checked;persist();});
    on('preview','change',e=>{if(!editable())return;state.settings.preview=e.target.checked;persist();});
    on('stopOnError','change',e=>{if(!editable())return;state.settings.stopOnError=e.target.checked;persist();});
    let drag=null;
    on('drag','pointerdown',e=>{if(e.target.closest('button')||expanded)return;const r=panel.getBoundingClientRect();drag={x:e.clientX-r.left,y:e.clientY-r.top};e.currentTarget.setPointerCapture(e.pointerId);});
    on('drag','pointermove',e=>{if(!drag)return;panel.style.left=Math.max(0,Math.min(innerWidth-panel.offsetWidth,e.clientX-drag.x))+'px';panel.style.top=Math.max(0,Math.min(innerHeight-panel.offsetHeight,e.clientY-drag.y))+'px';panel.style.right='auto';panel.style.bottom='auto';});on('drag','pointerup',()=>drag=null);
    render();if(!state.rows.length)tab('import');
  }
  function tab(name){activeTab=name;page=0;filter='all';root.getElementById('filter').value='all';for(const n of ['queue','import','mdel','log','settings','help'])root.getElementById(n).classList.toggle('hidden',n==='queue'?!['queue','processed'].includes(name):n!==name);root.querySelectorAll('[data-tab]').forEach(b=>b.classList.toggle('on',b.dataset.tab===name));render();}
  function message(s){root.querySelector('.errorbox')?.remove();const e=document.createElement('div');e.className='errorbox';const close=document.createElement('button');close.textContent='×';close.onclick=()=>e.remove();e.append(close,document.createTextNode(s));panel.append(e);}
  function editable(){const l=GM_getValue(LEASE,null);if(busy||(l&&l.expires>Date.now())){message('Сначала остановите обработку и дождитесь завершения текущего действия.');return false;}state=GM_getValue(KEY,empty());return true;}
  function resetAll(){
    if(!editable())return;
    if(!confirm('Полностью очистить приложение? Будут удалены загруженный файл, очередь, обработанные курсы, история, журнал и настройки. Изменения на сайте останутся.'))return;
    halted=true;busy=false;leaving=false;single=false;release();
    sessionStorage.removeItem(TICKET);GM_setValue(LEASE,null);
    state=empty();GM_setValue(KEY,state);
    book=null;importName='';page=0;filter='all';search='';
    root.getElementById('file').value='';root.getElementById('filename').textContent='Данные читаются локально в браузере';
    root.getElementById('sheet').innerHTML='';
    for(const name of ['Title','URL','Description','Price','Img'])root.getElementById('map'+name).innerHTML='';
    root.getElementById('mapping').classList.add('hidden');
    root.getElementById('search').value='';root.getElementById('filter').value='all';
    root.querySelector('.detail')?.remove();root.querySelector('.errorbox')?.remove();
    tab('import');renderRows();renderLogs();
  }
  function render(){if(!root)return;const count=s=>state.rows.filter(r=>s.includes(r.status)).length;
    root.getElementById('total').textContent=state.rows.length;root.getElementById('done').textContent=count(['done']);root.getElementById('pending').textContent=count(['pending',...ACTIVE]);root.getElementById('errors').textContent=count(['error','review']);
    root.getElementById('bar').style.width=(state.rows.length?100*count(['done','skipped'])/state.rows.length:0)+'%';
    const r=state.rows[state.index];root.getElementById('current').textContent=busy?(halted?'Останавливаемся после текущего действия…':`${LABEL[r?.status]||'Запуск'} · ${r?.title||r?.id||'очередь'}`):(state.paused?'На паузе · нажмите «Продолжить»':r&&ACTIVE.has(r.status)?'Приостановлено · продолжение с сохранённого этапа':state.rows.length?`${state.filename} · готово к запуску`:'Загрузите файл с курсами');
    root.getElementById('dot').classList.toggle('run',busy);root.getElementById('start').textContent=(state.paused||state.rows.some(r=>r.status!=='pending'&&!r.invalid))?'▶ Продолжить':'▶ Начать';
    const can=state.rows.some(r=>r.status==='pending'||ACTIVE.has(r.status));root.getElementById('start').disabled=busy||!can;root.getElementById('one').disabled=busy||!can;root.getElementById('stop').disabled=!busy;root.getElementById('pause').disabled=!busy||halted;root.getElementById('resetAll').disabled=busy;root.getElementById('acceptZeroSale').disabled=busy;root.getElementById('acceptZeroSale').checked=!!state.settings.acceptZeroSale;root.getElementById('shuffle').checked=state.settings.shuffle!==false;root.getElementById('preview').checked=state.settings.preview!==false;root.getElementById('shuffle').disabled=busy;root.getElementById('preview').disabled=busy;root.getElementById('check').disabled=busy||importing;root.querySelector('[data-tab=processed]').textContent='Обработанные ('+count(['done','review'])+')';root.getElementById('retry').disabled=busy||!state.rows.some(r=>r.status==='error'&&!r.invalid);root.getElementById('load').disabled=busy||importing;
    root.getElementById('delay').disabled=busy;root.getElementById('stopOnError').disabled=busy;root.getElementById('delay').value=state.settings.delay;root.getElementById('stopOnError').checked=state.settings.stopOnError;
    root.getElementById('footer').textContent=state.updated?'Сохранено локально · '+new Date(state.updated).toLocaleTimeString():'Очередь сохраняется автоматически';
    if(activeTab==='queue'||activeTab==='processed')renderRows();if(activeTab==='log')renderLogs();
  }
  function renderRows(){
    const rows=state.rows.filter(r=>(activeTab==='processed'?['done','review'].includes(r.status):!['done','review'].includes(r.status))&&(filter==='all'||(filter==='error'?['error','review'].includes(r.status):r.status===filter))&&`${r.title} ${r.id}`.toLowerCase().includes(search.toLowerCase()));
    const pages=Math.max(1,Math.ceil(rows.length/25));page=Math.min(page,pages-1);root.getElementById('pages').textContent=`${page+1} / ${pages}`;root.getElementById('prev').disabled=page===0;root.getElementById('next').disabled=page>=pages-1;
    const target=root.getElementById('rows');if(!rows.length){target.innerHTML='<div class="empty"><b>Здесь пока нет курсов</b>Импортируйте Excel или измените фильтр.</div>';return;}
    target.innerHTML=`<table><thead><tr><th style="width:45px">№</th><th>Курс</th><th style="width:65px">Цена</th><th style="width:105px">Статус</th><th style="width:35px"></th></tr></thead><tbody>${rows.slice(page*25,page*25+25).map(r=>`<tr class="${state.rows[state.index]===r?'currentrow':''}"><td>${r.excelRow}</td><td><span class="title" title="${esc(r.title)}">${esc(r.title||'Название без изменений')}</span><small>ID ${esc(r.id||'—')} · ${esc(r.message||r.slug||'')}</small></td><td>${esc(r.price??'—')}</td><td><span class="badge ${r.status}">${LABEL[r.status]}</span></td><td><button data-detail="${r.key}" title="Подробности">⋯</button></td></tr>`).join('')}</tbody></table>`;
    target.querySelectorAll('[data-detail]').forEach(b=>b.onclick=()=>detail(state.rows.find(r=>r.key===b.dataset.detail)));
  }
  function detail(r){root.querySelector('.detail')?.remove();const d=document.createElement('div');d.className='detail';d.innerHTML=`<header><b>Строка ${r.excelRow} · ID ${esc(r.id)}</b><button data-close>Закрыть</button></header><p><span class="badge ${r.status}">${LABEL[r.status]}</span> ${esc(r.message)}</p><p><strong>${esc(r.title||'Название не изменяется')}</strong></p><p>Цена: ${esc(r.price??'не изменяется')} · Sale Price: очистить</p><p>Новый slug: <span class="mono">${esc(r.slug||'не изменяется')}</span></p><p><a href="${esc(r.url||'#')}" target="_blank" rel="noopener noreferrer">Открыть редактор в другой вкладке</a></p>${r.actualURL?`<p>Фактический URL: ${esc(r.actualURL)}</p>`:''}<p>Картинка img: ${esc(r.img||'без изменений')}</p><h4>Description</h4><pre>${esc(r.description||'Не изменяется')}</pre><div class="actions"><button data-verify>Проверить сохранение повторно</button><button data-skip>Пропустить</button><button data-reset>Вернуть в очередь</button></div>`;
    d.querySelector('[data-close]').onclick=()=>d.remove();
    d.querySelector('[data-verify]').disabled=!r.expected||!r.saveAt;
    d.querySelector('[data-verify]').onclick=()=>{if(!editable())return;const row=state.rows.find(x=>x.key===r.key);row.status='verifying';row.verifyFromDocument=DOCUMENT_ID;state.index=state.rows.indexOf(row);state.phase='verifying';persist();d.remove();start(true);};
    d.querySelector('[data-skip]').onclick=()=>{if(!editable())return;const row=state.rows.find(x=>x.key===r.key);row.status='skipped';if(state.index===state.rows.indexOf(row)){state.index=-1;state.phase='idle';}persist();render();d.remove();};
    d.querySelector('[data-reset]').onclick=()=>{if(!editable())return;const row=state.rows.find(x=>x.key===r.key);if(row.invalid){message('Исправьте данные в Excel и импортируйте файл заново.');return;}if(['done','review','saving','verifying'].includes(row.status)&&!confirm('Повторно заполнить и сохранить этот курс? Для неопределённого сохранения сначала рекомендуется «Продолжить».'))return;row.status='pending';delete row.expected;delete row.saveAt;row.message='Возвращено вручную';persist();render();d.remove();};(root.getElementById(mainMode==='tutors'?'tutorBody':'courseBody')||panel).append(d);
  }
  function renderLogs(){root.getElementById('logs').innerHTML=state.logs.slice().reverse().map(l=>`<div class="logline ${esc(l.level)}"><time>${new Date(l.time).toLocaleTimeString()}</time><span>${l.row?'№ '+l.row:'Система'}</span><span>${esc(l.message)}</span></div>`).join('')||'<div class="empty">События обработки появятся здесь</div>';}
  async function readFile(file){
    if(!file||!editable())return;
    try{if(typeof XLSX==='undefined')throw fail('Не загрузилась библиотека Excel. Проверьте @require в Tampermonkey.');if(file.size>25*1024*1024)throw fail('Файл больше 25 МБ. Разделите его на части.');book=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:false});importName=file.name;root.getElementById('filename').textContent=file.name;root.getElementById('sheet').innerHTML=book.SheetNames.map((n,i)=>`<option value="${i}">${esc(n)}</option>`).join('');root.getElementById('mapping').classList.remove('hidden');mapping();tab('import');}catch(e){message(e.message);}
  }
  function sheetData(){return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[Number(root.getElementById('sheet').value)]],{header:1,defval:'',raw:false,blankrows:true});}
  function mapping(){const header=sheetData()[0]||[];const aliases={Title:['title'],URL:['courseurl','itempagelink'],Description:['description','info'],Price:['regularprice','price'],Img:['img']};for(const [name,keys] of Object.entries(aliases)){const s=root.getElementById('map'+name);s.innerHTML='<option value="">Выберите колонку…</option>'+header.map((h,i)=>`<option value="${i}">${esc(h||`Колонка ${i+1}`)}</option>`).join('');let idx=-1;for(const key of keys){idx=header.findIndex(h=>normalizeHeader(h)===key);if(idx>=0)break;}s.value=idx<0?'':String(idx);}}
  // Shuffle only new course imports. The persisted queue keeps its order after reload/resume.
  // excelRow remains unchanged, so logs and exports always refer to the original Excel row.
  function shuffleCourseQueue(rows){
    for(let i=rows.length-1;i>0;i--){
      const j=Math.floor(Math.random()*(i+1));
      [rows[i],rows[j]]=[rows[j],rows[i]];
    }
    return rows;
  }
  // === Указание курса: ссылка редактора, ID, post.php?post=ID, публичная ссылка или slug. ===
  function parseCourseRef(value){
    const v=String(value??'').trim();
    if(!v)throw fail('Пустая колонка курса.');
    if(/^\d+$/.test(v))return {id:v,url:`${ORIGIN}/wp-admin/admin.php?page=create-course&course_id=${v}`};
    if(/^https?:\/\//i.test(v)){
      let u;try{u=new URL(v);}catch{throw fail('Некорректная ссылка на курс.');}
      if(u.hostname.replace(/^www\./,'')!==location.hostname.replace(/^www\./,''))throw fail('Ссылка ведёт на другой сайт ('+u.hostname+'). Используйте ссылки только '+location.hostname+'.');
      if(u.pathname==='/wp-admin/admin.php')return courseURL(ORIGIN+u.pathname+u.search);
      const post=u.searchParams.get('post')||u.searchParams.get('p')||u.searchParams.get('course_id');
      if(/^\d+$/.test(post||''))return {id:post,url:`${ORIGIN}/wp-admin/admin.php?page=create-course&course_id=${post}`};
      if(u.pathname.startsWith('/wp-admin/'))throw fail('Ссылка wp-admin без ID курса.');
      const last=decodeURIComponent(u.pathname.split('/').filter(Boolean).pop()||'');
      if(!last)throw fail('Не удалось выделить slug из ссылки.');
      return {lookup:last,page:ORIGIN+u.pathname};
    }
    if(/^[\p{L}\p{N}_%-]+$/u.test(v))return {lookup:v.toLowerCase(),page:''};
    throw fail('Колонка курса: ожидается ссылка, числовой ID или slug.');
  }
  const courseIdCache=new Map();
  async function lookupCourseId(slugValue,pageURL){
    const key=slugValue+'|'+pageURL;if(courseIdCache.has(key))return courseIdCache.get(key);
    let id='';
    try{const found=await Unified.rest('wp/v2/courses?per_page=2&status=any&_fields=id&slug='+encodeURIComponent(slugValue));if(Array.isArray(found)&&found.length===1)id=String(found[0].id);else if(Array.isArray(found)&&found.length>1)throw fail('Найдено несколько курсов со slug '+slugValue+'.');}
    catch(e){if(e.fatal!==undefined&&/несколько/.test(e.message))throw e;}
    if(!id){
      for(const url of [pageURL,`${ORIGIN}/courses/${encodeURIComponent(slugValue)}/`].filter(Boolean)){
        try{
          const r=await fetch(url,{credentials:'same-origin'});if(!r.ok)continue;
          const html=await r.text(),d=new DOMParser().parseFromString(html,'text/html');
          const body=d.body?.className||'',m=body.match(/\bpostid-(\d+)\b/)||(d.querySelector('link[rel="shortlink"]')?.getAttribute('href')||'').match(/[?&]p=(\d+)/);
          if(m&&(/\bsingle-courses\b/.test(body)||/tutor/i.test(body))){id=m[1];break;}
        }catch{}
      }
    }
    if(!id)throw fail('Курс со slug «'+slugValue+'» не найден на '+location.hostname+'. Укажите ссылку редактора или ID.');
    courseIdCache.set(key,id);return id;
  }
  // Читает лист Excel и проверяет строки. resolve=true находит ID курсов по ссылкам/slug.
  async function buildRows(progress=()=>{}){
    const maps=['Title','URL','Description','Price'].map(n=>root.getElementById('map'+n).value);if(maps.some(v=>v==='')||new Set(maps).size!==4)throw fail('Выберите четыре разные колонки.');
    const imgMap=root.getElementById('mapImg').value;if(imgMap!==''&&maps.includes(imgMap))throw fail('Колонка img должна отличаться от остальных.');
    const [ti,ui,di,pi]=maps.map(Number), data=sheetData(), rows=[];
    for(let i=1;i<data.length;i++){
      const line=data[i];if(line.every(v=>!String(v).trim()))continue;
      const r={key:uid(),excelRow:i+1,title:String(line[ti]??'').trim(),sourceURL:String(line[ui]??'').trim(),description:String(line[di]??''),rawPrice:String(line[pi]??''),img:imgMap===''?'':String(line[Number(imgMap)]??'').trim(),status:'pending',message:'',price:null,id:'',url:'',slug:''};
      try{if(r.img&&!/^\d+$/.test(r.img))throw fail('img: только цифры без пробелов и научной записи. Задайте текстовый формат Excel.');const u=parseCourseRef(r.sourceURL);if(u.lookup)r.lookup=u;else{r.id=u.id;r.url=u.url;}r.price=price(r.rawPrice);if(r.title){r.slug=slug(r.title);if(!r.slug)throw fail('Не удалось сформировать slug из Title.');if(r.slug.length>180)throw fail('Slug длиннее 180 символов. Сократите Title.');}if(r.description.trim())cleanHTML(r.description);else r.description='';}
      catch(e){r.status='error';r.invalid=true;r.message=e.message;}rows.push(r);
    }
    if(!rows.length)throw fail('На выбранном листе нет данных.');
    const pending=rows.filter(r=>r.lookup&&!r.invalid);let n=0;
    await Unified.pool(pending,4,async r=>{
      try{r.id=await lookupCourseId(r.lookup.lookup,r.lookup.page);r.url=`${ORIGIN}/wp-admin/admin.php?page=create-course&course_id=${r.id}`;}
      catch(e){r.status='error';r.invalid=true;r.message=e.message;}
      delete r.lookup;progress(`Ищем ID курсов: ${++n} из ${pending.length}`);
    });
    const seen=new Map(),slugs=new Map();
    for(const r of rows){
      if(r.invalid)continue;
      if(seen.has(r.id)){r.status='error';r.invalid=true;r.message=`Повторный курс ID ${r.id}: уже указан в строке ${seen.get(r.id)}.`;continue;}
      seen.set(r.id,r.excelRow);
      if(r.slug){if(slugs.has(r.slug)){r.status='error';r.invalid=true;r.message=`Одинаковый slug со строкой ${slugs.get(r.slug)}. Измените Title.`;}else slugs.set(r.slug,r.excelRow);}
    }
    return rows;
  }
  let importing=false;
  async function withImport(label,fn){
    if(!book){message('Сначала выберите Excel-файл.');return;}
    if(importing||!editable())return;
    importing=true;render();const out=root.getElementById('checkResult');out.textContent=label;
    try{await fn(t=>{out.textContent=t;});}catch(e){out.textContent='';message(e.message||String(e));}
    finally{importing=false;render();}
  }
  // Проверка картинок: img должен однозначно находиться в медиатеке по имени файла.
  async function checkMedia(list,progress,what='img'){
    const keys=[...new Set(list.filter(Boolean))],res=new Map();let n=0;
    await Unified.pool(keys,4,async k=>{
      try{const found=await Unified.findMedia(k);res.set(k,found.length===1?'':found.length?`${what} ${k}: в медиатеке ${found.length} файла с таким именем, выбор будет неоднозначным.`:`${what} ${k}: файл не найден в медиатеке. Загрузите его блоком «Картинки в медиатеку».`);}
      catch(e){res.set(k,`${what} ${k}: не удалось проверить (${e.message}).`);}
      progress(`Проверяем картинки: ${++n} из ${keys.length}`);
    });
    return res;
  }
  function showCheck(target,rows,extra,label){
    const problems=[];
    for(const r of rows){
      if(r.invalid)problems.push(['err',r.excelRow,r.message]);
      else{
        if(r.img&&extra.get(r.img))problems.push(['err',r.excelRow,extra.get(r.img)]);
        for(const w of r.warnings||[])problems.push(['warn',r.excelRow,w]);
      }
    }
    problems.sort((a,b)=>a[1]-b[1]);
    const errs=problems.filter(p=>p[0]==='err').length,warns=problems.length-errs,ok=rows.length-new Set(problems.filter(p=>p[0]==='err').map(p=>p[1])).size;
    target.innerHTML=`<div class="sum ${errs?'bad':''}">${label}: строк ${rows.length}, готовы ${ok}, ошибок ${errs}, предупреждений ${warns}.${errs?' Строки с ошибками будут пропущены при обработке.':' Можно загружать в очередь.'}</div>`+
      (problems.length?`<table><thead><tr><th style="width:60px">Строка</th><th>Проблема</th></tr></thead><tbody>${problems.slice(0,300).map(([k,row,m])=>`<tr class="${k}"><td>${row}</td><td>${k==='warn'?'⚠ ':''}${esc(m)}</td></tr>`).join('')}</tbody></table>${problems.length>300?`<p class="hint">Показаны первые 300 из ${problems.length}.</p>`:''}`:'');
  }
  function courseWarnings(rows){
    for(const r of rows){if(r.invalid)continue;r.warnings=[];
      if(!r.title&&!r.description&&r.price===null&&!r.img)r.warnings.push('Все поля пустые: изменится только Sale Price (будет очищена).');
      if(r.price==='0.00')r.warnings.push('Цена 0.00: курс станет бесплатным.');
    }
    return rows;
  }
  function checkFile(){
    return withImport('Проверяем файл…',async progress=>{
      const rows=courseWarnings(await buildRows(progress));
      const media=root.getElementById('checkImages').checked?await checkMedia(rows.filter(r=>!r.invalid).map(r=>r.img),progress):new Map();
      showCheck(root.getElementById('checkResult'),rows,media,'Проверка '+importName);
    });
  }
  function loadQueue(){
    return withImport('Читаем файл…',async progress=>{
      const rows=await buildRows(progress);
      if(state.rows.length&&!confirm('Заменить текущую очередь новым файлом? Сначала скачайте отчёт, если он нужен.')){root.getElementById('checkResult').textContent='';return;}
      const settings=state.settings,mix=settings.shuffle!==false;if(mix)shuffleCourseQueue(rows);
      state=empty();state.settings=settings;state.filename=importName;state.rows=rows;page=0;persist();
      root.getElementById('checkResult').textContent='';tab('queue');
      log('info',`Импортировано ${rows.length} строк, ${mix?'очередь случайно перемешана':'порядок как в Excel'}. Номера строк Excel сохранены. Ошибок входных данных: ${rows.filter(r=>r.invalid).length}.`);
    });
  }
  // === Шаблоны Excel ===
  const TEMPLATES={
    course:{name:'courses-template.xlsx',rows:[['Title','Course URL','Description','Regular Price','img'],['Пример курса по маркетингу',`${ORIGIN}/wp-admin/admin.php?page=create-course&course_id=123`,'<p>HTML-описание курса.</p><ul><li>Пункт 1</li></ul>','19.99','46020317267655'],['Можно указать просто ID','124','','24,50 €',''],['Или slug курса','primer-kursa','','','']]},
    tutor:{name:'tutors-template.xlsx',rows:[['url_edit','login','name','bio','img'],[`${ORIGIN}/wp-admin/user-edit.php?user_id=45`,'ivan_petrov','Иван Петров','<p>Краткая биография преподавателя.</p>','46020317267655']]},
    enroll:{name:'enrollments-template.xlsx',rows:[['Course Title'],['Digital Marketing Basics'],['Photoshop for Beginners'],['Excel: from Zero to Pro']],
      help:[['Как заполнить шаблон Enrollments'],['1. На первом листе в столбце A — точные названия курсов, как на сайте, по одному в строке.'],['2. Заголовок Course Title в первой строке можно оставить: он пропускается.'],['3. Студентов указывать не нужно: скрипт сам выберет студентов из списка сайта; сколько — задаётся диапазоном «от–до» в панели (по умолчанию 20–60).'],['4. Одинаковые названия по умолчанию пропускаются.'],['5. Этот лист скрипт не читает, его можно удалить.']]}
  };
  function downloadTemplate(kind){
    try{
      if(typeof XLSX==='undefined')throw fail('Не загрузилась библиотека Excel.');
      const t=TEMPLATES[kind],ws=XLSX.utils.aoa_to_sheet(t.rows);
      // Text format keeps long numeric img and IDs from turning into 4.6E+13.
      for(const addr of Object.keys(ws))if(addr[0]!=='!'){ws[addr].t='s';ws[addr].v=String(ws[addr].v);ws[addr].z='@';}
      ws['!cols']=t.rows[0].map((_,i)=>({wch:i===2&&kind==='course'?50:28}));
      const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Лист1');
      if(t.help){const h=XLSX.utils.aoa_to_sheet(t.help);h['!cols']=[{wch:100}];XLSX.utils.book_append_sheet(wb,h,'Инструкция');}
      const out=XLSX.write(wb,{bookType:'xlsx',type:'array'});
      const url=URL.createObjectURL(new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})),a=document.createElement('a');a.href=url;a.download=EXPORT_PREFIX+t.name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
    }catch(e){(kind==='tutor'?tMessage:kind==='enroll'?Unified.error:message)(e.message||String(e));}
  }
  Unified.downloadTemplate=downloadTemplate;
  // === Загрузка картинок в медиатеку WordPress ===
  function uploaderHTML(p){return `<div class="box"><b>Картинки в медиатеку</b><small>Выберите файлы или целую папку. Файл, имя которого уже есть в медиатеке, пропускается, поэтому повторная загрузка безопасна. Затем укажите имя файла без расширения в колонке img.</small><div class="tools"><label class="btn" for="${p}-up-files">Выбрать файлы</label><input id="${p}-up-files" type="file" multiple accept="image/*" hidden><label class="btn" for="${p}-up-dir">Выбрать папку</label><input id="${p}-up-dir" type="file" webkitdirectory multiple hidden></div><div id="${p}-up-status" class="check"></div></div>`;}
  let uploading=false;
  function bindUploader(p){
    const statusEl=()=>root.getElementById(p+'-up-status');
    const handle=async input=>{
      const files=[...input.files].filter(f=>/^image\//.test(f.type)||/\.(jpe?g|png|webp|gif|avif)$/i.test(f.name));input.value='';
      if(!files.length){statusEl().textContent='Картинки не выбраны (поддерживаются jpg, png, webp, gif, avif).';return;}
      if(uploading){statusEl().textContent='Загрузка уже идёт.';return;}
      if(busy||tBusy){statusEl().textContent='Сначала остановите очередь.';return;}
      uploading=true;const res={up:0,skip:0,err:[]};let n=0;
      try{
        await Unified.pool(files,3,async f=>{
          const stem=Unified.mediaStem(f.name);
          try{
            if(f.size>64*1024*1024)throw new Error('файл больше 64 МБ');
            if((await Unified.findMedia(stem)).length)res.skip++;
            else{await Unified.uploadMedia(f);res.up++;}
          }catch(e){res.err.push(f.name+': '+(e.message||e));}
          statusEl().textContent=`Обработано ${++n} из ${files.length}…`;
        });
        statusEl().innerHTML=`<div class="sum ${res.err.length?'bad':''}">Загружено: ${res.up}, уже были в медиатеке: ${res.skip}, ошибок: ${res.err.length}.</div>${res.err.length?'<table><tbody>'+res.err.slice(0,100).map(e=>`<tr class="err"><td>${esc(e)}</td></tr>`).join('')+'</tbody></table>':''}`;
      }finally{uploading=false;}
    };
    root.getElementById(p+'-up-files').addEventListener('change',e=>handle(e.target));
    root.getElementById(p+'-up-dir').addEventListener('change',e=>handle(e.target));
  }
  // === Удаление картинок из медиатеки по столбцу img (отдельно от очереди курсов) ===
  let mdBook=null,mdName='',mdItems=[],mdLog=[],mdWorking=false;
  function bindMediaDelete(){
    const el=id=>root.getElementById(id),out=()=>el('md-result');
    const sheetRows=()=>XLSX.utils.sheet_to_json(mdBook.Sheets[mdBook.SheetNames[Number(el('md-sheet').value)]],{header:1,defval:'',raw:false,blankrows:true});
    const columns=()=>{const header=sheetRows()[0]||[];el('md-col').innerHTML='<option value="">Выберите колонку…</option>'+header.map((h,i)=>`<option value="${i}">${esc(h||`Колонка ${i+1}`)}</option>`).join('');const i=header.findIndex(h=>normalizeHeader(h)==='img');el('md-col').value=i<0?'':String(i);};
    const readBook=async file=>{
      if(!file)return;
      try{if(typeof XLSX==='undefined')throw fail('Не загрузилась библиотека Excel. Проверьте @require в Tampermonkey.');if(file.size>25*1024*1024)throw fail('Файл больше 25 МБ.');mdBook=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:false});mdName=file.name;el('md-filename').textContent=file.name;el('md-sheet').innerHTML=mdBook.SheetNames.map((n,i)=>`<option value="${i}">${esc(n)}</option>`).join('');el('md-mapping').classList.remove('hidden');columns();}catch(e){message(e.message||String(e));}
    };
    const values=()=>{
      const raw=[];
      if(mdBook&&el('md-col').value!==''){const c=Number(el('md-col').value);sheetRows().slice(1).forEach((line,i)=>raw.push({v:String(line[c]??'').trim(),src:'строка '+(i+2)}));}
      el('md-list').value.split(/\r?\n/).forEach((v,i)=>raw.push({v:v.trim(),src:'вставка '+(i+1)}));
      const seen=new Map();
      for(const {v,src} of raw){if(!v)continue;const bad=/^\d+(?:[.,]\d+)?e\+?\d+$/i.test(v);const key=bad?v:Unified.mediaStem(v);if(!key)continue;if(!seen.has(key))seen.set(key,{key,src,bad});}
      return [...seen.values()];
    };
    const blocked=()=>{if(busy||tBusy||uploading||mdWorking){message(mdWorking?'Операция с медиатекой уже идёт.':'Сначала остановите очередь и дождитесь окончания загрузки картинок.');return true;}return false;};
    const update=()=>{const n=mdItems.reduce((a,x)=>a+x.media.filter(m=>m.checked&&!m.deleted).length,0);el('md-delete').textContent='Удалить выбранные ('+n+')';el('md-delete').disabled=mdWorking||!n;el('md-find').disabled=mdWorking;el('md-report').disabled=mdWorking||!mdLog.length;};
    const draw=()=>{
      const found=mdItems.filter(x=>x.media.length).length,miss=mdItems.filter(x=>!x.media.length&&!x.error).length,err=mdItems.filter(x=>x.error).length;
      const rows=mdItems.map((x,i)=>{
        if(x.error)return `<tr class="err"><td class="mono">${esc(x.key)}</td><td colspan="2">${esc(x.error)}</td></tr>`;
        if(!x.media.length)return `<tr class="warn"><td class="mono">${esc(x.key)}</td><td colspan="2">Не найдено в медиатеке</td></tr>`;
        return x.media.map((m,j)=>`<tr><td class="mono">${j?'':esc(x.key)+(x.media.length>1?`<br><small>${x.media.length} файла</small>`:'')}</td><td><label style="display:flex;gap:8px;align-items:center"><input type="checkbox" data-md="${i}:${j}" ${m.checked?'checked':''} ${m.deleted||mdWorking?'disabled':''}><img src="${esc(m.thumb)}" alt="" style="width:48px;height:48px;object-fit:cover;border-radius:6px;background:#eef2f7"><span style="overflow-wrap:anywhere">ID ${esc(m.id)} · <a href="${esc(m.url)}" target="_blank" rel="noopener">${esc(m.file)}</a>${m.post?`<small>прикреплена к записи #${esc(m.post)}</small>`:''}</span></label></td><td style="width:120px">${m.deleted?'<span class="badge done">Удалено</span>':m.error?`<span class="badge error">${esc(m.error)}</span>`:''}</td></tr>`).join('');
      }).join('');
      out().innerHTML=`<div class="sum ${err?'bad':''}">Значений img: ${mdItems.length} · найдено: ${found} · не найдено: ${miss}${err?' · ошибок: '+err:''}</div><table><thead><tr><th style="width:130px">img</th><th>Файл в медиатеке</th><th style="width:120px">Результат</th></tr></thead><tbody>${rows}</tbody></table>`;
      out().querySelectorAll('[data-md]').forEach(c=>c.addEventListener('change',()=>{const [i,j]=c.dataset.md.split(':').map(Number);mdItems[i].media[j].checked=c.checked;update();}));
      update();
    };
    const find=async()=>{
      if(blocked())return;
      const list=values();if(!list.length){message('Нет значений img: выберите Excel-файл и столбец или вставьте значения.');return;}
      mdWorking=true;mdLog=[];mdItems=list.map(x=>({key:x.key,src:x.src,media:[],error:x.bad?'Научная запись числа: задайте текстовый формат ячеек Excel.':''}));update();let n=0;
      try{
        await Unified.pool(mdItems.filter(x=>!x.error),4,async x=>{
          try{
            const items=await Unified.rest('wp/v2/media?per_page=100&search='+encodeURIComponent(x.key)+'&_fields=id,source_url,title,post,media_details');
            x.media=(items||[]).filter(m=>Unified.mediaStem(m.source_url)===x.key||String(m.title?.rendered||'').trim().toLowerCase()===x.key).map(m=>({id:m.id,url:m.source_url,file:decodeURIComponent(String(m.source_url||'').split('/').pop()||''),thumb:m.media_details?.sizes?.thumbnail?.source_url||m.source_url,post:m.post||0,checked:true,deleted:false,error:''}));
          }catch(e){x.error='Не удалось проверить: '+(e.message||e);}
          out().textContent=`Ищем в медиатеке: ${++n} из ${mdItems.length}…`;
        });
      }finally{mdWorking=false;draw();}
    };
    const remove=async()=>{
      if(blocked())return;
      const targets=mdItems.flatMap(x=>x.media.filter(m=>m.checked&&!m.deleted).map(m=>({x,m})));
      if(!targets.length)return;
      const attached=targets.filter(t=>t.m.post).length;
      if(!confirm(`Удалить навсегда ${targets.length} файл(ов) из медиатеки ${location.hostname}?${attached?`\n${attached} из них прикреплены к записям.`:''}\nВосстановить их будет нельзя.`))return;
      mdWorking=true;draw();let n=0;
      try{
        await Unified.pool(targets,3,async({x,m})=>{
          try{await Unified.rest('wp/v2/media/'+m.id+'?force=true',{method:'DELETE'});m.deleted=true;m.error='';mdLog.push([x.key,m.id,m.file,m.url,'Удалено','']);}
          catch(e){m.error=e.message||String(e);mdLog.push([x.key,m.id,m.file,m.url,'Ошибка',m.error]);}
          out().querySelector('.sum').textContent=`Удаляем: ${++n} из ${targets.length}…`;
        });
      }finally{
        mdWorking=false;draw();
        const ok=targets.filter(t=>t.m.deleted).length;
        out().querySelector('.sum').textContent=`Удалено: ${ok} из ${targets.length}${ok<targets.length?' · ошибок: '+(targets.length-ok):''}. Скачайте отчёт, если он нужен.`;
        out().querySelector('.sum').classList.toggle('bad',ok<targets.length);
      }
    };
    el('md-file').addEventListener('change',e=>{readBook(e.target.files[0]);e.target.value='';});
    el('md-sheet').addEventListener('change',columns);
    const drop=el('md-drop');drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});drop.addEventListener('dragleave',()=>drop.classList.remove('over'));drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('over');readBook(e.dataTransfer.files[0]);});
    el('md-find').addEventListener('click',find);el('md-delete').addEventListener('click',remove);
    el('md-report').addEventListener('click',()=>download(csv([['img','Media ID','File','URL','Result','Error'],...mdLog]),EXPORT_PREFIX+'media-delete-report.csv','text/csv;charset=utf-8'));
    update();
  }
  function download(text,name,type){const url=URL.createObjectURL(new Blob([text],{type})),a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);}
  function csv(rows){return '\uFEFF'+rows.map(r=>r.map(v=>{let s=String(v??'');if(/^[\s]*[=+@-]/.test(s))s="'"+s;return '"'+s.replace(/"/g,'""')+'"';}).join(';')).join('\r\n');}
  function report(){download(csv([['Excel Row','Course ID','Title','Course URL','Description','Regular Price','Status','Message','Actual URL','Checked At','Original Title','Original Slug','Original Regular Price','Original Sale Price','Original Description','Saved Sale Price','img','Saved Image','Original Image','Excel Price (source)'],...state.rows.map(r=>[r.excelRow,r.id,r.title,r.sourceURL,r.description,r.price??'',LABEL[r.status],r.message,r.actualURL,r.checked,r.before?.title,r.before?.slug,r.before?.price,r.before?.sale,r.before?.html,r.actualSale,r.img,r.actualImage,r.before?.image,r.rawPrice])]),EXPORT_PREFIX+'course-manager-report.csv','text/csv;charset=utf-8');}
  function downloadLog(){download(csv([['Time','Level','Excel Row','Course ID','Stage','Message'],...state.logs.map(l=>[l.time,l.level,l.row,l.course,l.stage,l.message])]),EXPORT_PREFIX+'course-manager-log.csv','text/csv;charset=utf-8');}
  function captureErrors(){
    const seen=new Map();
    const record=s=>{if(!busy||!owned())return;const last=seen.get(s)||0;if(Date.now()-last<60000)return;seen.set(s,Date.now());log('warn',/Video loading failed/i.test(s)?`Предупреждение видеоплеера (не останавливает очередь): ${s}`:`Ошибка страницы: ${s}`,state.rows[state.index]);};
    window.addEventListener('error',e=>{if(e.message)record(e.message);else if(e.target?.src&&/codesample|tinymce/i.test(e.target.src))record('Не загружен '+e.target.src);},true);
    window.addEventListener('unhandledrejection',e=>record(String(e.reason?.message||e.reason||'Unhandled promise rejection')));
    let last='';const observer=new MutationObserver(()=>{if(!busy)return;const items=[...document.querySelectorAll('[role="alert"],.mce-notification,.tox-notification,.tutor-alert,.notice-error')].filter(visible);const text=items.map(e=>e.textContent.trim()).filter(Boolean).join(' | ');if(text&&text!==last){last=text;record(text);}});Unified.observeCourses=()=>observer.observe(document.body,{subtree:true,childList:true});Unified.disconnectCourses=()=>observer.disconnect();
  }
  // === Independent Tutor Instructor workflow; uses the same browser-tab lease as Courses. ===
  const TUTOR_KEY = 'yc.course.manager.tutors.v1'+SITE_SUFFIX;
  const TUTOR_TICKET = TUTOR_KEY + '.ticket';
  const MODE_KEY = 'yc.course.manager.selected-mode'+SITE_SUFFIX;
  const tEmpty = () => ({version:1,rows:[],logs:[],running:false,index:-1,owner:null,run:'',phase:'idle',paused:false,single:false,filename:'',settings:{delay:3,stopOnError:false},updated:''});
  let tState = GM_getValue(TUTOR_KEY,null) || tEmpty();
  let tBook=null, tImportName='', tTab='import', tPage=0, tFilter='all', tSearch='';
  let tBusy=false, tHalted=false, tLeaving=false, tSingle=false;
  let mainMode = GM_getValue(MODE_KEY, 'courses');

  function tURL(value){
    let u;
    try{u=new URL(String(value).trim());}catch{throw fail('Некорректный url_edit.');}
    const id=u.searchParams.get('user_id');
    if(u.origin!==ORIGIN || u.pathname!=='/wp-admin/user-edit.php' || !/^[1-9]\d*$/.test(id||''))
      throw fail('url_edit должен вести на текущий сайт '+location.hostname+'/wp-admin/user-edit.php?user_id=123; ссылки с другого сайта запрещены.');
    return {id,url:`${ORIGIN}/wp-admin/user-edit.php?user_id=${id}`};
  }
  function tCurrentID(){try{return tURL(location.href).id;}catch{return '';}}
  function tSplitName(s){
    const parts=String(s??'').trim().replace(/\s+/g,' ').split(' ').filter(Boolean);
    if(parts.length<2)throw fail('В name требуется имя и фамилия, разделённые пробелом.');
    return {first:parts[0],last:parts.slice(1).join(' '),display:parts.join(' ')};
  }
  function tBioHTML(s){
    const v=String(s??'').trim();if(!v)return '';
    if(/<\/?[a-z][\w-]*(?:\s[^>]*)?>/i.test(v))return cleanHTML(v);
    return v.split(/\n\s*\n/).map(part=>`<p>${esc(part).replace(/\n/g,'<br>')}</p>`).join('');
  }
  function tBioSig(s){
    const d=new DOMParser().parseFromString(String(s??''),'text/html');
    return (d.body.textContent||'').replace(/\u00a0/g,' ').replace(/\s+/g,' ').trim();
  }
  // WordPress may change <p>/<br> and typographic punctuation while saving,
  // even when the instructor's visible Bio is unchanged. Preserve word content;
  // do not treat arbitrary substrings or similar-length text as equal.
  function tBioSemanticText(html, typography=false){
    const doc=new DOMParser().parseFromString(String(html??''),'text/html');
    const blocks=new Set(['P','DIV','LI','UL','OL','H1','H2','H3','H4','H5','H6',
      'BLOCKQUOTE','SECTION','ARTICLE','PRE','TABLE','TR','TD','TH']);
    let out='';
    function walk(node){
      if(node.nodeType===3){out+=node.nodeValue||'';return;}
      if(node.nodeType!==1)return;
      const tag=node.tagName.toUpperCase();
      if(tag==='BR'){out+=' ';return;}
      if(blocks.has(tag))out+=' ';
      for(const child of node.childNodes)walk(child);
      if(blocks.has(tag))out+=' ';
    }
    for(const child of doc.body.childNodes)walk(child);
    let text=out.normalize('NFC')
      .replace(/[\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000]/g,' ')
      .replace(/[\u00ad\u200b\u2060\ufeff]/g,'')
      .replace(/\s+/g,' ').trim();
    if(typography)text=text.replace(/[\u2018\u2019\u02bc]/g,"'")
      .replace(/[\u201c\u201d]/g,'"')
      .replace(/[\u2010-\u2015]/g,'-')
      .replace(/\u2026/g,'...');
    return text;
  }
  function tBioCompare(actual,expected){
    if(tBioSig(actual)===tBioSig(expected))return 'exact';
    if(tBioSemanticText(actual)===tBioSemanticText(expected))return 'format';
    if(tBioSemanticText(actual,true)===tBioSemanticText(expected,true))return 'typography';
    return '';
  }
  function tDiff(actual, expected){
    const out=[];
    if(actual.login!==expected.login)out.push('Login');
    if(actual.first!==expected.first)out.push('First Name');
    if(actual.last!==expected.last)out.push('Last Name');
    if(actual.display!==expected.display)out.push('Display name');
    if(expected.bio!==undefined && !tBioCompare(actual.bio,expected.bio))out.push('Profile Bio');
    if(expected.img!==undefined && String(actual.img)!==String(expected.img))out.push('Profile Photo ID');
    return out;
  }
  function tPersist(){tState.updated=new Date().toISOString();GM_setValue(TUTOR_KEY,tState);}
  function tLog(level,msg,row=null){
    tState.logs.push({time:new Date().toISOString(),level,row:row?.excelRow||'',login:row?.login||'',stage:tState.phase,message:String(msg).slice(0,1600)});
    if(tState.logs.length>1500)tState.logs.splice(0,tState.logs.length-1500);
    tPersist();tRender();
  }
  function tGuard(allowStop=false){Unified.check('courses');authCheck();if(!owned())throw fail('Очередь управляется другой вкладкой.',true);if(tHalted&&!allowStop)throw STOP;}
  async function tWaitFor(fn,label,timeout=25000,allowStop=false){
    const begin=Date.now();
    while(Date.now()-begin<timeout){tGuard(allowStop);const x=fn();if(x)return x;await sleep(250);}
    throw fail('Истекло ожидание: '+label);
  }
  function tStage(r,s,message){tGuard(s==='saving'||s==='verifying');r.status=s;tState.phase=s;r.message=message;tLog('info',message,r);}
  function tFieldNode(id){
    const items=[...document.querySelectorAll('#'+id)];
    if(items.length!==1)throw fail(`Не найдено однозначное поле #${id}.`);
    return items[0];
  }
  async function tSetField(id,value){
    tGuard();const el=tFieldNode(id);if(!visible(el))throw fail('Поле скрыто: #'+id);
    el.focus();nativeValue(el,value);await sleep(180);tGuard();
    if(tFieldNode(id).value!==String(value))throw fail('Поле отклонило новое значение: #'+id);
  }
  async function tSelectDisplay(name){
    tGuard();const sel=tFieldNode('display_name');
    if(sel.tagName!=='SELECT')throw fail('Display name не является списком.');
    // WordPress generates options from the old first/last name on initial render.
    let option=[...sel.options].find(o=>o.value===name);
    if(!option){option=document.createElement('option');option.value=name;option.textContent=name;sel.append(option);}
    sel.value=name;
    sel.dispatchEvent(new unsafeWindow.Event('input',{bubbles:true}));
    sel.dispatchEvent(new unsafeWindow.Event('change',{bubbles:true}));
    await sleep(250);tGuard();
    if(tFieldNode('display_name').value!==name)throw fail('Display name сброшен скриптом сайта. Update не выполнен.');
  }
  function tBioIframeBody(){
    // TinyMCE renders its editable document inside a same-origin iframe.
    // This is the actual <body id="tinymce" contenteditable="true"> supplied
    // by Tutor LMS, not the WordPress admin document body.
    const iframe=document.getElementById('_tutor_profile_bio_ifr');
    try{
      const body=iframe?.contentDocument?.body;
      return body?.id==='tinymce'&&body.isContentEditable ? body : null;
    }catch{return null;}
  }
  function tActiveBioEditor(){
    const editor=tiny('_tutor_profile_bio');
    return editor?.initialized&&!editor.isHidden() ? editor : null;
  }
  function tReadBio(){
    const area=tFieldNode('_tutor_profile_bio');
    if(visible(area))return area.value;
    const editor=tActiveBioEditor();
    if(editor)return editor.getContent();
    // Some Tutor LMS pages render the iframe before tinymce.get() is exposed.
    return tBioIframeBody()?.innerHTML ?? area.value;
  }
  function tPersistedBioSources(){
    const sources=[];
    const area=tFieldNode('_tutor_profile_bio');
    sources.push({name:'textarea',html:area.value});
    const editor=tActiveBioEditor();
    if(editor){
      try{sources.push({name:'TinyMCE',html:editor.getContent()});}catch{}
    }
    const body=tBioIframeBody();
    if(body)sources.push({name:'iframe',html:body.innerHTML});
    return sources;
  }
  function tPersistedBioCheck(expected){
    const sources=tPersistedBioSources();
    for(const source of sources){
      const method=tBioCompare(source.html,expected);
      if(method)return {ok:true,source:source.name,method,html:source.html};
    }
    const target=tBioSemanticText(expected);
    const info=sources.map(source=>{
      const actual=tBioSemanticText(source.html);
      let at=0;while(at<Math.min(actual.length,target.length)&&actual[at]===target[at])at++;
      const position=actual===target?0:at+1;
      return `${source.name}=${actual.length}/${target.length}, позиция=${position}`;
    }).join('; ');
    return {ok:false,info};
  }
  async function tVerifyPersistedBio(expected){
    let last;
    // Tutor LMS initializes TinyMCE asynchronously; a single early snapshot
    // may reflect a stale visual editor, while the saved textarea is correct.
    for(let i=0;i<20;i++){
      tGuard(true);
      last=tPersistedBioCheck(expected);
      if(last.ok)return last;
      if(i<19)await sleep(250);
    }
    return last;
  }
  function tBioDebug(expected){
    const area=tFieldNode('_tutor_profile_bio');
    const editor=tActiveBioEditor();
    const body=tBioIframeBody();
    const visual=editor?.getContent() ?? (!visible(area)?body?.innerHTML:undefined);
    const actualPost=tBioSig(area.value),actualVisual=visual===undefined?null:tBioSig(visual);
    const diffAt=(actual)=>{
      if(actual===null)return null;
      let n=0;while(n<Math.min(actual.length,expected.length)&&actual[n]===expected[n])n++;
      return n===actual.length&&n===expected.length?0:n+1;
    };
    const form=area.form;
    const formBio=form?new unsafeWindow.FormData(form).get('_tutor_profile_bio'):null;
    return {
      postOK:actualPost===expected,
      visualOK:actualVisual===null||actualVisual===expected,
      formOK:formBio!==null&&tBioSig(formBio)===expected,
      editorActive:!!editor,
      iframePresent:!!body,
      textareaVisible:visible(area),
      expectedLength:expected.length,
      postLength:actualPost.length,
      visualLength:actualVisual?.length??null,
      postFirstDifference:diffAt(actualPost),
      visualFirstDifference:diffAt(actualVisual)
    };
  }
  function tBioFailureDetails(check){
    return `POST=${check.postOK}(${check.postLength}/${check.expectedLength}, позиция ${check.postFirstDifference}), `+
      `Visual=${check.visualOK}(${check.visualLength??'—'}/${check.expectedLength}, позиция ${check.visualFirstDifference??'—'}), `+
      `FormData=${check.formOK}, Text=${check.textareaVisible}`;
  }
  function tSetBioTextarea(html){
    // Set the value native WordPress will POST. Do not dispatch synthetic
    // change/blur events: Tutor may use them to restore the previous content.
    const area=tFieldNode('_tutor_profile_bio');
    const setter=Object.getOwnPropertyDescriptor(unsafeWindow.HTMLTextAreaElement.prototype,'value')?.set;
    if(setter)setter.call(area,String(html));else area.value=String(html);
  }
  async function tSwitchBioToText(){
    const id='_tutor_profile_bio';
    const area=tFieldNode(id);
    if(visible(area)&&!tActiveBioEditor())return;
    const wrap=document.getElementById('wp-'+id+'-wrap');
    const buttons=[...(wrap?.querySelectorAll('button.switch-html')||[])].filter(visible);
    if(buttons.length>1)throw fail('Найдено несколько кнопок Text для Profile Bio.');
    tGuard();
    if(buttons.length===1)buttons[0].click();
    else if(typeof unsafeWindow.switchEditors?.go==='function')unsafeWindow.switchEditors.go(id,'html');
    else throw fail('Не удалось найти штатную вкладку Text редактора Profile Bio.');
    await tWaitFor(()=>visible(tFieldNode(id))&&!tActiveBioEditor(),
      'переключение Profile Bio в режим Text',12000);
  }
  async function tWriteBio(html,row){
    const expected=tBioSig(html);
    await tWaitFor(()=>visible(tFieldNode('_tutor_profile_bio'))||tActiveBioEditor()||tBioIframeBody(),
      'редактор Profile Bio',25000);
    // Editing the iframe directly and calling TinyMCE.setContent caused both
    // the editor and the submitted textarea to revert on this Tutor LMS page.
    // Switch to WordPress Text mode, update the actual form control and KEEP
    // Text mode until the form is submitted; never call editor.save() here.
    await tSwitchBioToText();
    tLog('info','Profile Bio: WordPress переключён в Text. Заменяем старый текст в POST textarea.',row);
    const area=tFieldNode('_tutor_profile_bio');
    area.focus();
    tSetBioTextarea(html);
    let last=tBioDebug(expected);
    for(let i=0;i<7;i++){
      await sleep(250);tGuard();
      last=tBioDebug(expected);
      if(!last.textareaVisible||last.editorActive||!last.postOK||!last.formOK)break;
    }
    if(last.textareaVisible&&!last.editorActive&&last.postOK&&last.formOK){
      tLog('info',`Profile Bio установлен: Text=true, POST=true, FormData=true, символов=${expected.length}.`,row);
      return;
    }
    // Diagnostics contain only lengths and mismatch positions, NEVER Bio content.
    throw fail(`Profile Bio не удерживается в режиме Text: ${tBioFailureDetails(last)}. Update не выполнен.`);
  }
  function tPhotoBlock(){
    const inputs=[...document.querySelectorAll('.tutor-video-poster-wrap input[name="_tutor_profile_photo"]')];
    if(inputs.length!==1)throw fail('Не найдено единственное поле ID фото преподавателя (_tutor_profile_photo).');
    return inputs[0].closest('.tutor-video-poster-wrap');
  }
  function tPhotoID(){
    const block=tPhotoBlock();
    return block.querySelector('input[name="_tutor_profile_photo"]').value.trim();
  }
  function tSnapshot(){
    return {
      login:tFieldNode('user_login').value.trim(),
      first:tFieldNode('first_name').value.trim(),
      last:tFieldNode('last_name').value.trim(),
      display:tFieldNode('display_name').value,
      bio:tReadBio(),img:tPhotoID()
    };
  }
  async function tReady(allowStop=false){
    await tWaitFor(()=>{
      return document.querySelector('#user_login[disabled]')&&document.querySelector('#first_name')&&
        document.querySelector('#last_name')&&document.querySelector('#display_name')&&
        document.querySelector('#_tutor_profile_bio')&&
        document.querySelector('.tutor-video-poster-wrap input[name="_tutor_profile_photo"]')&&
        document.querySelector('input#submit[value="Update User"]');
    },'поля редактирования преподавателя',35000,allowStop);
    await sleep(350);tGuard(allowStop);
  }
  function tModal(){return [...document.querySelectorAll('.media-modal')].filter(visible).at(-1)||null;}
  function tMediaButton(modal){
    // Tutor LMS calls the confirm button "Upload media", not "Select".
    // Never click the button until the exact image is selected.
    const primary=[...modal.querySelectorAll('.media-toolbar-primary button.media-button-select')].filter(visible);
    if(primary.length>1)throw fail('Найдено несколько кнопок Upload media в одном окне.');
    if(primary.length===1)return primary[0].disabled?null:primary[0];
    const fallback=[...modal.querySelectorAll('button.media-button-select')].filter(visible);
    if(fallback.length>1)throw fail('Несколько кнопок подтверждения фото.');
    return fallback.length===1&&!fallback[0].disabled?fallback[0]:null;
  }
  function tPhotoFileStem(urlOrFilename){
    let text=String(urlOrFilename??'').trim();
    if(!text)return '';
    try{text=decodeURIComponent(new URL(text,ORIGIN).pathname.split('/').pop()||'');}
    catch{text=text.split(/[\\/]/).pop().split('?')[0];}
    // Media Library displays generated thumbnails such as 46020317267655-150x150.webp.
    // These are NOT WordPress attachment IDs; the number is a file-name stem.
    return text.replace(/\.(?:webp|avif|jpe?g|png|gif|bmp|tiff?)$/i,'')
      .replace(/-\d+x\d+$/,'').trim();
  }
  function tPhotoItemMatches(item,searchName){
    const wanted=tPhotoFileStem(searchName);
    if(!wanted)return false;
    const img=item.querySelector('.attachment-preview img, .thumbnail img');
    for(const src of [img?.getAttribute('src'),img?.getAttribute('data-src'),
      item.getAttribute('data-filename'),item.getAttribute('aria-label')]){
      if(src&&tPhotoFileStem(src)===wanted)return true;
    }
    return false;
  }
  async function tFindPhotoInLibrary(modal,searchName){
    let stable='',since=0;
    return tWaitFor(()=>{
      const input=modal.querySelector('#media-search-input');
      if(!input||input.value!==searchName){stable='';since=0;return null;}
      const spinners=[...modal.querySelectorAll('.spinner.is-active,.media-progress-bar')].filter(visible);
      if(spinners.length){stable='';since=0;return null;}
      const items=[...modal.querySelectorAll('.attachments .attachment')].filter(visible);
      const matches=items.filter(x=>tPhotoItemMatches(x,searchName));
      if(matches.length>1)throw fail('По имени файла '+searchName+' найдено несколько изображений. Выбор отменён.');
      if(matches.length!==1){stable='';since=0;return null;}
      // Allow Media Library's asynchronous search and thumbnail rendering to settle.
      const found=matches[0];
      const signature=(found.getAttribute('data-id')||'')+'|'+(found.querySelector('img')?.getAttribute('src')||'');
      if(signature!==stable||!since){stable=signature;since=Date.now();return null;}
      return Date.now()-since>=1000?found:null;
    },'изображение по имени файла '+searchName+' (проверьте наличие в Media Library)',30000);
  }
  async function tWritePhoto(imgName,row){
    tGuard();const block=tPhotoBlock();
    const key=String(imgName).trim();
    const upload=[...block.querySelectorAll('button.tutor_video_poster_upload_btn')].filter(visible);
    if(upload.length!==1)throw fail('Найдена неоднозначная кнопка Upload для Profile Photo.');
    if(tModal())throw fail('Открыто другое окно медиатеки. Закройте его перед запуском.');
    tLog('info','Открываем Media Library. Ищем имя изображения '+key+' (не attachment ID).',row);
    upload[0].click();
    const modal=await tWaitFor(()=>tModal(),'окно Media Library',16000);
    let searchInput=one('#media-search-input',modal,false);
    if(!searchInput){
      const browse=modal.querySelector('#menu-item-browse')||[...modal.querySelectorAll('.media-menu-item')].find(x=>/Media Library|Медиафайлы/i.test(x.textContent));
      if(!browse)throw fail('Не найдена вкладка Media Library.');
      browse.click();
      searchInput=await tWaitFor(()=>one('#media-search-input',modal,false),'поиск Media Library',12000);
    }
    searchInput.focus();nativeValue(searchInput,key);
    searchInput.dispatchEvent(new unsafeWindow.KeyboardEvent('keyup',{bubbles:true,key:'Enter'}));
    const item=await tFindPhotoInLibrary(modal,key);
    const attachmentID=String(item.getAttribute('data-id')||'').trim();
    if(!/^[1-9]\d*$/.test(attachmentID))
      throw fail('Изображение '+key+' найдено, но его настоящий WordPress attachment ID отсутствует. Update не выполнен.');
    const preview=item.querySelector('.attachment-preview.js--select-attachment')||item.querySelector('.attachment-preview');
    if(!preview)throw fail('Найдена картинка, но нет элемента .attachment-preview для выбора.');
    tGuard();
    if(item.getAttribute('aria-checked')!=='true')preview.click();
    await tWaitFor(()=>item.getAttribute('aria-checked')==='true','выбор картинки '+key,10000);
    const selected=[...modal.querySelectorAll('.attachments .attachment[aria-checked="true"]')].filter(visible);
    if(selected.length!==1||selected[0]!==item)
      throw fail('В медиатеке выделено не одно нужное изображение. Update не выполнен.');
    tLog('info','Изображение '+key+' выбрано кликом по превью; WordPress attachment ID = '+attachmentID,row);
    const button=await tWaitFor(()=>tMediaButton(modal),'активная кнопка Upload media',12000);
    tGuard();button.click();
    await tWaitFor(()=>!visible(modal),'закрытие Media Library после Upload media',12000);
    await tWaitFor(()=>tPhotoID()===attachmentID,
      'сохранение реального attachment ID '+attachmentID+' в _tutor_profile_photo',12000);
    tLog('info','Фото '+key+' установлено; поле _tutor_profile_photo = '+attachmentID+'.',row);
    return attachmentID;
  }
  function tTicket(kind,url){sessionStorage.setItem(TUTOR_TICKET,JSON.stringify({tab:tabId,at:Date.now(),run:tState.run,kind,url}));}
  function tNavigate(url){
    tGuard(true);tPersist();tTicket('nav',url);tLeaving=true;
    let unloaded=false;window.addEventListener('pagehide',()=>{unloaded=true;},{once:true});
    setTimeout(()=>{
      if(unloaded||!tLeaving||!owned())return;
      tLeaving=false;tBusy=false;tHalted=true;tState.running=false;sessionStorage.removeItem(TUTOR_TICKET);
      tLog('error','Не завершился переход. Проверьте диалог браузера и нажмите «Продолжить».',tState.rows[tState.index]);
      release();tRender();
    },20000);
    if(new URL(url).href===location.href)location.reload();else location.assign(url);
  }
  function tStop(pause=false){
    tState.paused=pause;
    const current=tState.rows[tState.index];
    if(current&&['saving','verifying'].includes(current.status))tState.stopAfterVerify=true;
    tHalted=true;tState.running=false;
    if(!tBusy)release();
    tPersist();tLog('info',pause?'Пауза запрошена.':'Остановка запрошена.');
  }
  async function tDelay(){
    const until=Date.now()+tState.settings.delay*1000;
    while(Date.now()<until){tGuard();await sleep(Math.min(250,until-Date.now()));}
  }
  async function tSubmit(row){
    tGuard();
    const button=tFieldNode('submit');
    if(button.tagName!=='INPUT'||button.type!=='submit'||button.value!=='Update User'||button.disabled)
      throw fail('Кнопка Update User отсутствует или недоступна.');
    const form=button.form;
    if(!form||!form.contains(tFieldNode('user_login')))throw fail('Update User относится к другой форме.');
    // Validate the bytes that would be submitted by the real WordPress form.
    // In Text mode editor.save() would overwrite the textarea with stale
    // iframe content. DO NOT call it when the editor is hidden.
    if(row.expected?.bio!==undefined){
      const expected=tBioSig(row.expected.bio);
      const area=tFieldNode('_tutor_profile_bio');
      if(area.form!==form)throw fail('Profile Bio не принадлежит форме Update User. Сохранение отменено.');
      if(!visible(area)||tActiveBioEditor())
        throw fail('Profile Bio переключён из Text обратно в Visual перед Update. Сохранение отменено.');
      const check=tBioDebug(expected);
      if(!check.postOK||!check.formOK)
        throw fail(`Перед Update User Profile Bio различается: ${tBioFailureDetails(check)}. Сохранение отменено.`);
    }
    tStage(row,'saving','Отправляем Update User; затем проверяем данные на новой странице');
    row.saveDocument=DOCUMENT_ID;row.saveAt=Date.now();tPersist();
    tTicket('post',row.url);tLeaving=true;
    let unloaded=false;window.addEventListener('pagehide',()=>{unloaded=true;},{once:true});
    button.click();
    const end=Date.now()+18000;
    while(Date.now()<end){if(unloaded)return;await sleep(300);}
    // A POST might have reached the server; never click Update twice automatically.
    tLeaving=false;sessionStorage.removeItem(TUTOR_TICKET);
    throw fail('Update User не привёл к загрузке новой страницы. Сохранение неопределённо; проверьте вручную.');
  }
  async function tRun(){
    if(tBusy)return;tBusy=true;tLeaving=false;
    try{
      while(true){
        tGuard();let i=tState.index;
        if(i<0||!tState.rows[i]||!ACTIVE.has(tState.rows[i].status))i=tState.rows.findIndex(r=>r.status==='pending');
        if(i<0){tState.running=false;tState.index=-1;tState.phase='idle';tPersist();tLog('ok','Очередь преподавателей завершена.');break;}
        tState.index=i;const row=tState.rows[i];
        try{
          if(tCurrentID()!==row.id){
            if(!row.expected||!['saving','verifying'].includes(row.status))tStage(row,'opening','Переход к профилю преподавателя');
            else tLog('info','Сохранение было отправлено; возвращаемся к профилю для проверки без повторного Update.',row);
            tNavigate(row.url);return;
          }
          await tReady(['saving','verifying'].includes(row.status));
          // Never edit a profile when the disabled WordPress login differs from Excel.
          if(tFieldNode('user_login').value.trim()!==row.login)throw fail(`Несовпадение login: Excel=${row.login}; профиль=${tFieldNode('user_login').value}. Сохранение запрещено.`);
          if(row.expected&&['saving','verifying'].includes(row.status)){
            if(row.saveDocument===DOCUMENT_ID){tStage(row,'verifying','Для проверки необходима новая загрузка редактора');tNavigate(row.url);return;}
            tStage(row,'verifying','Сверяем результат Update User после перезагрузки');
            const result=tSnapshot();
            const bioCheck=row.expected.bio===undefined?null:await tVerifyPersistedBio(row.expected.bio);
            // Keep actual saved content for the audit/report; never substitute
            // expected text to force a success result.
            if(bioCheck?.ok)result.bio=bioCheck.html;
            const errors=tDiff(result,row.expected);
            row.checked=new Date().toISOString();row.after={...result};
            if(bioCheck?.ok)tLog('info',`Profile Bio после сохранения: совпало (${bioCheck.source}, ${bioCheck.method}).`,row);
            else if(bioCheck)tLog('warn','Profile Bio после сохранения различается: '+bioCheck.info,row);
            if(errors.length){row.status='review';row.message='После сохранения не совпали: '+errors.join(', ');tLog('error',row.message,row);}
            else{row.status='done';row.message='Имя, публичное имя, Bio и ID фото проверены после загрузки';tLog('ok',row.message,row);}
            tState.phase='idle';tState.index=-1;tPersist();
            if(tSingle||tHalted||(row.status==='review'&&tState.settings.stopOnError)){tState.running=false;tPersist();break;}
            await tDelay();continue;
          }
          tStage(row,'filling','Сверяем исходный профиль и заполняем поля');
          row.before=tSnapshot();tPersist();
          await tSetField('first_name',row.first);
          await tSetField('last_name',row.last);
          await tSelectDisplay(row.display);
          const selectedPhotoID=row.img?await tWritePhoto(row.img,row):null;
          if(selectedPhotoID)row.selectedPhotoID=selectedPhotoID;
          // Set Bio last: WP Media Library may re-render TinyMCE on close.
          if(row.bio)await tWriteBio(row.bioHTML,row);
          // Blank bio/img leaves existing profile data untouched.
          const target={login:row.login,first:row.first,last:row.last,display:row.display,
            ...(row.bio?{bio:row.bioHTML}:{}),...(row.img?{img:selectedPhotoID}:{})};
          const current=tSnapshot(), errors=tDiff(current,target);
          if(errors.length)throw fail('Перед Update поля отличаются от Excel: '+errors.join(', '));
          row.expected=target;tPersist();
          await tSubmit(row);
          return; // Normally pagehide stops the execution before reaching this line.
        }catch(err){
          if(err===STOP)throw err;
          row.status=row.saveAt&&row.expected?'review':'error';row.message=err.message||String(err);
          tState.index=-1;tState.phase='idle';tPersist();tLog('error',row.message,row);
          if(err.fatal||tHalted||tSingle||tState.settings.stopOnError){tState.running=false;tPersist();break;}
          await tDelay();
        }
      }
    }catch(err){if(err!==STOP)tLog('error',err.message||String(err));tState.running=false;tPersist();}
    finally{if(!tLeaving){tBusy=false;tState.running=false;tPersist();release();tRender();}}
  }
  async function tStart(oneOnly=false,automatic=false){
    if(starting)return;
    if(busy||tBusy){tMessage('Уже выполняется другая очередь.');return;}
    tState=GM_getValue(TUTOR_KEY,tEmpty());
    starting=true;
    try{
      authCheck();await acquire();tHalted=false;tSingle=oneOnly||!!tState.stopAfterVerify;
      tState.stopAfterVerify=false;
      tState.paused=false;tState.owner=tabId;tState.run=automatic?tState.run:uid();
      tState.running=true;tState.single=tSingle;tPersist();tSetMode('tutors');
      await tRun();
    }catch(err){tState.running=false;tPersist();release();tMessage(err.message||String(err));tLog('error',err.message||String(err));}
    finally{starting=false;}
  }

  function tSetMode(mode){
    if(mode!=='courses'&&mode!=='tutors')return;
    mainMode=mode;GM_setValue(MODE_KEY,mode);
    root.getElementById('courseBody')?.classList.toggle('hidden',mode!=='courses');
    root.getElementById('tutorBody')?.classList.toggle('hidden',mode!=='tutors');
    root.querySelectorAll('[data-main-mode]').forEach(b=>b.classList.toggle('on',b.dataset.mainMode===mode));
    if(mode==='tutors')tRender();else render();
  }
  function tMessage(s){message(s);}
  function tEditable(){
    const l=GM_getValue(LEASE,null);
    if(busy||tBusy||(l&&l.expires>Date.now())){tMessage('Сначала остановите очередь и дождитесь освобождения вкладки.');return false;}
    tState=GM_getValue(TUTOR_KEY,tEmpty());return true;
  }
  function tTabSet(tab){
    tTab=tab;tPage=0;
    for(const name of ['queue','import','log','settings','help'])root.getElementById('t-'+name)?.classList.toggle('hidden',tab!==name);
    root.querySelectorAll('[data-tutor-tab]').forEach(b=>b.classList.toggle('on',b.dataset.tutorTab===tab));
    tRender();
  }
  function tMount(){
    const courseBody=panel.querySelector('.body');courseBody.id='courseBody';
    const mainNav=document.createElement('nav');mainNav.className='topmodes';
    mainNav.innerHTML='<button data-main-mode="courses">Курсы</button><button data-main-mode="tutors">Преподаватели</button>';
    courseBody.before(mainNav);
    const tutor=document.createElement('div');tutor.id='tutorBody';tutor.className='body hidden';
    tutor.innerHTML=`<div class="stats"><div class="card"><b id="t-total">0</b><span>Преподавателей</span></div><div class="card done"><b id="t-done">0</b><span>Выполнено</span></div><div class="card"><b id="t-pending">0</b><span>В очереди</span></div><div class="card bad"><b id="t-errors">0</b><span>Ошибки / сверка</span></div></div>
      <div class="progress"><i id="t-bar"></i></div><div class="current"><i class="dot" id="t-dot"></i><span id="t-current">Загрузите Excel с преподавателями</span></div>
      <div class="actions"><button class="primary" id="t-start">▶ Начать</button><button id="t-one">Один профиль</button><button id="t-pause">Ⅱ Пауза</button><button class="danger" id="t-stop">■ Стоп</button><button id="t-retry">Повторить ошибки</button><button id="t-report">↓ Отчёт</button></div>
      <nav class="tabs"><button class="on" data-tutor-tab="queue">Очередь</button><button data-tutor-tab="import">Импорт Excel</button><button data-tutor-tab="log">Журнал</button><button data-tutor-tab="settings">Настройки</button><button data-tutor-tab="help">Как работать</button></nav>
      <div class="view" id="t-queue"><div class="tools"><input id="t-search" type="search" placeholder="Имя, login, ID…"><select id="t-filter"><option value="all">Все статусы</option><option value="pending">В очереди</option><option value="done">Выполнено</option><option value="error">Ошибки и проверка</option></select></div><div id="t-rows"></div></div>
      <div class="view hidden" id="t-import"><div class="tools"><button id="t-template">↓ Шаблон Excel</button><span style="flex:1"></span><button class="danger" id="t-reset">Очистить очередь преподавателей</button></div><div class="drop" id="t-drop"><label for="t-file">Выбрать Excel-файл</label><input id="t-file" type="file" accept=".xlsx,.xls,.csv" hidden><small>Или перетащите сюда .xlsx / .xls / .csv</small><small id="t-filename">Только локальное чтение файла</small></div><div id="t-mapping" class="hidden"><div class="mapping"><label>Лист</label><select id="t-sheet"></select><label>url_edit</label><select id="t-mapURL"></select><label>login</label><select id="t-mapLogin"></select><label>name</label><select id="t-mapName"></select><label>bio</label><select id="t-mapBio"></select><label>img</label><select id="t-mapImg"></select></div><p class="hint">name: сначала имя, затем фамилия. Bio поддерживает текст и HTML. img — числовая часть имени файла фотографии (например 46020317267655.webp), НЕ внутренний ID WordPress. Пустые bio/img не заменяют существующие значения. Login проверяется до изменений.</p><div class="tools"><button id="t-check">Проверить файл</button><label class="hint" style="margin:0;align-self:center"><input type="checkbox" id="t-checkImages" checked> и фото в медиатеке</label><span style="flex:1"></span><button class="primary" id="t-load">Загрузить в очередь</button></div><div id="t-checkResult" class="check"></div></div><p class="hint">Все 5 столбцов обязательны, значения bio и img могут быть пустыми. После загрузки начните с кнопки «Один профиль».</p>${uploaderHTML('t')}</div>
      <div class="view hidden" id="t-log"><div class="tools"><button id="t-download-log">↓ Скачать журнал</button></div><div id="t-logs"></div></div>
      <div class="view hidden" id="t-settings"><label class="setting"><div>Пауза между преподавателями<small>Секунды после подтверждённого сохранения</small></div><input id="t-delay" type="number" min="1" max="60" value="3"></label><label class="setting"><input id="t-stop-errors" type="checkbox"><div>Останавливать очередь при ошибке<small>Неопределённое сохранение отмечается «Проверить».</small></div></label><p class="hint">URL профиля вида /wp-admin/user-edit.php?user_id=ID. Публичное имя формируется из name. Фото ищется по имени файла из img; внутренний attachment ID WordPress считывается из медиатеки и сверяется после перезагрузки.</p><button id="t-backup">↓ Резервная копия JSON</button></div>
      <div class="view help hidden" id="t-help"><h3>Преподаватели — как работать</h3><ol><li>Откройте <strong>${esc(location.hostname)}</strong>/wp-admin/users.php?role=tutor_instructor и войдите под администратором. Перейдите в раздел «Преподаватели».</li><li>Во вкладке «Импорт Excel» выберите файл с пятью столбцами: <code>url_edit</code>, <code>login</code>, <code>name</code>, <code>bio</code>, <code>img</code>. Выберите нужный лист и проверьте сопоставление колонок.</li><li><code>url_edit</code> должен вести на <strong>${esc(location.hostname)}</strong>/wp-admin/user-edit.php?user_id=ID. Ссылки на другие сайты отклоняются. <code>login</code> должен точно совпадать с Username профиля.</li><li><code>name</code> — имя и фамилия через пробел (первое слово → First Name, остальная часть → Last Name). Display name устанавливается полным именем. <code>bio</code> — новый текст/HTML описания. <code>img</code> — числовое имя файла фотографии, например 46020317267655 для 46020317267655.webp; это не attachment ID.</li><li>Нажмите «Загрузить в очередь» → «Один профиль». Убедитесь, что имя, Bio и фото на сайте правильные, затем нажмите «Начать» для остальных записей.</li><li>Скрипт проверяет login, меняет имя и фото, записывает Bio через WordPress Text, нажимает Update User и после перезагрузки проверяет поля. Пустые значения bio/img оставляют существующие данные.</li><li>В конце скачайте «Отчёт». Ошибки откройте кнопкой «⋯» в строке или в «Журнале»; повторите только после проверки причины.</li></ol><h3>Пауза, повтор и проверка</h3><p>«Пауза» и «Стоп» не отменяют уже отправленный Update User. При продолжении скрипт проверяет результат до нового сохранения. Статус «Проверить» требует проверки на самом сайте; если расхождение только в формате Bio, после личной проверки доступно «Подтвердить Bio вручную».</p><h3>Несколько сайтов</h3><p>Очередь преподавателей сайта <strong>${esc(location.hostname)}</strong> хранится отдельно от очереди курсов и отдельно от всех остальных доменов. Запускайте импорт для каждого сайта в его собственной админ-панели, без переходов между сайтами во время обработки.</p></div>
      <footer class="foot"><span id="t-footer">Очередь хранится в Tampermonkey</span><button id="t-prev">←</button><span id="t-pages" style="flex:none">1 / 1</span><button id="t-next">→</button></footer>`;
    panel.append(tutor);
    root.querySelectorAll('[data-main-mode]').forEach(b=>b.addEventListener('click',()=>tSetMode(b.dataset.mainMode)));
    root.querySelectorAll('[data-tutor-tab]').forEach(b=>b.addEventListener('click',()=>tTabSet(b.dataset.tutorTab)));
    const on=(id,ev,fn)=>root.getElementById(id).addEventListener(ev,fn);
    on('t-start','click',()=>tStart(false));on('t-one','click',()=>tStart(true));
    on('t-pause','click',()=>tStop(true));on('t-stop','click',()=>tStop(false));
    on('t-search','input',e=>{tSearch=e.target.value;tPage=0;tRenderRows();});
    on('t-filter','change',e=>{tFilter=e.target.value;tPage=0;tRenderRows();});
    on('t-prev','click',()=>{tPage=Math.max(0,tPage-1);tRenderRows();});
    on('t-next','click',()=>{tPage++;tRenderRows();});
    on('t-file','change',e=>tReadFile(e.target.files[0]));on('t-sheet','change',tMapping);
    const drop=root.getElementById('t-drop');
    drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});
    drop.addEventListener('dragleave',()=>drop.classList.remove('over'));
    drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('over');tReadFile(e.dataTransfer.files[0]);});
    on('t-load','click',tLoadQueue);on('t-check','click',tCheckFile);on('t-template','click',()=>downloadTemplate('tutor'));bindUploader('t');on('t-report','click',tReport);on('t-download-log','click',tDownloadLog);
    on('t-backup','click',()=>download(JSON.stringify(tState,null,2),EXPORT_PREFIX+'tutor-manager-backup.json','application/json'));
    on('t-delay','change',e=>{if(!tEditable())return;tState.settings.delay=Math.min(60,Math.max(1,Number(e.target.value)||3));tPersist();tRender();});
    on('t-stop-errors','change',e=>{if(!tEditable())return;tState.settings.stopOnError=e.target.checked;tPersist();tRender();});
    on('t-retry','click',()=>{if(!tEditable())return;let n=0;tState.rows.forEach(r=>{if(r.status==='error'&&!r.invalid){r.status='pending';r.message='Повторная попытка';delete r.expected;delete r.saveAt;n++;}});tLog('info',`Возвращено в очередь: ${n}`);});
    on('t-reset','click',()=>{
      if(!tEditable()||!confirm('Удалить только очередь преподавателей, историю и журнал? Данные курсов останутся.'))return;
      tState=tEmpty();tPersist();tBook=null;tImportName='';tPage=0;tSearch='';tFilter='all';
      root.getElementById('t-file').value='';root.getElementById('t-mapping').classList.add('hidden');
      root.getElementById('t-filename').textContent='Только локальное чтение файла';tTabSet('import');
    });
    if(!tState.rows.length)tTab='import';
    tTabSet(tTab);
    // Prefer the teacher screen when opened directly from Tutor LMS users listing.
    if(location.pathname==='/wp-admin/users.php'&&new URLSearchParams(location.search).get('role')==='tutor_instructor')mainMode='tutors';
    if(tCurrentID() && (tState.running||mainMode==='tutors'))mainMode='tutors';
    tSetMode(mainMode);
  }
  function tRender(){
    if(!root?.getElementById('t-total'))return;
    const count=statuses=>tState.rows.filter(r=>statuses.includes(r.status)).length;
    root.getElementById('t-total').textContent=tState.rows.length;
    root.getElementById('t-done').textContent=count(['done']);
    root.getElementById('t-pending').textContent=count(['pending',...ACTIVE]);
    root.getElementById('t-errors').textContent=count(['error','review']);
    root.getElementById('t-bar').style.width=(tState.rows.length?100*count(['done','skipped'])/tState.rows.length:0)+'%';
    const r=tState.rows[tState.index];
    root.getElementById('t-current').textContent=tBusy?`${tHalted?'Остановка':LABEL[r?.status]||'Обработка'} · ${r?.name||r?.login||''}`:(tState.paused?'Пауза · нажмите «Продолжить»':tState.rows.length?`${tState.filename} · ${tState.rows.length} профилей`:'Загрузите Excel с преподавателями');
    root.getElementById('t-dot').classList.toggle('run',tBusy);
    root.getElementById('t-start').textContent=tState.paused||tState.rows.some(r=>ACTIVE.has(r.status))?'▶ Продолжить':'▶ Начать';
    const can=tState.rows.some(r=>r.status==='pending'||ACTIVE.has(r.status));
    root.getElementById('t-start').disabled=tBusy||busy||!can;
    root.getElementById('t-one').disabled=tBusy||busy||!can;
    root.getElementById('t-stop').disabled=!tBusy;
    root.getElementById('t-pause').disabled=!tBusy||tHalted;
    root.getElementById('t-retry').disabled=tBusy||busy||!tState.rows.some(r=>r.status==='error'&&!r.invalid);
    root.getElementById('t-reset').disabled=tBusy||busy;
    root.getElementById('t-load').disabled=tBusy||busy;
    root.getElementById('t-delay').disabled=tBusy||busy;
    root.getElementById('t-stop-errors').disabled=tBusy||busy;
    root.getElementById('t-delay').value=tState.settings.delay;
    root.getElementById('t-stop-errors').checked=!!tState.settings.stopOnError;
    root.getElementById('t-footer').textContent=tState.updated?'Сохранено локально · '+new Date(tState.updated).toLocaleTimeString():'Очередь хранится в Tampermonkey';
    if(tTab==='queue')tRenderRows();if(tTab==='log')tRenderLog();
  }
  function tRenderRows(){
    const rows=tState.rows.filter(r=>(tFilter==='all'||(tFilter==='error'?['error','review'].includes(r.status):r.status===tFilter))&&`${r.name} ${r.login} ${r.id}`.toLowerCase().includes(tSearch.toLowerCase()));
    const pages=Math.max(1,Math.ceil(rows.length/25));tPage=Math.min(tPage,pages-1);
    root.getElementById('t-pages').textContent=`${tPage+1} / ${pages}`;
    root.getElementById('t-prev').disabled=tPage===0;root.getElementById('t-next').disabled=tPage>=pages-1;
    const el=root.getElementById('t-rows');
    if(!rows.length){el.innerHTML='<div class="empty"><b>Нет строк</b>Импортируйте Excel или измените фильтр.</div>';return;}
    el.innerHTML=`<table><thead><tr><th style="width:45px">№</th><th>Преподаватель</th><th style="width:80px">img</th><th style="width:110px">Статус</th><th style="width:35px"></th></tr></thead><tbody>${rows.slice(tPage*25,tPage*25+25).map(r=>`<tr class="${tState.rows[tState.index]===r?'currentrow':''}"><td>${r.excelRow}</td><td><span class="title" title="${esc(r.name)}">${esc(r.name)}</span><small>${esc(r.login)} · ID ${esc(r.id||'—')} · ${esc(r.message)}</small></td><td>${esc(r.img||'—')}</td><td><span class="badge ${r.status}">${LABEL[r.status]}</span></td><td><button data-t-detail="${r.key}">⋯</button></td></tr>`).join('')}</tbody></table>`;
    el.querySelectorAll('[data-t-detail]').forEach(b=>b.onclick=()=>tDetail(tState.rows.find(r=>r.key===b.dataset.tDetail)));
  }
  function tDetail(r){
    root.querySelector('.detail')?.remove();const d=document.createElement('div');d.className='detail';
    d.innerHTML=`<header><b>Строка ${r.excelRow} · ${esc(r.login)}</b><button data-close>Закрыть</button></header><p><span class="badge ${r.status}">${LABEL[r.status]}</span> ${esc(r.message)}</p><p><strong>${esc(r.name)}</strong></p><p>Имя: ${esc(r.first)} · Фамилия: ${esc(r.last)}</p><p>Display name: ${esc(r.display)}</p><p>Фото (имя файла): ${esc(r.img||'не изменяется')} · attachment ID: ${esc(r.selectedPhotoID||'ещё не выбран')}</p><p><a href="${esc(r.url||'#')}" target="_blank" rel="noopener noreferrer">Открыть профиль</a></p><h4>Profile Bio</h4><pre>${esc(r.bio||'не изменяется')}</pre><div class="actions"><button data-verify>Повторить проверку</button><button data-confirm-bio class="hidden">Подтвердить Bio вручную</button><button data-skip>Пропустить</button><button data-reset>Вернуть в очередь</button></div>`;
    d.querySelector('[data-close]').onclick=()=>d.remove();
    d.querySelector('[data-verify]').disabled=!r.expected||!r.saveAt;
    d.querySelector('[data-verify]').onclick=()=>{if(!tEditable())return;const row=tState.rows.find(x=>x.key===r.key);row.status='verifying';row.saveDocument=DOCUMENT_ID;tState.index=tState.rows.indexOf(row);tState.phase='verifying';tPersist();d.remove();tStart(true);};
    const manualBioOnly=r.status==='review'&&!!r.expected&&!!r.saveAt&&!!r.after&&
      r.message.includes('Profile Bio')&&tDiff({...r.after,bio:r.expected.bio},r.expected).length===0;
    const confirmBio=d.querySelector('[data-confirm-bio]');
    if(manualBioOnly)confirmBio.classList.remove('hidden');
    confirmBio.onclick=()=>{
      if(!tEditable())return;
      const row=tState.rows.find(x=>x.key===r.key);
      if(!row||row.status!=='review'||!row.expected||!row.after||
        tDiff({...row.after,bio:row.expected.bio},row.expected).length!==0){tMessage('Статус изменился или имеются другие расхождения.');return;}
      if(!confirm('Подтверждаете, что лично открыли профиль на сайте и проверили, что Bio правильный? Скрипт не будет повторно нажимать Update User.'))return;
      row.status='done';row.manualBioVerified=true;row.checked=new Date().toISOString();
      row.message='Bio подтверждено вручную после проверки на сайте (без повторного сохранения)';
      tLog('warn',row.message,row);tPersist();tRender();d.remove();
    };
    d.querySelector('[data-skip]').onclick=()=>{if(!tEditable())return;const row=tState.rows.find(x=>x.key===r.key);row.status='skipped';if(tState.index===tState.rows.indexOf(row))tState.index=-1;tPersist();tRender();d.remove();};
    d.querySelector('[data-reset]').onclick=()=>{if(!tEditable())return;const row=tState.rows.find(x=>x.key===r.key);if(row.invalid){tMessage('Исправьте Excel и импортируйте заново.');return;}if(['done','review','saving','verifying'].includes(row.status)&&!confirm('Повторно заполнить и отправить Update User?'))return;row.status='pending';delete row.expected;delete row.saveAt;row.message='Возвращено в очередь';tPersist();tRender();d.remove();};
    (root.getElementById(mainMode==='tutors'?'tutorBody':'courseBody')||panel).append(d);
  }
  function tRenderLog(){root.getElementById('t-logs').innerHTML=tState.logs.slice().reverse().map(l=>`<div class="logline ${esc(l.level)}"><time>${new Date(l.time).toLocaleTimeString()}</time><span>${l.row?'№ '+l.row:'Система'}</span><span>${esc(l.message)}</span></div>`).join('')||'<div class="empty">Журнал пока пуст</div>';}
  async function tReadFile(file){
    if(!file||!tEditable())return;
    try{
      if(typeof XLSX==='undefined')throw fail('Библиотека Excel (SheetJS) не загружена.');
      if(file.size>25*1024*1024)throw fail('Максимальный размер Excel — 25 МБ.');
      tBook=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:false});tImportName=file.name;
      root.getElementById('t-filename').textContent=file.name;
      root.getElementById('t-sheet').innerHTML=tBook.SheetNames.map((n,i)=>`<option value="${i}">${esc(n)}</option>`).join('');
      root.getElementById('t-mapping').classList.remove('hidden');tMapping();tTabSet('import');
    }catch(err){tMessage(err.message||String(err));}
  }
  function tSheetData(){return XLSX.utils.sheet_to_json(tBook.Sheets[tBook.SheetNames[Number(root.getElementById('t-sheet').value)]],{header:1,defval:'',raw:false,blankrows:true});}
  function tMapping(){
    const headers=tSheetData()[0]||[];
    for(const [name,alias] of Object.entries({URL:'urledit',Login:'login',Name:'name',Bio:'bio',Img:'img'})){
      const sel=root.getElementById('t-map'+name);
      sel.innerHTML='<option value="">Выберите колонку…</option>'+headers.map((h,i)=>`<option value="${i}">${esc(h||`Колонка ${i+1}`)}</option>`).join('');
      const i=headers.findIndex(h=>normalizeHeader(h)===alias);sel.value=i<0?'':String(i);
    }
  }
  function tBuildRows(){
    const names=['URL','Login','Name','Bio','Img'],cols=names.map(n=>root.getElementById('t-map'+n).value);
    if(cols.some(x=>x==='')||new Set(cols).size!==5)throw fail('Выберите 5 разных столбцов: url_edit, login, name, bio, img.');
    const [urlCol,loginCol,nameCol,bioCol,imgCol]=cols.map(Number),data=tSheetData(),seen=new Map(),logins=new Map(),rows=[];
    for(let i=1;i<data.length;i++){
      const line=data[i];if(line.every(v=>!String(v).trim()))continue;
      const row={key:uid(),excelRow:i+1,sourceURL:String(line[urlCol]??'').trim(),login:String(line[loginCol]??'').trim(),name:String(line[nameCol]??'').trim(),bio:String(line[bioCol]??'').trim(),img:String(line[imgCol]??'').trim(),status:'pending',message:'',id:'',url:'',first:'',last:'',display:'',bioHTML:''};
      try{
        const v=row.sourceURL,u=/^\d+$/.test(v)?tURL(`${ORIGIN}/wp-admin/user-edit.php?user_id=${v}`):tURL(v);row.id=u.id;row.url=u.url;
        if(seen.has(row.id))throw fail('Повторный user_id '+row.id+' в файле (строка '+seen.get(row.id)+').');seen.set(row.id,row.excelRow);
        if(!row.login)throw fail('Пустой login.');
        if(logins.has(row.login.toLowerCase()))throw fail('Повторный login '+row.login+' (строка '+logins.get(row.login.toLowerCase())+').');logins.set(row.login.toLowerCase(),row.excelRow);
        Object.assign(row,tSplitName(row.name));
        if(row.img&&!/^[1-9]\d*$/.test(row.img))throw fail('img должен содержать числовое имя изображения (например 46020317267655), не attachment ID WordPress. Избегайте научной записи Excel.');
        row.bioHTML=tBioHTML(row.bio);
      }catch(err){row.status='error';row.invalid=true;row.message=err.message||String(err);}
      rows.push(row);
    }
    if(!rows.length)throw fail('На листе нет строк для обработки.');
    return rows;
  }
  let tImporting=false;
  async function tCheckFile(){
    if(!tBook){tMessage('Сначала выберите Excel-файл.');return;}
    if(tImporting||!tEditable())return;
    const out=root.getElementById('t-checkResult');tImporting=true;root.getElementById('t-check').disabled=true;
    try{
      const rows=tBuildRows();
      for(const r of rows)if(!r.invalid){r.warnings=[];if(!r.bio&&!r.img)r.warnings.push('bio и img пустые: изменится только имя.');}
      const media=root.getElementById('t-checkImages').checked?await checkMedia(rows.filter(r=>!r.invalid).map(r=>r.img),t=>{out.textContent=t;},'Фото'):new Map();
      showCheck(out,rows,media,'Проверка '+tImportName);
    }catch(err){out.textContent='';tMessage(err.message||String(err));}
    finally{tImporting=false;root.getElementById('t-check').disabled=false;}
  }
  function tLoadQueue(){
    if(!tBook||!tEditable())return;
    try{
      const rows=tBuildRows();
      if(tState.rows.length&&!confirm('Заменить текущую очередь преподавателей? При необходимости скачайте отчёт.'))return;
      const settings=tState.settings;tState=tEmpty();tState.settings=settings;tState.rows=rows;tState.filename=tImportName;
      root.getElementById('t-checkResult').textContent='';
      tPage=0;tPersist();tTabSet('queue');tLog('info',`Импортировано ${rows.length} профилей. Ошибок формата: ${rows.filter(r=>r.invalid).length}.`);
    }catch(err){tMessage(err.message||String(err));}
  }
  function tReport(){
    download(csv([['Excel Row','User ID','Login','Name','First Name','Last Name','Display Name','Bio','img filename','Selected attachment ID','url_edit','Status','Message','Checked At','Original First','Original Last','Original Display Name','Original Bio','Original Photo ID','Saved First','Saved Last','Saved Display Name','Saved Bio','Saved Photo ID'],
      ...tState.rows.map(r=>[r.excelRow,r.id,r.login,r.name,r.first,r.last,r.display,r.bio,r.img,r.selectedPhotoID,r.sourceURL,LABEL[r.status],r.message,r.checked,r.before?.first,r.before?.last,r.before?.display,r.before?.bio,r.before?.img,r.after?.first,r.after?.last,r.after?.display,r.after?.bio,r.after?.img])]),EXPORT_PREFIX+'tutor-manager-report.csv','text/csv;charset=utf-8');
  }
  function tDownloadLog(){download(csv([['Time','Level','Excel Row','Login','Stage','Message'],...tState.logs.map(l=>[l.time,l.level,l.row,l.login,l.stage,l.message])]),EXPORT_PREFIX+'tutor-manager-log.csv','text/csv;charset=utf-8');}
  async function tResumeOnLoad(){
    let ticket=null;try{ticket=JSON.parse(sessionStorage.getItem(TUTOR_TICKET)||'null');}catch{}
    sessionStorage.removeItem(TUTOR_TICKET);
    const row=tState.rows[tState.index];
    const mustVerify=!!row&&['saving','verifying'].includes(row.status)&&!!row.expected&&!!tState.stopAfterVerify;
    if(ticket?.tab===tabId && ticket.run===tState.run && Date.now()-ticket.at<120000 &&
       (tState.running||mustVerify) && row && location.origin===ORIGIN){
      tLog('info','Новая страница загружена: продолжаем очередь преподавателей.',tState.rows[tState.index]);
      await tStart(tState.single,true);
    }else if(tState.running){
      const l=GM_getValue(LEASE,null);
      if(!l||l.expires<Date.now()||l.tab===tabId){tState.running=false;tPersist();tLog('info','Автопереход не подтверждён. Нажмите «Продолжить».',tState.rows[tState.index]);}
    }
  }

  // Test hook is available only in a Node VM, never on the web page.
  if(typeof module!=='undefined'&&module.exports){module.exports={ORIGIN,SITE_SUFFIX,KEY,TUTOR_KEY,MODE_KEY,LEASE,courseURL,price,slug,normalizeHeader,csv,htmlSignature,cleanHTML,differences,tURL,tSplitName,tBioHTML,tDiff,tReadBio,tWriteBio,tBioIframeBody,tBioDebug,tSetBioTextarea,tActiveBioEditor,tSwitchBioToText,tBioFailureDetails,tBioSemanticText,tBioCompare,tPersistedBioCheck,tVerifyPersistedBio};return;}
  GM_getTab(async info=>{
    try{
    tabId=info.ycTabId||uid();info.ycTabId=tabId;GM_saveTab(info);
    let ticket=null;try{ticket=JSON.parse(sessionStorage.getItem(TICKET)||'null');}catch{}sessionStorage.removeItem(TICKET);
    mount();captureErrors();
    let sameCourse=false;try{sameCourse=!!ticket&&courseURL(ticket.url).id===currentCourse();}catch{}
    if(ticket&&ticket.tab===tabId&&ticket.run===state.run&&Date.now()-ticket.at<90000&&sameCourse){
      log('info','Страница загружена: продолжаем сохранённый этап',state.rows[state.index]);
      await start(state.single,true);
    }else if(state.running){
      const l=GM_getValue(LEASE,null);if(!l||l.expires<Date.now()||l.tab===tabId){state.running=false;persist();log('info','Автопереход не подтверждён. Нажмите «Продолжить» для возобновления.',state.rows[state.index]);}
    }
    if(!busy)await tResumeOnLoad();
    if(location.pathname.includes('wp-login.php')){
      state.running=false;tState.running=false;tPersist();release();log('error','Требуется вход администратора. После входа откройте wp-admin и нажмите «Продолжить».',state.rows[state.index]);
      message('Войдите администратором, затем откройте wp-admin и нажмите «Продолжить».');
    }
    }catch(err){Unified.error('Запуск управления курсами: '+(err.message||String(err)));}
  });
})();
  }catch(e){error('Запуск управления курсами: '+e.message);}
  try{
    /*
  Enrollments · Excel → Tutor LMS
  - Вход: Excel/CSV с одним столбцом точных названий курсов (шаблон: «↓ Шаблон Excel»,
    пример в репозитории: templates/enrollments-template.xlsx). Студенты в файле не нужны.
  - Файл можно загрузить на любой странице wp-admin, запуск — только на странице Tutor LMS Enrollments.
  - На каждой странице списка (обычно 10 строк) нажимает «Name»,
    затем стрелку вправо, пока не выбрано нужное число (диапазон в «Импорт Excel»).
    На последней странице снимает лишние галочки при необходимости.
  - Перед Add проверяет отмеченные строки. При несовпадении
    счётчиков останавливается без Enroll Now.
  - Если структура таблицы / пагинация неизвестна, приостанавливается, НЕ нажимая Enroll Now.
  - Тест: обрабатывает только один курс и НЕ нажимает Enroll Now.
  - Курс: выбирает ПЕРВЫЙ из результатов поиска (даже если их несколько),
    выполняет имитацию наведения на карточку/цену и кликает Select.
  - После Enroll Now обрабатывает итоговое окно с кнопкой Okay,
    затем кликает Enroll Students, чтобы открыть следующий курс.
  - При ошибке/непонятном ответе сайта останавливается, не создавая дубль.
  - Данные Excel (только названия курсов) хранятся в sessionStorage этой вкладки.
*/

(() => {
  'use strict';
  const BASE = location.origin + '/wp-admin/admin.php?page=enrollments&action=add_new';
  const KEY = 'yourcourse_excel_enrollment_v1';
  const S = (s, scope = document) => scope.querySelector(s);
  const SA = (s, scope = document) => Array.from(scope.querySelectorAll(s));
  const sleep = Unified.sleep;
  const norm = s => String(s || '').normalize('NFKC').replace(/\s+/g, ' ').trim().toLocaleLowerCase();
  const visible = el => !!el && el.isConnected && el.getClientRects().length > 0 &&
    getComputedStyle(el).visibility !== 'hidden' && getComputedStyle(el).display !== 'none';
  // Видимость с учётом родителей: модальные окна часто гаснут через opacity / aria-hidden и остаются в DOM.
  const reallyShown = el => {
    if (!visible(el)) return false;
    for (let a = el; a && a !== document.body; a = a.parentElement) {
      const cs = getComputedStyle(a);
      if (Number(cs.opacity) === 0 || a.getAttribute('aria-hidden') === 'true' || a.hasAttribute('inert')) return false;
    }
    return true;
  };
  const byText = (scope, sel, text) => SA(sel, scope).find(e => visible(e) && norm(e.textContent) === norm(text));
  const rand = (min, max) => Math.floor(Math.random() * (max - min + 1)) + min;
  const shuffle = arr => {
    const out = arr.slice();
    for (let i = out.length - 1; i > 0; i--) {
      const j = rand(0, i);
      [out[i], out[j]] = [out[j], out[i]];
    }
    return out;
  };
  const initial = () => ({
    titles: [], fileName: '', index: 0, done: [], status: 'idle', phase: 'idle',
    test: false, target: 0, selected: 0, log: [], manualReason: '', existing: null, errors: [], thread: null
  });
  // Диапазон студентов на курс и учёт текущего счётчика: хранятся для сайта, а не только во вкладке.
  const RANGE_KEY = 'yc.enroll.range.v1';
  function loadRange() {
    let r = {}; try { r = JSON.parse(localStorage.getItem(RANGE_KEY) || '{}'); } catch {}
    const min = Number.isInteger(r.min) ? r.min : 20, max = Number.isInteger(r.max) ? r.max : 60;
    return { min, max, useCounter: r.useCounter !== false, continueOnError: r.continueOnError !== false,
      threads: [1,2,3,4].includes(r.threads) ? r.threads : 1 };
  }
  let range = loadRange();
  function saveRange(min, max, useCounter, continueOnError = range.continueOnError, threads = range.threads) {
    min = Math.round(Number(min)); max = Math.round(Number(max));
    if (!Number.isFinite(min) || !Number.isFinite(max) || min < 1 || max > 500 || min > max) throw new Error('Диапазон студентов: от 1 до 500, «от» не больше «до».');
    threads = Math.min(4, Math.max(1, Math.round(Number(threads)) || 1));
    range = { min, max, useCounter: !!useCounter, continueOnError: !!continueOnError, threads };
    localStorage.setItem(RANGE_KEY, JSON.stringify(range));
    return range;
  }
  // Счётчик студентов курса: <div><svg …иконка пользователя…><span>58</span></div>.
  const USER_ICON = 'M10.0001 4.90384';
  function courseStudentCounter(scope = document, unique = false) {
    const found = [];
    for (const path of SA(`svg path[d^="${USER_ICON}"]`, scope)) {
      const box = path.closest('svg')?.parentElement;
      if (!box || !visible(box)) continue;
      const span = Array.from(box.children).find(el => el.tagName === 'SPAN' && /^\s*\d{1,6}\s*$/.test(el.textContent || ''));
      if (span) { if (!unique) return Number(span.textContent.trim()); found.push(Number(span.textContent.trim())); }
    }
    return found.length === 1 ? found[0] : null;
  }
  let state;
  try { state = Object.assign(initial(), JSON.parse(sessionStorage.getItem(KEY) || '{}')); }
  catch { state = initial(); }
  if (!Array.isArray(state.errors)) state.errors = [];
  // === Потоки: список делится между несколькими окнами браузера, каждое окно ведёт свою часть. ===
  const RUN_KEY = 'yc.enroll.run.' + location.hostname;
  const threadKey = (run, k) => `yc.enroll.thread.${location.hostname}.${run}.${k}`;
  const shareOf = (titles, k, n) => titles.filter((_, i) => i % n === k - 1);
  const threadURL = (run, k) => BASE + `#yc-run=${run}&k=${k}`;
  (() => {
    const m = /^#yc-run=([\w-]+)&k=(\d)$/.exec(location.hash);
    if (!m) return;
    history.replaceState(null, '', location.pathname + location.search);
    const run = GM_getValue(RUN_KEY, null), k = Number(m[2]);
    if (!run || run.id !== m[1] || k < 2 || k > run.n) return;
    // Новое окно получает копию sessionStorage открывшего окна: если здесь уже идёт именно этот поток, не трогаем.
    if (state.thread?.run === run.id && state.thread.k === k) return;
    if (!window.opener && (['running','manual_course','manual_students'].includes(state.status) || state.phase === 'submitted')) return;
    state = Object.assign(initial(), { titles: shareOf(run.titles, k, run.n), fileName: run.fileName, status: 'running',
      thread: { run: run.id, k, n: run.n } });
    state.log.push(`[${new Date().toLocaleTimeString('ru-RU')}] Окно-поток ${k} из ${run.n}: курсов ${state.titles.length}.`);
    sessionStorage.setItem(KEY, JSON.stringify(state));
  })();
  function threadSnapshot() {
    return { k: state.thread.k, total: state.titles.length, index: state.index, status: state.status,
      done: state.done.filter(d => !d.skipped && !d.error).length, current: state.titles[state.index] || '',
      errors: state.errors, updated: Date.now() };
  }
  function threadRows() {
    if (!state.thread) return [];
    const rows = [];
    for (let k = 1; k <= state.thread.n; k++) rows.push(k === state.thread.k ? threadSnapshot() : GM_getValue(threadKey(state.thread.run, k), null) || { k, missing: true });
    return rows;
  }
  function allErrors() {
    if (!state.thread) return state.errors.map(e => ({ ...e, k: null }));
    return threadRows().flatMap(r => (r.errors || []).map(e => ({ ...e, k: r.k })));
  }
  const nonStop = () => range.continueOnError && !state.test;
  // Курс с ошибкой записывается в список «Ошибки», работа идёт дальше с чистой формы.
  function failCourse(message, kind = 'error') {
    message = String(message).replace(/[.\s]+$/, '');
    const title = current();
    if (!title) return;
    jobId++;
    const entry = { title, error: String(message).slice(0, 400), kind, count: state.selected, existing: state.existing,
      time: new Date().toISOString(), row: state.index + 1 };
    state.done.push(entry); state.errors.push(entry);
    state.errStreak = kind === 'error' ? (state.errStreak || 0) + 1 : 0;
    state.index++; state.phase = 'idle'; state.target = 0; state.selected = 0; state.existing = null; state.manualReason = '';
    state.status = state.index < state.titles.length ? 'running' : 'done';
    if (state.status === 'running' && state.errStreak >= 3) {
      // Три ошибки подряд почти всегда значат проблему со страницей или сайтом, а не с курсами: не сжигаем весь список.
      log(`Ошибка: «${title}» — ${message}. Записано во вкладку «Ошибки».`);
      status('paused', 'Три курса подряд с ошибкой — похоже, проблема не в курсах, а в странице или сайте. Посмотрите «Журнал», затем нажмите «Продолжить».');
      log('Пауза после трёх ошибок подряд.');
      return;
    }
    log(`${kind === 'check' ? 'Проверить' : 'Ошибка'}: «${title}» — ${message}. Записано во вкладку «Ошибки», продолжаю.`);
    if (state.status === 'running') setTimeout(() => location.assign(BASE), 500);
  }
  function uncertain(message) {
    if (nonStop()) throw new Error(message);
    status('needs_confirmation', message); log(message); return false;
  }
  let workbook = null;
  let jobId = 0;
  let active = false;
  let courseWasClicked = false;
  let ui = {};
  // Вне страницы Enrollments доступны только загрузка файла и инструкция; автоматика не запускается.
  const isEnrollPage = Unified.enrollAvailable;

  function save() {
    Unified.enrollmentBusy=active || state.status==='running' || state.status==='manual_course' || state.status==='manual_students';
    if(!Unified.enrollmentBusy)Unified.release('enrollments');
    // Never auto-repeat an uncertain submission on reload.
    sessionStorage.setItem(KEY, JSON.stringify(state));
    if (state.thread) GM_setValue(threadKey(state.thread.run, state.thread.k), threadSnapshot());
  }
  function log(message) {
    const t = new Date().toLocaleTimeString('ru-RU');
    state.log.push(`[${t}] ${message}`);
    state.log = state.log.slice(-90);
    save(); render();
    console.log('[Course Manager · Enrollments]', message);
  }
  function status(status, reason = '') {
    state.status = status; state.manualReason = reason; save(); render();
  }
  function isAddNew() { return new URL(location.href).searchParams.get('action') === 'add_new'; }
  function current() { return state.titles[state.index] || ''; }
  function isStopped(id) { return id !== jobId || state.status === 'stopped'; }
  async function checkpoint(id) {
    Unified.check('enrollments');
    if (isStopped(id)) throw new Error('STOP');
    while (state.status === 'paused' || state.status === 'manual_students') {
      await sleep(180);
      if (isStopped(id)) throw new Error('STOP');
    }
  }
  async function delay(ms, id) {
    let left = ms;
    while (left > 0) {
      await checkpoint(id);
      const step = Math.min(left, 150);
      await sleep(step); left -= step;
    }
  }
  async function waitFor(fn, id, timeout = 12000, interval = 180) {
    const start = Date.now();
    while (Date.now() - start < timeout) {
      await checkpoint(id);
      const item = fn();
      if (item) return item;
      await sleep(interval);
    }
    return null;
  }
  function click(el, name) {
    if (!visible(el) || el.disabled) throw new Error(`Недоступна кнопка «${name}»`);
    el.click();
  }
  function setReactValue(el, value) {
    // The native setter is required for React-controlled inputs.
    const proto = Object.getPrototypeOf(el);
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set ||
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
    setter.call(el, value);
    el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: value }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }
  function dataButton(cy, type) {
    return SA(`button[data-cy="${cy}"]${type ? `[type="${type}"]` : ''}`)
      .find(el => visible(el) && !el.disabled);
  }
  function courseSelectButtons() {
    // The site's Select button can be hidden until hovering the price/card.
    return SA('button[data-cy="select-course"]')
      .filter(b => !ui.root?.contains(b) && b.isConnected);
  }
  function isCoursePrice(el) {
    if (!el || !visible(el)) return false;
    if (el.matches('[data-cy*="price"],[class*="price"],[class*="Price"]')) return true;
    return /(?:\$|€|£|₽|₹|\b(?:free|usd|eur|price|mdl|lei)\b|\d[.,]\d{2})/i.test(el.textContent || '');
  }
  function courseCardFor(el, title = '') {
    const exactName = norm(title);
    const isSelect = !!el?.matches?.('button[data-cy="select-course"]');
    let item = el;
    let best = null;
    for (let depth = 0; item && item !== document.body && depth < 9; depth++, item = item.parentElement) {
      if (!visible(item)) continue;
      const t = norm(item.textContent);
      // Avoid treating the full dialog or whole page as a single card.
      if (t.length > 1200) break;
      if ((isSelect || exactName && t.includes(exactName)) &&
          (item.querySelector('button[data-cy="select-course"]') ||
           item.querySelector('[class*="price"], [class*="Price"], [data-cy*="price"]') ||
           /(?:\$|€|£|₽|₹|\bfree\b)/i.test(t))) best = item;
      if (item.matches('tr,li,[role="row"],[data-cy*="course"],[class*="course-card"],[class*="courseCard"]')) {
        if (isSelect || !exactName || t.includes(exactName)) return item;
      }
    }
    return best;
  }
  function hoverLikeMouse(el) {
    if (!el || !visible(el)) return;
    try { el.scrollIntoView({block:'nearest', inline:'nearest', behavior:'instant'}); }
    catch { el.scrollIntoView({block:'nearest'}); }
    const r = el.getBoundingClientRect();
    const x = Math.round(r.left + Math.min(r.width * 0.5, Math.max(1,r.width-1)));
    const y = Math.round(r.top + Math.min(r.height * 0.5, Math.max(1,r.height-1)));
    const opts = {bubbles:true, cancelable:true, composed:true, clientX:x, clientY:y, relatedTarget:null};
    // React uses bubbling mouseover to synthesize onMouseEnter.
    if (typeof PointerEvent === 'function') {
      el.dispatchEvent(new PointerEvent('pointerover', { ...opts, pointerType:'mouse', isPrimary:true }));
      el.dispatchEvent(new PointerEvent('pointerenter', { ...opts, bubbles:false, pointerType:'mouse', isPrimary:true }));
      el.dispatchEvent(new PointerEvent('pointermove', { ...opts, pointerType:'mouse', isPrimary:true }));
    }
    el.dispatchEvent(new MouseEvent('mouseover', opts));
    el.dispatchEvent(new MouseEvent('mouseenter', {...opts, bubbles:false}));
    el.dispatchEvent(new MouseEvent('mousemove', opts));
  }
  // Hover over course card and price, then expose CSS-hover-only button without
  // moving the real OS mouse (not possible from a userscript).
  function revealCourseOptions(title, searchInput) {
    const root = searchInput.closest('[role="dialog"], [aria-modal="true"]') || document;
    let cards = [];
    for (const button of courseSelectButtons()) {
      const card = courseCardFor(button, title);
      if (card && visible(card) && !cards.includes(card)) cards.push(card);
    }
    if (!cards.length) {
      // Some React UIs create Select only AFTER hovering a card. Try the exact title.
      const titleEls = SA('h2,h3,h4,h5,span,p,div,strong', root)
        .filter(el => visible(el) && norm(el.textContent) === norm(title) &&
          !Array.from(el.children).some(ch => norm(ch.textContent) === norm(title)));
      for (const el of titleEls.slice(0,10)) {
        const card = courseCardFor(el, title) || el.closest('li,tr,[role="row"]') || el.parentElement?.parentElement;
        if (card && visible(card) && !cards.includes(card)) cards.push(card);
      }
    }
    // Enumerate all visible cards in the returned search results, not only
    // the one whose title exactly matches the Excel text. Otherwise a UI that
    // renders buttons on hover could appear to have only one result.
    const priceNodes = SA('[data-cy*="price"],[class*="price"],[class*="Price"]', root)
      .filter(el => visible(el) && (el.textContent || '').length < 90);
    for (const price of priceNodes.slice(0,80)) {
      const card = price.closest('tr,li,[role="row"],[class*="course-card"],[class*="courseCard"]') ||
        price.parentElement?.parentElement;
      if (card && card !== root && visible(card) && !cards.includes(card)) cards.push(card);
    }
    // When price has no useful class, look for compact currency labels.
    if (cards.length <= 1) {
      for (const el of SA('span,strong,p', root).filter(e => visible(e) && e.children.length===0 &&
        (e.textContent || '').length < 55 && isCoursePrice(e)).slice(0,80)) {
        const card = el.closest('tr,li,[role="row"],[class*="course-card"],[class*="courseCard"]') ||
          el.parentElement?.parentElement;
        if (card && card !== root && visible(card) && !cards.includes(card)) cards.push(card);
      }
    }
    for (const card of cards) {
      hoverLikeMouse(card);
      const priceEls = SA('[data-cy*="price"],[class*="price"],[class*="Price"],span,div,strong', card)
        .filter(el => visible(el) && el.children.length < 3 && isCoursePrice(el));
      // Prefer a real price element and NOT the whole result card.
      const price = priceEls.sort((a,b) => a.textContent.length - b.textContent.length)[0];
      if (price) hoverLikeMouse(price);
    }
    // Only manipulate buttons whose own course card is visible; don't expose
    // hidden/stale results elsewhere on the page.
    const buttons = courseSelectButtons().filter(b => {
      if (visible(b)) return true;
      const card = courseCardFor(b, title);
      if (!card || !visible(card)) return false;
      for (let ancestor = b; ancestor && ancestor !== card; ancestor = ancestor.parentElement) {
        const cs = getComputedStyle(ancestor);
        if (cs.display === 'none') ancestor.style.setProperty('display','inline-flex','important');
        if (cs.visibility === 'hidden') ancestor.style.setProperty('visibility','visible','important');
        if (cs.opacity === '0') ancestor.style.setProperty('opacity','1','important');
        ancestor.style.setProperty('pointer-events','auto','important');
      }
      return visible(b);
    });
    return buttons;
  }
  // Find search on the recently opened Select Course modal, including portals
  // that do not advertise role="dialog". Do not depend on generated CSS classes or UUID ids.
  function findCourseSearch() {
    const candidates = SA('input[name="search"], input[placeholder="Search..."], input[placeholder*="Search"]')
      .filter(el => visible(el) && !ui.root?.contains(el));
    return candidates.find(el => el.closest('[role="dialog"], [aria-modal="true"]')) ||
      candidates.find(el => norm(el.getAttribute('placeholder')).includes('search')) ||
      candidates[0] || null;
  }
  async function searchCourse(name, id) {
    state.phase = 'course_search'; save();
    const open = await waitFor(() => dataButton('select-course-plan'), id, 15000);
    if (!open) throw new Error('Не найдена кнопка Select Course.');
    click(open, 'Select Course');
    const input = await waitFor(findCourseSearch, id, 12000);
    if (!input) throw new Error('Не найден поиск курсов.');
    input.focus();
    setReactValue(input, name);
    log(`Ищу курс: ${name}`);
    // Give React's debounce and the network search time to replace stale results.
    await delay(1900, id);
    const start = Date.now();
    let lastSignature = null;
    let stableSince = Date.now();
    let buttons = [];
    while (Date.now() - start < 11000) {
      await checkpoint(id);
      buttons = revealCourseOptions(name, input);
      const signature = buttons.map(b => norm(courseCardFor(b, name)?.textContent ||
        b.closest('tr,[role="row"],li')?.textContent || b.parentElement?.parentElement?.textContent || b.textContent))
        .join('|') + `#${buttons.length}`;
      if (signature !== lastSignature) {
        lastSignature = signature;
        stableSince = Date.now();
      }
      if (Date.now() - stableSince >= 1050 && Date.now() - start >= 1250) break;
      await sleep(160);
    }
    buttons = revealCourseOptions(name, input);
    if (buttons.length >= 1) {
      // Always choose the FIRST search result in document order, even when
      // the search yields 2, 3 or more courses. Hover price/card as before.
      const btn = buttons[0];
      const card = courseCardFor(btn, name);
      if (card) hoverLikeMouse(card);
      state.existing = card ? courseStudentCounter(card) : null; save();
      await delay(180, id);
      const liveButton = courseSelectButtons().find(b => b === btn || (card && card.contains(b)));
      if (!liveButton || !visible(liveButton)) throw new Error('Кнопка Select не появилась после наведения на цену.');
      click(liveButton, 'Select');
      const ready = await waitFor(() => dataButton('add-students', 'button'), id, 9500);
      if (!ready) throw new Error('Нажата Select, но кнопка Add Students не появилась. Проверьте выбор курса.');
      log(`Найдено курсов: ${buttons.length}. Автоматически выбран первый результат (наведение на цену → Select).`);
      await delay(400, id);
      return;
    }
    const why = 'Курсы не найдены (ни одной кнопки Select).';
    if (nonStop()) throw new Error('Курс не найден на сайте: поиск не вернул ни одной кнопки Select.');
    courseWasClicked = false;
    status('manual_course', `${why} Выберите курс вручную кнопкой Select.`);
    log(`Нужен ручной выбор курса: ${why}`);
    while (true) {
      if (isStopped(id)) throw new Error('STOP');
      if (courseWasClicked) {
        await sleep(500);
        const add = dataButton('add-students', 'button');
        if (add) {
          courseWasClicked = false;
          status('running');
          log('Курс выбран вручную, продолжаю.');
          return;
        }
      }
      await sleep(190);
    }
  }

  function labelForCheckbox(box) {
    if (!box) return null;
    const wrapping = box.closest('label');
    if (wrapping) return wrapping;
    if (box.id) return SA('label[for]').find(e => e.getAttribute('for') === box.id) || null;
    return null;
  }
  function usableCheckbox(box) {
    // Some Tutor LMS / React styles hide the native input but leave its label clickable.
    return box && box.isConnected && !box.disabled &&
      (visible(box) || visible(labelForCheckbox(box)));
  }
  function setCheckbox(box, checked, description) {
    if (!usableCheckbox(box)) throw new Error(`Не найдена доступная галочка: ${description}`);
    if (box.checked === checked) return;
    const label = labelForCheckbox(box);
    if (visible(box)) box.click();
    else if (visible(label)) label.click();
    if (box.isConnected && box.checked !== checked) {
      throw new Error(`Сайт не изменил галочку: ${description}`);
    }
  }
  function addStudentsDialog() {
    const add = SA('button[data-cy="add-students"][type="submit"]')
      .find(b => visible(b) && norm(b.textContent).includes('add'));
    if (!add) return null;
    const dialog = add.closest('[role="dialog"], [aria-modal="true"], .tutor-modal, .tutor-modal-container');
    if (dialog) return dialog;
    let p = add.parentElement;
    while (p && p !== document.body) {
      if (SA('input[type="checkbox"]', p).filter(usableCheckbox).length >= 2) return p;
      p = p.parentElement;
    }
    return null; // Do not search arbitrary checkboxes outside the Add Students popup.
  }
  function nameCheckbox(scope) {
    const boxes = SA('input[type="checkbox"]', scope).filter(usableCheckbox);
    return boxes.find(box => norm(box.getAttribute('label')) === 'name') ||
      boxes.find(box => norm(labelForCheckbox(box)?.textContent) === 'name' ||
        !!labelForCheckbox(box)?.querySelector('[title="Name"]')) || null;
  }
  function studentCheckBoxes(scope, includeDisabled = false) {
    const nameBox = nameCheckbox(scope);
    const shown = box => box.isConnected && (visible(box) || visible(labelForCheckbox(box)) || visible(box.closest('tr, [role="row"], [data-row-key]')));
    const boxes = SA('input[type="checkbox"]', scope).filter(box => {
      if (!(includeDisabled ? shown(box) : usableCheckbox(box)) || box === nameBox) return false;
      if (box.closest('thead, [role="columnheader"], header')) return false;
      const description = norm(box.getAttribute('aria-label') || box.getAttribute('label'));
      if (/^(name|select all|all|выбрать всех)$/.test(description)) return false;
      if (/^(name|select all|all)$/.test(norm(labelForCheckbox(box)?.textContent))) return false;
      return true;
    });
    // Prefer explicit data rows, excluding possible filter-checkbox controls.
    const inRows = boxes.filter(box => box.closest('tbody tr, [role="rowgroup"] [role="row"], [data-row-key]'));
    const chosen = inRows.length ? inRows : boxes;
    // One selection checkbox per student row.
    const rowSeen = new Set();
    return chosen.filter(box => {
      const row = box.closest('tr, [role="row"], [data-row-key]');
      if (row && rowSeen.has(row)) return false;
      if (row) rowSeen.add(row);
      return true;
    });
  }
  function studentKey(box) {
    const row = box.closest('tr, [role="row"], [data-row-key]') || box.parentElement?.parentElement;
    const rowID = row?.getAttribute('data-row-key') || row?.getAttribute('data-id') || '';
    const value = box.value && box.value !== 'on' ? box.value : '';
    const content = norm(row?.textContent);
    // A UUID checkbox id is the last resort when the row has no display label.
    return `${rowID}|${value}|${content || box.id || ''}`;
  }
  function reportedStudentCount(scope) {
    // Some implementations show a selection count in an Add button or badge.
    // We only use explicit 'selected' wording, never the number of search results.
    const near = SA('button, [role="status"], [data-cy]', scope)
      .map(e => (e.textContent || '').trim()).filter(s => s.length < 100);
    for (const t of near) {
      const m = t.match(/(?:^|\s)(\d{1,6})\s+(?:students?\s+)?selected\b|\bselected\s*[:(]?\s*(\d{1,6})\b/i);
      if (m) return Number(m[1] || m[2]);
    }
    return null;
  }
  function nextStudentPage(scope) {
    const options = SA('button, a', scope).filter(el => visible(el) &&
      !el.disabled && el.getAttribute('aria-disabled') !== 'true');
    // Точная стрелка вправо из окна Add Students (её CSS-класс может измениться).
    // Не путаем со стрелкой влево / закрытием модального окна.
    const exactRightArrow = el => !!el.querySelector(
      'svg path[d*="M15 30.5L25 20.5L15 10.5"]');
    return options.find(exactRightArrow) || options.find(el => {
      const text = norm(el.textContent);
      const aria = norm(el.getAttribute('aria-label') || el.getAttribute('title'));
      const cy = norm(el.getAttribute('data-cy'));
      return /^(next|next page|следующая|далее|›|»|→)$/.test(text) ||
        /^(next|next page|следующая страница)$/.test(aria) ||
        /^(next-page|pagination-next)$/.test(cy);
    }) || null;
  }
  // Для выбора студентов ориентируемся на отдельные чекбоксы в видимых строках,
  // а не на состояние одного общего чекбокса, которое может быть промежуточным.
  // Подпись страницы по всем строкам, включая недоступные: так видно, что страница сменилась,
  // даже если на ней нет ни одного студента, которого можно выбрать.
  function pageSignature(scope) {
    return studentCheckBoxes(scope, true).map(studentKey).join('|');
  }
  // Страница со смешанным состоянием (часть уже отмечена или недоступна): отмечаем по одному, без Name.
  async function chooseIndividually(scope, chosenKeys, id) {
    for (const key of chosenKeys) {
      await checkpoint(id);
      const live = pageSelection(addStudentsDialog() || scope);
      const index = live.keys.indexOf(key);
      if (index < 0) throw new Error('Студент исчез из списка до выбора.');
      setCheckbox(live.rows[index], true, `выбрать студента ${key.slice(0,40)}`);
      await delay(70, id);
    }
    const verified = pageSelection(addStudentsDialog() || scope);
    for (const key of chosenKeys) {
      const index = verified.keys.indexOf(key);
      if (index < 0 || !verified.rows[index].checked) throw new Error('Состояние галочек после выбора не совпадает с планом.');
    }
  }
  function pageSelection(scope) {
    const rows = studentCheckBoxes(scope);
    const keys = rows.map(studentKey);
    if (new Set(keys).size !== keys.length) {
      throw new Error('На странице найдены повторяющиеся идентификаторы студентов — автоматический выбор остановлен.');
    }
    return { rows, keys };
  }
  async function choosePageStudents(scope, chosenKeys, id) {
    let header = nameCheckbox(scope);
    if (!header) throw new Error('Не найдена галочка «Name» в окне Add Students.');
    const {rows, keys} = pageSelection(scope);
    if (!rows.length) throw new Error('На странице нет галочек отдельных студентов.');
    if (rows.some(box => box.checked)) {
      throw new Error('На новой странице уже есть отмеченные студенты. Нужно проверить, не выбирает ли «Name» сразу весь список.');
    }
    // По запросу оператора кликаем Name, чтобы выбрать текущие 10 строк одним действием.
    setCheckbox(header, true, 'Name: выбрать студентов на этой странице');
    await delay(220, id);
    scope = addStudentsDialog() || scope;
    const afterAll = pageSelection(scope);
    if (afterAll.keys.join('|') !== keys.join('|')) {
      throw new Error('Список студентов изменился после клика Name — остановлено.');
    }
    if (afterAll.rows.some(box => !box.checked)) {
      throw new Error('Name не выбрала все видимые строки; возможно, сайт изменил механизм массового выбора.');
    }
    // Последняя страница: снимаем лишние галочки, чтобы итог был ровно равен цели.
    for (const key of afterAll.keys) {
      await checkpoint(id);
      if (!chosenKeys.has(key)) {
        // React может перерисовать checkbox после каждого клика; берём актуальную строку.
        const live = pageSelection(addStudentsDialog() || scope);
        const index = live.keys.indexOf(key);
        if (index < 0) throw new Error('Студент исчез из списка до снятия галочки.');
        setCheckbox(live.rows[index], false, `снять лишнего студента ${key.slice(0,40)}`);
        await delay(55, id);
      }
    }
    scope = addStudentsDialog() || scope;
    const verified = pageSelection(scope);
    if (verified.keys.join('|') !== keys.join('|')) {
      throw new Error('Список студентов изменился при уточнении выбора.');
    }
    for (let i = 0; i < verified.rows.length; i++) {
      if (verified.rows[i].checked !== chosenKeys.has(verified.keys[i])) {
        throw new Error('Состояние галочек после выбора не совпадает с планом.');
      }
    }
    return chosenKeys.size;
  }
  async function selectStudents(id) {
    state.phase = 'student_dialog'; save();
    const opener = await waitFor(() => dataButton('add-students', 'button'), id, 14000);
    if (!opener) throw new Error('Не найдена кнопка Add Students.');
    // Если на карточке поиска счётчика не было, берём единственный счётчик выбранного курса в форме.
    if (state.existing == null) { state.existing = courseStudentCounter(document, true); save(); }
    // Даём окну выбора курса полностью закрыться: клик во время анимации сайт может проигнорировать.
    await delay(500, id);
    click(opener, 'Add Students');
    let scope = await waitFor(addStudentsDialog, id, 12000);
    if (!scope) {
      const again = dataButton('add-students', 'button');
      if (again && reallyShown(again)) {
        log('Окно выбора студентов не открылось — нажимаю Add Students ещё раз.');
        click(again, 'Add Students (повтор)');
        scope = await waitFor(addStudentsDialog, id, 20000);
      }
    }
    if (!scope) {
      // Подробности для диагностики: что есть на странице в момент ошибки.
      const submits = SA('button[data-cy="add-students"][type="submit"]');
      const diag = [`кнопок Add в окне: ${submits.length} (видимых ${submits.filter(visible).length})`,
        `галочек на странице: ${SA('input[type="checkbox"]').length}`,
        `открытых окон сайта: ${SA('[role="dialog"], [aria-modal="true"]').filter(visible).length}`,
        document.hidden ? 'вкладка в фоне/свёрнута' : 'вкладка видима', document.hasFocus() ? 'окно в фокусе' : 'окно без фокуса'];
      throw new Error('Не открылось окно выбора студентов. ' + diag.join(', '));
    }
    state.phase = 'select_students';
    const goal = rand(range.min, range.max);
    state.target = goal;
    if (range.useCounter) {
      if (state.existing == null) log(`Счётчик студентов курса не найден — добавляю ${goal} без учёта текущих.`);
      else state.target = goal - state.existing;
    }
    state.selected = 0; save(); render();
    log(`Цель для курса: ${goal} студентов (диапазон ${range.min}–${range.max})${range.useCounter && state.existing != null ? `, уже на курсе ${state.existing} → добавить ${Math.max(0, state.target)}` : ''}.`);
    if (state.target <= 0) return 'enough';
    const selectedKeys = new Set();
    let pages = 0, skippedPages = 0;
    while (selectedKeys.size < state.target) {
      await checkpoint(id);
      scope = addStudentsDialog() || scope;
      const {rows, keys} = pageSelection(scope);
      const allCount = studentCheckBoxes(scope, true).length;
      if (!allCount) throw new Error('Не найдены строки студентов — нужен HTML таблицы выбора.');
      // Доступны только незанятые строки: не отмеченные ранее и не выбранные на прошлых страницах.
      const avail = keys.filter((key, i) => !rows[i].checked && !selectedKeys.has(key));
      const remaining = state.target - selectedKeys.size;
      if (avail.length) {
        const count = Math.min(remaining, avail.length);
        const chosen = new Set(shuffle(avail).slice(0, count));
        const clean = avail.length === allCount;
        if (clean) await choosePageStudents(scope, chosen, id);
        else await chooseIndividually(scope, chosen, id);
        for (const key of chosen) selectedKeys.add(key);
        state.selected = selectedKeys.size; save(); render();
        log(`Страница ${pages+1}: ${clean ? 'Name → ' : 'по одному → '}${count} студентов; всего ${state.selected}/${state.target}.`);
      } else {
        skippedPages++;
        log(`Страница ${pages+1}: все студенты уже выбраны или недоступны — пропускаю.`);
      }
      if (selectedKeys.size === state.target) break;
      if (++pages >= 80) throw new Error(`Лимит: 80 страниц студентов (пропущено ${skippedPages}). Выбрано ${state.selected}/${state.target}.`);
      const next = nextStudentPage(scope);
      const before = pageSignature(scope);
      if (!next) {
        if (nonStop()) throw new Error(`Выбрано ${state.selected}/${state.target}: не найдена стрелка следующей страницы студентов (студентов на сайте меньше, чем нужно?).`);
        status('manual_students', `Выбрано ${state.selected}/${state.target}. Не найдена стрелка вправо. Перейдите на следующую страницу студентов вручную и нажмите «Продолжить».`);
        log('Не нашёл стрелку вправо; ожидаю ручного перехода.');
        while (state.status === 'manual_students') {
          if (isStopped(id)) throw new Error('STOP');
          await sleep(250);
        }
        if (before === pageSignature(addStudentsDialog() || scope)) throw new Error('Страница студентов после ручного перехода не изменилась.');
        continue;
      }
      click(next, 'Стрелка вправо — следующие студенты');
      const changed = await waitFor(() => {
        const after = pageSignature(addStudentsDialog() || scope);
        return after && after !== before;
      }, id, 12000);
      if (!changed) throw new Error('После нажатия стрелки вправо страница студентов не сменилась (возможно, это последняя страница).');
      await delay(200, id);
    }
    if (state.selected !== state.target) throw new Error('Количество выбранных студентов не совпало с целевым.');
    const report = reportedStudentCount(addStudentsDialog() || scope);
    if (report != null && report !== state.target) {
      throw new Error(`Сайт показывает ${report} студентов вместо ${state.target}; Add заблокирована.`);
    }
    log(`Все страницы обработаны; выбрано ${state.target} студентов.`);
    const add = SA('button[data-cy="add-students"][type="submit"]')
      .find(b => visible(b) && !b.disabled && norm(b.textContent).includes('add'));
    if (!add) throw new Error('Не найдена кнопка Add.');
    const dialog = addStudentsDialog();
    click(add, 'Add');
    // Окно считается закрытым, если кнопка Add пропала или стала невидимой с учётом родителей
    // (модальное окно часто гаснет через opacity/aria-hidden и остаётся в DOM), либо уже появилась Enroll Now.
    const isClosed = () => !add.isConnected || !reallyShown(add) || (dialog && (!dialog.isConnected || !reallyShown(dialog))) ||
      (!addStudentsDialog() && !!dataButton('enroll-now'));
    let closed = await waitFor(isClosed, id, 8000);
    if (!closed && reallyShown(add) && !add.disabled) {
      // Сайт иногда не реагирует на первый клик, пока обрабатывает выбор: один повтор безопасен, Enroll Now ещё не нажата.
      log('Окно Add Students не закрылось — нажимаю Add ещё раз.');
      click(add, 'Add (повтор)');
      closed = await waitFor(isClosed, id, 14000);
    }
    if (!closed) {
      const text = norm(dialog?.textContent || '').slice(0, 160);
      throw new Error('Окно Add Students не закрылось; Enroll Now не нажата.' + (text ? ` Текст окна: ${text}` : ''));
    }
    log('Add нажата — список студентов подготовлен.');
    // В некоторых версиях Tutor LMS появляется промежуточное окно Okay уже после Add.
    // Не подтверждаем сообщения об ошибке.
    const addOkay = okayButton();
    if (addOkay) {
      const m = dialogTextForOkay(addOkay);
      if (isFailureText(m)) throw new Error(`После Add появилась ошибка: ${m.slice(0,220)}`);
      click(addOkay, 'Okay после Add');
      await delay(300, id);
      log('Закрыто промежуточное окно Okay после Add.');
    }
  }
  function isFailureText(text) {
    return /\b(error|failed|failure|unsuccessful|not enrolled|cannot enroll|could not|ошибка|не удалось|не зачислен)\b/i.test(text || '');
  }
  function okayButton() {
    return SA('button[type="button"], button:not([type])').find(b =>
      visible(b) && !ui.root?.contains(b) && !b.disabled && norm(b.textContent) === 'okay');
  }
  function dialogTextForOkay(btn) {
    if (!btn) return '';
    const scope = btn.closest('[role="dialog"], [aria-modal="true"], .tutor-modal, [class*="modal"], [class*="dialog"]');
    return norm((scope || btn.parentElement?.parentElement || btn).textContent).slice(0,2000);
  }
  function successMessage() {
    const alerts = SA('[role="alert"], [role="status"], [class*="toast"], [class*="notice"], [class*="success"], [class*="notification"]')
      .filter(el => visible(el) && !ui.root?.contains(el));
    for (const el of alerts) {
      const t = norm(el.textContent);
      if (isFailureText(t)) return {failed: true, text: t};
      if (/\b(successfully enrolled|enrolled successfully|enrollment successful|successfully added|success|успешно зачислен|зачисление успешно)\b/i.test(t)) {
        if (/\b(0 successful|0 enrolled|zero students)\b/.test(t)) return {failed:true,text:t};
        return {ok:true,text:t};
      }
    }
    return null;
  }
  async function submitEnrollment(id) {
    if (state.test) {
      state.phase = 'test_done';
      status('test_done', `Тест завершён: курс найден, ${state.selected} студентов подготовлено, Add нажата. Enroll Now НЕ нажималась.`);
      log('ТЕСТ: остановлено перед Enroll Now. Зачисления НЕ отправлялись.');
      return false;
    }
    const enroll = await waitFor(() => dataButton('enroll-now'), id, 14000);
    if (!enroll) throw new Error('Не найдена активная кнопка Enroll Now.');
    const previousOkay = okayButton();
    state.phase = 'submitted'; save();
    log('Нажимаю Enroll Now; жду подтверждение сайта и кнопку Okay.');
    click(enroll, 'Enroll Now');
    const outcome = await waitFor(() => {
      const msg = successMessage();
      if (msg?.failed) return msg;
      const okay = okayButton();
      if (okay && okay !== previousOkay) {
        const dialogText = dialogTextForOkay(okay);
        if (isFailureText(dialogText)) return {failed:true,text:dialogText};
        // Окно Okay появилось именно ПОСЛЕ отправки Enroll Now.
        // Это ожидаемое подтверждение сайта. Обрабатываем его автоматически.
        return {ok:true,okay,text:dialogText || 'Confirmation Okay'};
      }
      return msg?.ok ? msg : null;
    }, id, 19000);
    if (outcome?.failed) {
      return uncertain(`После Enroll Now сайт сообщил об ошибке: ${outcome.text.slice(0,230)}. Проверьте вручную.`);
    }
    if (!outcome?.ok) {
      return uncertain('Не найдено подтверждение после Enroll Now. Проверьте зачисление вручную, чтобы не создать дубль.');
    }
    const okay = outcome.okay || await waitFor(() => {
      const found = okayButton();
      return found && found !== previousOkay ? found : null;
    }, id, 3300);
    if (okay) {
      const msg = dialogTextForOkay(okay);
      if (isFailureText(msg)) {
        return uncertain(`Окно Okay содержит ошибку: ${msg.slice(0,230)}`);
      }
      // Save a durable success marker BEFORE clicking Okay: the click may navigate immediately.
      // The next page must advance the index instead of repeating this enrollment.
      state.phase = 'confirmed_success'; save();
      click(okay, 'Okay после зачисления');
      log('После Enroll Now автоматически нажата кнопка Okay.');
      await delay(450, id);
    } else {
      state.phase = 'confirmed_success'; save();
      log('Получено отдельное сообщение об успехе, но кнопка Okay не появилась.');
    }
    log(`Зачисление подтверждено: ${String(outcome.text || '').slice(0,130)}`);
    return true;
  }
  function findEnrollStudentsLink() {
    const links = SA('a[href]').filter(a => visible(a) && !ui.root?.contains(a));
    return links.find(a => {
      try {
        const url = new URL(a.href, location.href);
        return url.origin === location.origin && url.pathname.endsWith('/wp-admin/admin.php') &&
          url.searchParams.get('page') === 'enrollments' &&
          url.searchParams.get('action') === 'add_new' &&
          norm(a.textContent) === 'enroll students';
      } catch { return false; }
    }) || null;
  }
  async function openNextEnrollment() {
    if (state.status !== 'running') return;
    const until = Date.now() + 8000;
    while (Date.now() < until) {
      if (state.status !== 'running') return;
      const link = findEnrollStudentsLink();
      if (link) {
        log('Нажимаю Enroll Students для следующего курса.');
        click(link, 'Enroll Students');
        return; // Новая страница восстановит список из sessionStorage.
      }
      await sleep(250);
    }
    // Резервный вариант для темы Tutor LMS, в которой ссылка отсутствует.
    log('Ссылка Enroll Students на странице не появилась; открываю ту же форму по её адресу.');
    location.assign(BASE);
  }
  function completeAndNext(manual = false, enough = false) {
    const title = current();
    if (!title) return;
    if(!Unified.tryClaimEnrollment())return;
    state.done.push({title, count:state.selected, existing:state.existing, enough, time:new Date().toISOString(), manual});
    state.errStreak = 0;
    state.existing = null;
    state.index++;
    state.phase = 'idle'; state.target = 0; state.selected = 0;
    state.manualReason = ''; state.status = state.index < state.titles.length ? 'running' : 'done';
    save(); render();
    log(`Готово: ${title}. Обработано ${state.index} из ${state.titles.length}.`);
    if (state.status === 'running') void openNextEnrollment();
  }
  async function run() {
    if (active || state.status !== 'running') return;
    if (state.index >= state.titles.length) { status('done', 'Все курсы обработаны.'); return; }
    if (!isAddNew()) { await openNextEnrollment(); return; }
    const id = ++jobId;
    active = true;
    try {
      log(`${state.test ? 'ТЕСТ' : 'Работа'}: ${state.index + 1}/${state.titles.length} — ${current()}`);
      await searchCourse(current(), id);
      await checkpoint(id);
      if (await selectStudents(id) === 'enough') {
        if (state.test) { status('test_done', `Тест: на курсе уже ${state.existing} студентов — это не меньше цели, зачислять не нужно.`); return; }
        log(`На курсе уже ${state.existing} студентов — зачисление не нужно, перехожу к следующему.`);
        completeAndNext(false, true); return;
      }
      await checkpoint(id);
      const ok = await submitEnrollment(id);
      if (ok) completeAndNext();
    } catch (e) {
      if (e.message !== 'STOP') {
        // After an irreversible submission, never retry automatically.
        if (nonStop()) failCourse(e.message, state.phase === 'submitted' ? 'check' : 'error');
        else {
          status(state.phase === 'submitted' ? 'needs_confirmation' : 'paused', e.message);
          log(`Остановка: ${e.message}`);
        }
      }
    } finally {
      active = false; save(); render();
    }
  }
  function start(test = false) {
    if (active || !state.titles.length) { log('Сначала загрузите Excel и выберите названия курсов.'); return; }
    if (['submitted','confirmed_success'].includes(state.phase) || state.status === 'needs_confirmation') {
      status('needs_confirmation', 'Проверьте результат предыдущего зачисления и подтвердите успех перед продолжением.');
      log('Нужно проверить отправленное зачисление, чтобы не создать дубли.'); return;
    }
    if (!test && range.threads > 1 && !state.thread) {
      const rest = state.titles.slice(state.index), n = Math.min(range.threads, rest.length);
      if (n > 1) {
        if (!confirm(`Разделить ${rest.length} курсов на ${n} окна? Это окно возьмёт свою часть, остальные окна откроются кнопками на вкладке «Потоки».`)) return;
        const run = { id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6), n, titles: rest, fileName: state.fileName, created: Date.now() };
        GM_setValue(RUN_KEY, run);
        const keepLog = state.log;
        state = Object.assign(initial(), { titles: shareOf(rest, 1, n), fileName: state.fileName, log: keepLog, thread: { run: run.id, k: 1, n } });
        log(`Список разделён на ${n} окна: в этом окне ${state.titles.length} курсов.`);
      }
    }
    if(!Unified.tryClaimEnrollment())return;
    // Always reload the clean add-new form before Start/Test.
    state.test = test;
    state.phase = 'idle'; state.target = 0; state.selected = 0; state.existing = null;
    state.manualReason = ''; status('running');
    // A test leaves the form staged. Always open a clean form when starting again.
    location.assign(BASE);
  }
  function resume() {
    if(['submitted','confirmed_success'].includes(state.phase)){
      status('needs_confirmation','Проверьте результат предыдущего зачисления. Повторная отправка заблокирована.');return;
    }
    if (state.status === 'needs_confirmation') return;
    if (state.status === 'manual_students') {
      if(!Unified.tryClaimEnrollment())return;
      status('running'); return;
    }
    if (state.status === 'manual_course') {
      log('Выберите конкретный курс кнопкой Select в окне поиска.'); return;
    }
    if (state.status !== 'paused') return;
    if(!Unified.tryClaimEnrollment())return;
    state.errStreak = 0;
    if (active) status('running');
    else {
      // A paused interrupted operation is restarted on a clean form.
      state.phase = 'idle'; status('running'); location.assign(BASE);
    }
  }
  function stop() {
    jobId++;
    status('stopped', 'Остановлено оператором. Результаты предыдущих курсов сохранены в этой вкладке.');
    log('STOP: новые клики не выполняются.');
  }
  function reset() {
    if (!confirm('Сбросить список курсов, прогресс и журнал в этой вкладке?')) return;
    jobId++;
    state = initial(); workbook = null; save(); render();
    ui.file.value = ''; ui.filename.textContent = ''; ui.sheets.innerHTML = '<option value="0">Лист 1</option>';
    tab('import');
    log('Список и прогресс очищены.');
  }
  async function onFile(file) {
    if (!file) return;
    try {
      if (!/\.(xlsx|xls|csv)$/i.test(file.name)) throw new Error('Поддерживаются .xlsx, .xls и .csv.');
      if (typeof XLSX === 'undefined') throw new Error('Библиотека Excel (SheetJS) не загрузилась. Проверьте интернет и Tampermonkey.');
      const w = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false });
      if (!w.SheetNames.length) throw new Error('В Excel нет листов.');
      workbook = w;
      ui.sheets.innerHTML = '';
      w.SheetNames.forEach((name, i) => {
        const op = document.createElement('option'); op.value = String(i); op.textContent = `${i + 1}. ${name}`;
        ui.sheets.append(op);
      });
      state.fileName = file.name;
      ui.filename.textContent = file.name;
      buildTitles();
    } catch (e) { log(`Ошибка загрузки: ${e.message}`); Unified.error('Enrollments: ' + e.message); }
  }
  function columnToNumber(col) {
    const raw = String(col || '').trim().toUpperCase();
    if (/^[1-9]\d*$/.test(raw)) return Number(raw);
    if (!/^[A-Z]{1,3}$/.test(raw)) throw new Error('Укажите столбец: A, B, C ... либо номер.');
    let n = 0;
    for (const c of raw) n = n * 26 + (c.charCodeAt(0) - 64);
    return n;
  }
  function buildTitles() {
    if (!workbook) return;
    if (active || state.status === 'running') { log('Приостановите работу, прежде чем менять Excel.'); return; }
    try {
      const sheet = workbook.Sheets[workbook.SheetNames[Number(ui.sheets.value)]];
      if (!sheet) throw new Error('Лист не найден.');
      const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false, blankrows: true });
      const col = columnToNumber(ui.column.value);
      const first = Math.max(1, Number(ui.firstRow.value) || 1);
      const names = [];
      const seen = new Set();
      let repeated = 0;
      for (let r = first; r <= data.length; r++) {
        const title = String(data[r - 1]?.[col - 1] ?? '').trim();
        if (!title) continue;
        if (r === first && /^(course title|course name|title|название курса|курс|название)$/i.test(title)) continue;
        if (ui.dedup.checked && seen.has(norm(title))) { repeated++; continue; }
        seen.add(norm(title)); names.push(title);
      }
      if (!names.length) throw new Error('В этом столбце не найдено названий курсов.');
      jobId++;
      state.titles = names;
      state.index = 0; state.done = []; state.errors = []; state.thread = null;
      state.status = 'idle'; state.phase = 'idle'; state.test = false;
      state.target = 0; state.selected = 0;
      state.manualReason = '';
      log(`Загружено курсов: ${names.length}${repeated ? ` (пропущено дублей: ${repeated})` : ''}.`);
      tab('list');
    } catch (e) { log(`Ошибка списка: ${e.message}`); }
  }
  const STATUS_LABEL = { idle:'Готов к старту', running:'Выполняется', paused:'Пауза',
    manual_course:'Нужен выбор курса', manual_students:'Нужна смена страницы',
    needs_confirmation:'Проверьте зачисление', test_done:'Тест завершён',
    done:'Все курсы обработаны', stopped:'Остановлено' };
  const escHTML = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  let activeTab = 'import';
  function tab(name) {
    activeTab = name;
    for (const n of ['import','list','errors','threads','log','help']) ui[n].classList.toggle('hidden', n !== name);
    SA('[data-etab]', ui.root).forEach(b => b.classList.toggle('on', b.dataset.etab === name));
    render();
  }
  function rowStatus(i) {
    const d = state.done[i];
    if (d?.skipped) return ['skipped', 'Пропущен'];
    if (d?.error) return ['error', d.kind === 'check' ? 'Проверить' : 'Ошибка'];
    if (d?.enough) return ['done', `Уже ${d.existing} студ. — не нужно`];
    if (d) return ['done', (d.manual ? 'Подтверждён вручную' : 'Готово') + (d.count ? ` · +${d.count} студ.` : '') + (d.existing != null ? ` (было ${d.existing})` : '')];
    if (i === state.index && !['idle','done'].includes(state.status)) return [state.status === 'running' ? 'filling' : 'review', STATUS_LABEL[state.status] || state.status];
    return ['', 'В очереди'];
  }
  function renderErrors(errs) {
    SA('[data-etab="errors"]', ui.root)[0].textContent = `Ошибки (${errs.length})`;
    ui.errRows.innerHTML = errs.length ? `<table><thead><tr><th style="width:36px">#</th><th>Курс</th><th>Ошибка</th><th style="width:90px">Тип</th></tr></thead><tbody>${
      errs.map((e, i) => `<tr><td>${i + 1}</td><td><span class="title" title="${escHTML(e.title)}">${escHTML(e.title)}</span><small>${e.k ? 'окно ' + e.k + ' · ' : ''}${escHTML(new Date(e.time).toLocaleString('ru-RU'))}</small></td><td><small style="color:#a13e2e;font-size:11px">${escHTML(e.error)}</small></td><td><span class="badge ${e.kind === 'check' ? 'review' : 'error'}">${e.kind === 'check' ? 'Проверить' : 'Ошибка'}</span></td></tr>`).join('')
    }</tbody></table>` : '<div class="empty"><b>Ошибок нет</b>Курсы с ошибками появятся здесь, работа при этом не останавливается.</div>';
  }
  function renderThreads() {
    const btn = SA('[data-etab="threads"]', ui.root)[0];
    btn.classList.toggle('hidden', !state.thread);
    if (!state.thread) { if (activeTab === 'threads') { activeTab = 'list'; } return; }
    const rows = threadRows();
    btn.textContent = `Потоки (${state.thread.n})`;
    ui.threadRows.innerHTML = `<table><thead><tr><th style="width:60px">Окно</th><th>Прогресс</th><th>Сейчас</th><th style="width:130px"></th></tr></thead><tbody>${
      rows.map(r => `<tr class="${r.k === state.thread.k ? 'currentrow' : ''}"><td>${r.k}${r.k === state.thread.k ? '<small>это окно</small>' : ''}</td><td>${r.missing ? '<small>не открыто</small>' :
        `<span class="ok">${r.done}</span> готово · ${Math.max(0, r.total - r.index)} осталось${r.errors?.length ? ` · <span style="color:#b04439">${r.errors.length} ошиб.</span>` : ''}<small>${escHTML(STATUS_LABEL[r.status] || r.status)}${r.updated && Date.now() - r.updated > 90000 && r.status === 'running' ? ' · нет обновлений больше 1,5 мин' : ''}</small>`}</td><td><span class="title">${escHTML(r.current || '—')}</span></td><td>${r.k === state.thread.k ? '' : `<button data-open-thread="${r.k}">${r.missing ? 'Открыть окно' : 'Открыть снова'}</button>`}</td></tr>`).join('')
    }</tbody></table>`;
  }
  function downloadErrors() {
    const errs = allErrors();
    if (!errs.length) { Unified.error('Enrollments: ошибок нет.'); return; }
    if (typeof XLSX === 'undefined') { Unified.error('Не загрузилась библиотека Excel.'); return; }
    const ws = XLSX.utils.aoa_to_sheet([['Course Title', 'Ошибка', 'Тип', 'Окно', 'Время'],
      ...errs.map(e => [e.title, e.error, e.kind === 'check' ? 'Проверить' : 'Ошибка', e.k || '', new Date(e.time).toLocaleString('ru-RU')])]);
    ws['!cols'] = [{wch:45}, {wch:80}, {wch:12}, {wch:7}, {wch:20}];
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Ошибки');
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const url = URL.createObjectURL(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a'); a.href = url; a.download = location.hostname + '-enrollments-errors.xlsx';
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
  function requeueErrors() {
    if (active || ['running','manual_course','manual_students'].includes(state.status)) { Unified.error('Enrollments: сначала остановите работу.'); return; }
    const titles = [...new Set(allErrors().filter(e => e.kind !== 'check').map(e => e.title))];
    const checks = allErrors().filter(e => e.kind === 'check').length;
    if (!titles.length) { Unified.error('Enrollments: нет ошибок, которые можно повторить' + (checks ? ' (курсы «Проверить» нужно сначала проверить вручную).' : '.')); return; }
    if (!confirm(`Заменить текущий список на ${titles.length} курсов с ошибками?${checks ? ` Курсы «Проверить» (${checks}) не добавляются: по ним Enroll Now уже нажималась.` : ''}`)) return;
    jobId++;
    const keepLog = state.log;
    state = Object.assign(initial(), { titles, fileName: 'повтор ошибок', log: keepLog });
    log(`В список возвращено курсов с ошибками: ${titles.length}.`);
    tab('list');
  }
  function render() {
    if (!ui.root) return;
    const total = state.titles.length;
    const done = state.done.filter(d => !d.skipped && !d.error).length, skipped = state.done.filter(d => d.skipped).length;
    const errs = allErrors();
    ui.total.textContent = total; ui.done.textContent = done;
    ui.left.textContent = Math.max(0, total - state.index); ui.skipped.textContent = `${errs.length} / ${skipped}`;
    renderErrors(errs); renderThreads();
    ui.bar.style.width = (total ? 100 * state.index / total : 0) + '%';
    const running = active || state.status === 'running';
    ui.dot.classList.toggle('run', running);
    ui.current.textContent = !total ? 'Загрузите Excel со списком курсов' :
      `${STATUS_LABEL[state.status] || state.status}${current() ? ' · ' + current() : ''}${state.target ? ` · студентов ${state.selected}/${state.target}` : ''}`;
    ui.reason.textContent = state.manualReason || '';
    ui.reason.classList.toggle('hidden', !state.manualReason);
    ui.preview.textContent = total ?
      `Файл: ${state.fileName || 'сохранённый список'} · курсов: ${total}. Первые: ${state.titles.slice(0, 3).join(' | ')}` :
      'Названия курсов — по одному в строке, в одном столбце.';
    const logs = state.log.slice().reverse();
    ui.logs.innerHTML = logs.length ? logs.map(l => {
      const m = /^\[([^\]]+)\]\s*(.*)$/s.exec(l) || [, '', l];
      const cls = /ошибк|остановк|stop|не найден|проверьте/i.test(m[2]) ? 'error' : /готово|успешно|загружено/i.test(m[2]) ? 'ok' : '';
      return `<div class="logline ${cls}"><time>${escHTML(m[1])}</time><span></span><div>${escHTML(m[2])}</div></div>`;
    }).join('') : '<div class="empty"><b>Журнал пуст</b>События появятся после загрузки файла и запуска.</div>';
    ui.rows.innerHTML = total ? `<table><thead><tr><th style="width:44px">#</th><th>Курс</th><th style="width:170px">Статус</th></tr></thead><tbody>${
      state.titles.map((t, i) => { const [cls, label] = rowStatus(i);
        return `<tr class="${i === state.index && state.status !== 'done' ? 'currentrow' : ''}"><td>${i + 1}</td><td><span class="title" title="${escHTML(t)}">${escHTML(t)}</span></td><td><span class="badge ${cls}">${escHTML(label)}</span></td></tr>`; }).join('')
    }</tbody></table>` : '<div class="empty"><b>Список пуст</b>Загрузите Excel на вкладке «Импорт Excel».</div>';
    SA('[data-etab="list"]', ui.root)[0].textContent = `Список курсов (${total})`;
    ui.start.textContent = state.index > 0 && state.index < total ? '▶ Продолжить список' : '▶ Старт';
    ui.start.disabled = !isEnrollPage || active || !total || state.index >= total || state.status === 'running' || state.status === 'needs_confirmation';
    ui.test.disabled = ui.start.disabled;
    ui.pause.textContent = state.status === 'paused' || state.status === 'manual_students' ? '▶ Продолжить' : 'Ⅱ Пауза';
    ui.pause.disabled = !isEnrollPage || !['running','paused','manual_students'].includes(state.status);
    ui.stop.disabled = !['running','paused','manual_course','manual_students'].includes(state.status);
    ui.confirm.classList.toggle('hidden', state.status !== 'needs_confirmation');
    ui.skip.classList.toggle('hidden', !isEnrollPage || !current() || !['paused','manual_course','manual_students','stopped','test_done'].includes(state.status));
    ui.read.disabled = running; ui.reset.disabled = running;
  }
  function buildPanel() {
    const style = document.createElement('style');
    // Тот же стиль, что у вкладки курсов (Unified.css), плюс встроенный режим без своей шапки.
    style.textContent = (Unified.css || '') + `
      .panel{position:relative;inset:auto;width:100%;height:100%;max-width:none;max-height:none;resize:none;border:0;border-radius:0;box-shadow:none;flex:1;min-height:0}
      :host{display:flex;flex:1;min-height:0}.reason{margin:0 16px 10px;white-space:pre-wrap}.view .notice a,.view a{color:#2b63d4}
      .mapping input[type=text]{width:90px}.drop .name{display:block;margin-top:5px;color:#31435c;font-weight:600}
      .logline{grid-template-columns:70px 0 1fr}.help code{background:#f5f7fb;padding:1px 5px;border-radius:5px}
      .help table{margin:6px 0 10px}.help td,.help th{border:1px solid #e4eaf2;padding:5px 8px}`;
    Unified.enrollRoot.append(style);
    const root = document.createElement('section');
    root.className = 'panel';
    const page = location.origin + '/wp-admin/admin.php?page=enrollments';
    root.innerHTML = `<div class="body">
      ${isEnrollPage ? '' : `<div class="notice" style="margin:12px 16px 0">Запуск работает только на странице Tutor LMS → Enrollments. Файл можно загрузить уже здесь, список сохранится в этой вкладке. <a href="${escHTML(page)}" id="e-open">Открыть страницу Enrollments →</a></div>`}
      <div class="stats"><div class="card"><b id="e-total">0</b><span>Курсов в списке</span></div><div class="card done"><b id="e-done">0</b><span>Зачислено</span></div><div class="card"><b id="e-left">0</b><span>Осталось</span></div><div class="card bad"><b id="e-skipped">0</b><span>Ошибки / пропущено</span></div></div>
      <div class="progress"><i id="e-bar"></i></div><div class="current"><i class="dot" id="e-dot"></i><span id="e-current"></span></div>
      <div class="notice reason hidden" id="e-reason"></div>
      <div class="actions"><button class="primary" id="e-start">▶ Старт</button><button id="e-test" title="Один курс без нажатия Enroll Now">🧪 Тест (1 курс)</button><button id="e-pause">Ⅱ Пауза</button><button class="danger" id="e-stop">■ Стоп</button><button class="primary hidden" id="e-confirm">✓ Проверил, зачислено → далее</button><button class="hidden" id="e-skip">Пропустить курс</button></div>
      <nav class="tabs"><button data-etab="import" class="on">Импорт Excel</button><button data-etab="list">Список курсов</button><button data-etab="errors">Ошибки</button><button data-etab="threads" class="hidden">Потоки</button><button data-etab="log">Журнал</button><button data-etab="help">Как работать</button></nav>
      <div class="view" id="e-import"><div class="tools"><button id="e-template">↓ Шаблон Excel</button><span style="flex:1"></span><button class="danger" id="e-reset">Очистить список и журнал</button></div>
        <div class="drop" id="e-drop"><label for="e-file">Выбрать Excel-файл</label><input id="e-file" type="file" accept=".xlsx,.xls,.csv" hidden><small>Или перетащите сюда · .xlsx / .xls / .csv</small><small class="name" id="e-filename"></small></div>
        <div class="mapping"><label>Лист</label><select id="e-sheet"><option value="0">Лист 1</option></select><label>Столбец</label><input type="text" id="e-column" value="A" title="Буква столбца (A, B, C…) или номер"><label>Начать со строки</label><input type="text" id="e-row" value="1" inputmode="numeric"></div>
        <label class="hint" style="display:block"><input type="checkbox" id="e-dedup" checked> Пропускать одинаковые названия</label>
        <div class="box"><b>Студентов на курс</b><small>Для каждого курса берётся случайное число из диапазона. Настройка сохраняется для этого сайта.</small>
          <div class="tools" style="align-items:center;margin:0"><span>от</span><input type="number" id="e-min" min="1" max="500" style="width:80px"><span>до</span><input type="number" id="e-max" min="1" max="500" style="width:80px"><span class="hint" id="e-range-msg" style="margin:0"></span></div>
          <label class="hint" style="display:block;margin-bottom:0"><input type="checkbox" id="e-counter"> Учитывать студентов, которые уже есть на курсе (счётчик с иконкой человека): добавлять только недостающих до выбранного числа</label></div>
        <div class="box"><b>Режим работы</b><small>Настройки сохраняются для этого сайта.</small>
          <label class="hint" style="display:block;margin:0 0 8px"><input type="checkbox" id="e-nonstop"> Не останавливаться на ошибках: курс с ошибкой записывается во вкладку «Ошибки», работа идёт дальше</label>
          <div class="tools" style="align-items:center;margin:0"><span>Окон (потоков)</span><select id="e-threads-n"><option value="1">1 — обычный режим</option><option value="2">2</option><option value="3">3</option><option value="4">4</option></select></div>
          <small style="margin:6px 0 0">При 2–4 окнах «Старт» делит список: это окно берёт свою часть, остальные открываются кнопками на вкладке «Потоки».</small></div>
        <div class="tools"><button class="primary" id="e-read">↻ Прочитать столбец</button></div>
        <p class="hint" id="e-preview"></p>
        <p class="hint">Нужен только один столбец с <b>точными названиями курсов</b>, как они написаны на сайте. Строка-заголовок «Course Title» / «Название курса» пропускается автоматически. Студентов в файл добавлять не нужно: скрипт сам выбирает их из списка сайта, количество задаётся диапазоном ниже.</p></div>
      <div class="view hidden" id="e-list"><div id="e-rows"></div></div>
      <div class="view hidden" id="e-errors"><div class="tools"><button id="e-err-dl">↓ Скачать ошибки (Excel)</button><button id="e-err-requeue">Вернуть ошибки в список</button></div><div id="e-err-rows"></div>
        <p class="hint">Курс с ошибкой не останавливает работу: он попадает сюда, а скрипт переходит к следующему (галочка «Не останавливаться на ошибках»). «Проверить» означает, что Enroll Now уже нажата, но ответ сайта непонятен: откройте курс и посмотрите, зачислены ли студенты, прежде чем запускать его снова. В файле Excel первый столбец Course Title, поэтому его можно сразу загрузить для повторной обработки.</p></div>
      <div class="view hidden" id="e-threads"><div id="e-thread-rows"></div>
        <p class="hint">Каждое окно ведёт свою часть списка и само переходит к следующему курсу. Держите окна открытыми и не сворачивайте их: в свёрнутом или фоновом окне браузер сильно замедляет таймеры, и поток почти останавливается. Удобнее всего расположить окна рядом. Не больше 3–4 окон: каждое создаёт нагрузку на сайт.</p></div>
      <div class="view hidden" id="e-log"><div id="e-logs"></div></div>
      <div class="view help hidden" id="e-help"><h3>Что делает скрипт</h3><p>Для каждого курса из Excel открывает форму Tutor LMS «Enroll Students», находит курс по названию, отмечает случайное количество студентов из заданного диапазона (по умолчанию 20–60) и нажимает Add → Enroll Now. Если включён учёт счётчика, из этого числа вычитаются студенты, которые уже есть на курсе; если их уже достаточно, курс пропускается. Страницы, где все студенты уже выбраны или недоступны, пропускаются автоматически. Затем подтверждает окно Okay и переходит к следующему курсу.</p>
        <h3>Какой файл нужен</h3><p>Excel (.xlsx, .xls) или .csv. Один лист, один столбец, одно название курса в строке:</p>
        <table><tr><th></th><th>A</th></tr><tr><td>1</td><td>Course Title</td></tr><tr><td>2</td><td>Digital Marketing Basics</td></tr><tr><td>3</td><td>Photoshop for Beginners</td></tr></table>
        <p>Заголовок в первой строке необязателен. Если названия лежат в другом столбце или ниже, укажите столбец и строку на вкладке «Импорт Excel». Готовый пример: кнопка «↓ Шаблон Excel».</p>
        <h3>Порядок работы</h3><ol><li>Откройте <a href="${escHTML(page)}">Tutor LMS → Enrollments</a> на <b>${escHTML(location.hostname)}</b>.</li><li>Загрузите файл, проверьте лист и столбец, нажмите «Прочитать столбец». Список появится на вкладке «Список курсов».</li><li>Нажмите «🧪 Тест (1 курс)»: скрипт выберет курс и студентов и нажмёт Add, но <b>не нажмёт Enroll Now</b>. Проверьте форму глазами.</li><li>Если всё верно, нажмите «▶ Старт». Не переключайте вкладку на другие страницы во время работы.</li></ol>
        <h3>Ошибки без остановки</h3><p>При включённой галочке «Не останавливаться на ошибках» курс с проблемой записывается во вкладку «Ошибки», и скрипт переходит к следующему. Список можно скачать в Excel или вернуть в работу кнопкой «Вернуть ошибки в список». Тест всегда останавливается на ошибке.</p>
        <h3>Отдельная вкладка</h3><p>Кнопка «⧉ Отдельная вкладка» в шапке открывает панель в своей вкладке на весь экран, в заголовке вкладки виден прогресс, например «[12/40]». Пока она открыта, на остальных страницах wp-admin панель свёрнута в зелёную кнопку и не мешает работать. Закройте вкладку кнопкой «✕ Закрыть вкладку» или просто закройте её: через несколько секунд всё вернётся как было.</p>
        <h3>Несколько окон</h3><p>Выберите 2–4 окна в «Режим работы» и нажмите «▶ Старт»: список делится между окнами, это окно сразу начинает свою часть, остальные открываются кнопками на вкладке «Потоки». Окна не сворачивайте: в свёрнутом окне браузер почти останавливает скрипт.</p>
        <h3>Если что-то пошло не так</h3><ul><li>Найдено несколько курсов или ни одного: выбирается первый результат; если результатов нет, скрипт ждёт, пока вы нажмёте Select вручную.</li><li>Не нашлась стрелка следующей страницы студентов: перейдите вручную и нажмите «Продолжить».</li><li>После Enroll Now нет понятного ответа сайта: курс попадает в «Ошибки» с типом «Проверить» (или, если галочка выключена, скрипт останавливается), чтобы не создать дубль. Проверьте курс и нажмите «✓ Проверил, зачислено → далее» или «Пропустить курс».</li><li>Список и прогресс хранятся только в этой вкладке браузера. Закрыли вкладку — загрузите файл заново.</li></ul></div>
    </div>`;
    Unified.enrollRoot.append(root);
    const get = id => S('#' + id, root);
    ui = { root, file:get('e-file'), sheets:get('e-sheet'), column:get('e-column'), firstRow:get('e-row'),
      dedup:get('e-dedup'), preview:get('e-preview'), total:get('e-total'), done:get('e-done'), left:get('e-left'),
      skipped:get('e-skipped'), bar:get('e-bar'), dot:get('e-dot'), current:get('e-current'), reason:get('e-reason'),
      logs:get('e-logs'), rows:get('e-rows'), start:get('e-start'), test:get('e-test'), pause:get('e-pause'), stop:get('e-stop'),
      confirm:get('e-confirm'), skip:get('e-skip'), read:get('e-read'), reset:get('e-reset'), filename:get('e-filename'),
      import:get('e-import'), list:get('e-list'), log:get('e-log'), help:get('e-help'), errors:get('e-errors'), threads:get('e-threads'),
      errRows:get('e-err-rows'), threadRows:get('e-thread-rows') };
    SA('[data-etab]', root).forEach(b => b.addEventListener('click', () => tab(b.dataset.etab)));
    ui.file.addEventListener('change', () => onFile(ui.file.files[0]));
    const drop = get('e-drop');
    drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', () => drop.classList.remove('over'));
    drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); onFile(e.dataTransfer.files[0]); });
    ui.sheets.addEventListener('change', buildTitles);
    const rmin = get('e-min'), rmax = get('e-max'), rcount = get('e-counter'), rmsg = get('e-range-msg');
    const rnon = get('e-nonstop'), rthreads = get('e-threads-n');
    rmin.value = range.min; rmax.value = range.max; rcount.checked = range.useCounter; rnon.checked = range.continueOnError; rthreads.value = String(range.threads);
    const onRange = () => { try { saveRange(rmin.value, rmax.value, rcount.checked, rnon.checked, rthreads.value); rmsg.textContent = 'Сохранено'; rmsg.style.color = ''; }
      catch (e) { rmsg.textContent = e.message; rmsg.style.color = '#a13e2e'; } };
    for (const el of [rmin, rmax, rcount, rnon, rthreads]) el.addEventListener('change', onRange);
    get('e-err-dl').addEventListener('click', downloadErrors);
    get('e-err-requeue').addEventListener('click', requeueErrors);
    ui.threadRows.addEventListener('click', e => {
      const b = e.target.closest('[data-open-thread]'); if (!b || !state.thread) return;
      const k = Number(b.dataset.openThread), n = state.thread.n;
      const w = Math.floor(screen.availWidth / 2), h = Math.floor(screen.availHeight / 2);
      const pos = [[0,0],[w,0],[0,h],[w,h]][(k - 1) % 4];
      const win = window.open(threadURL(state.thread.run, k), `yc-enroll-${state.thread.run}-${k}`, `popup=yes,width=${w},height=${h},left=${pos[0]},top=${pos[1]}`);
      if (!win) Unified.error('Браузер заблокировал новое окно. Разрешите всплывающие окна для этого сайта и нажмите кнопку ещё раз.');
      else log(`Открыто окно-поток ${k} из ${n}.`);
    });
    // Пока открыты «Потоки» или «Ошибки», подтягиваем состояние других окон.
    setInterval(() => { if (state.thread && ['threads','errors'].includes(activeTab)) render(); }, 3000);
    ui.read.addEventListener('click', buildTitles);
    ui.reset.addEventListener('click', reset);
    get('e-template').addEventListener('click', () => Unified.downloadTemplate?.('enroll'));
    ui.start.addEventListener('click', () => start(false));
    ui.test.addEventListener('click', () => start(true));
    ui.pause.addEventListener('click', () => {
      if (state.status === 'running') status('paused', 'Остановлено перед следующим действием.');
      else resume();
    });
    ui.stop.addEventListener('click', stop);
    ui.confirm.addEventListener('click', () => {
      if (state.status === 'needs_confirmation' && confirm('Вы проверили, что студенты действительно зачислены в этот курс?')) completeAndNext(true);
    });
    ui.skip.addEventListener('click', () => {
      if (!confirm(`Пропустить курс «${current()}» без зачисления?`)) return;
      if(!Unified.tryClaimEnrollment())return;
      jobId++;
      state.done.push({title:current(), skipped:true,time:new Date().toISOString()});
      state.index++; state.phase = 'idle'; state.existing = null; state.status = state.index >= state.titles.length ? 'done' : 'running';
      state.manualReason = ''; state.target = 0; state.selected = 0;
      save(); render();
      if (state.status === 'running') location.assign(BASE);
    });
    if (isEnrollPage) {
      // Automatic handoff after the operator clicks the site's Select (not the panel).
      document.addEventListener('click', event => {
        if (state.status === 'manual_course' && event.isTrusted &&
            event.target instanceof Element && event.target.closest('button[data-cy="select-course"]')) {
          courseWasClicked = true;
        }
      }, true);
    }
    tab(state.thread && state.thread.k === 1 ? 'threads' : state.titles.length ? 'list' : 'import');
  }

  function restore() {
    if (!isEnrollPage) { buildPanel(); return; }
    if (state.phase === 'submitted' && state.status === 'running' && range.continueOnError && !state.test) {
      buildPanel();
      if (Unified.tryClaimEnrollment()) failCourse('Страница обновилась сразу после Enroll Now — проверьте, зачислены ли студенты.', 'check');
      return;
    }
    if(state.phase==='submitted'){
      state.status='needs_confirmation';state.manualReason='После Enroll Now результат требует ручной проверки. Повторная отправка заблокирована.';save();
    }
    if(['running','manual_course','manual_students'].includes(state.status) && !Unified.tryClaimEnrollment()){
      state.status='paused';state.manualReason='Другая очередь занята. Продолжите вручную после её остановки.';save();
    }
    // Do not automatically retry a submission after navigation / reload.
    if (state.phase === 'submitted' && state.status === 'running') {
      status('needs_confirmation', 'Страница была обновлена после Enroll Now. Проверьте зачисление перед продолжением.');
    }
    if (state.status === 'manual_course' || state.status === 'manual_students') {
      status('paused', 'После перезагрузки ручной выбор нужно повторить на чистой форме.');
    }
    buildPanel();
    if (state.phase === 'confirmed_success' && state.status === 'running') {
      log('После подтверждённого зачисления страница обновилась; продолжаю со следующего курса без повтора.');
      completeAndNext();
      return;
    }
    if (state.status === 'running') run();
  }
  Unified.registerEnrollments({getState:()=>state});
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', restore, {once:true});
  else restore();
})();
  }catch(e){error('Запуск Enrollments: '+e.message);}
  });
})();
