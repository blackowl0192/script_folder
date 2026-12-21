// ==UserScript==
// @name         steam-site-editor
// @namespace    https://steambuy.pro/
// @version      3.2.0
// @description  Steam Site Editor: массово удаляет (Trash), скрывает (Private) или меняет цену (и название) товаров WooCommerce по таблице Excel. Шаблон Excel, проверка «было → станет», тест на 1 товаре, быстрый режим, отдельная вкладка, отчёт.
// @homepageURL  https://github.com/blackowl0192/script_folder/blob/main/steam-site-editor.user.js
// @updateURL    https://raw.githubusercontent.com/blackowl0192/script_folder/main/steam-site-editor.user.js
// @downloadURL  https://raw.githubusercontent.com/blackowl0192/script_folder/main/steam-site-editor.user.js
// @match        https://*/wp-admin/*
// @match        https://*/wp-login.php*
// @noframes
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        GM_registerMenuCommand
// @grant        GM_openInTab
// @grant        GM_notification
// @run-at       document-idle
// ==/UserScript==

/*
 * Steam Site Editor — действия с товарами WooCommerce по таблице Excel:
 *   «В корзину» (Move to Trash), «Сделать приватным» (Visibility: Private), «Цена / название» (Regular price и/или post_title).
 *
 * Сайты: список DEFAULT_SITES ниже плюс сайты, добавленные без правки кода —
 * в панели (вкладка «Сайты») или через меню Tampermonkey на wp-admin нужного сайта.
 * Excel: колонка product_link (ссылка на редактор товара) или ID; для цены — колонка price,
 * по желанию колонка name — новое название товара (пустая ячейка = название не меняется).
 * Шаблон Excel скачивается из панели. Очереди и журналы у каждого сайта свои.
 * Повторный Update / Trash после перезагрузки страницы не выполняется никогда.
 */

(() => {
  'use strict';
  const APP = 'Steam Site Editor';
  const VERSION = '3.2.0';
  // === Сайты по умолчанию. Другие сайты включаются без правки кода: вкладка «Сайты» или меню Tampermonkey. ===
  const DEFAULT_SITES = ['keymplace.com', 'playfun.pro', 'prime2key.com', 'digitplaystore.com',
    'googolsell.com', 'steambuy.pro', 'ggmarket.pro'];
  const SITES_KEY = 'bwo.steam.editor.extra-sites.v1';
  const UI_KEY = 'bwo.steam.editor.ui.v1';
  const normHost = h => String(h||'').trim().toLowerCase().replace(/^https?:\/\//,'').replace(/[/?#:].*$/,'').replace(/^www\./,'');
  const extraSites = () => {const v=GM_getValue(SITES_KEY,[]);return Array.isArray(v)?v.filter(h=>typeof h==='string'):[];};
  const allSites = () => [...new Set([...DEFAULT_SITES,...extraSites()])];
  const validHost = h => /^(?=.{3,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/.test(h);
  function addSite(value){
    const h=normHost(value);
    if(!validHost(h))throw new Error('Некорректный домен: '+(value||'(пусто)')+'. Пример: example.com');
    if(!allSites().includes(h))GM_setValue(SITES_KEY,[...extraSites(),h]);
    return h;
  }
  function removeSite(h){GM_setValue(SITES_KEY,extraSites().filter(x=>x!==h));}
  const SITE = normHost(location.hostname);
  if (location.protocol !== 'https:') return;
  if (!allSites().includes(SITE)) {
    if (location.pathname.startsWith('/wp-admin/'))
      GM_registerMenuCommand('Включить '+APP+' на '+SITE, () => {
        if (!confirm('Включить '+APP+' на '+SITE+'?\nОчередь и журнал этого сайта будут храниться отдельно. Страница перезагрузится.')) return;
        addSite(SITE); location.reload();
      });
    return;
  }
  if (extraSites().includes(SITE))
    GM_registerMenuCommand('Отключить '+APP+' на '+SITE, () => {
      if (!confirm('Отключить '+APP+' на '+SITE+'? Сохранённая очередь не удаляется.')) return;
      removeSite(SITE); location.reload();
    });

  const DOMAIN = location.hostname;
  const PREFIX = 'sb-product-trash-v3:' + DOMAIN;
  const KEY = PREFIX + ':state';
  const LEASE = PREFIX + ':lease';
  const LAYOUT = PREFIX + ':layout';
  const TAB = PREFIX + ':tab-id';
  // Separate-tab mode: heartbeat of the dedicated tab and commands sent to it.
  const STANDALONE_KEY = 'bwo.steam.editor.standalone.' + DOMAIN;
  const STANDALONE_CMD = 'bwo.steam.editor.standalone-cmd.' + DOMAIN;
  const STANDALONE_FLAG = PREFIX + ':standalone';
  const LIST = location.origin + '/wp-admin/edit.php?post_type=product';
  const MAX_LOGS = 1500;
  const PAGESIZE = 25;
  const OK = 'done';
  const ACTIONS = ['trash','private','price'];
  const TERMINAL = new Set(['done', 'unchanged', 'not_found', 'failed', 'unconfirmed', 'skipped']);
  const $ = (s, p = root) => p.querySelector(s);
  const $$ = (s, p = root) => Array.from(p.querySelectorAll(s));
  const clean = x => String(x == null ? '' : x).trim();
  const idValid = x => /^[1-9]\d*$/.test(clean(x));
  const esc = x => clean(x).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  const normalized = x => clean(x).normalize('NFKC').toLowerCase().replace(/\s+/g, ' ');
  // Product titles are compared with collapsed whitespace only (case and symbols matter).
  const titleText = x => clean(x).replace(/\s+/g, ' ');
  const sameTitle = (a, b) => titleText(a) === titleText(b);
  const now = () => new Date().toISOString();
  // window.open() copies sessionStorage of the opener, so the separate tab gets a fresh
  // identity once (the ?sse=tab marker is then removed so reloads keep this identity).
  const openedAsTab = new URLSearchParams(location.search).get('sse') === 'tab';
  const tabId = (!openedAsTab && sessionStorage.getItem(TAB)) || (Date.now().toString(36) + Math.random().toString(36).slice(2));
  sessionStorage.setItem(TAB, tabId);
  if (openedAsTab) {
    sessionStorage.setItem(STANDALONE_FLAG, '1');
    try { const u = new URL(location.href); u.searchParams.delete('sse'); history.replaceState(history.state, '', u.href); } catch { /* cosmetic */ }
  }
  let IS_STANDALONE = sessionStorage.getItem(STANDALONE_FLAG) === '1';
  const PAGE_INSTANCE = Date.now().toString(36)+'-'+Math.random().toString(36).slice(2);
  const ui = () => {const v=GM_getValue(UI_KEY,{});return v&&typeof v==='object'?v:{};};
  const setUI = patch => GM_setValue(UI_KEY,Object.assign(ui(),patch));
  const defaults = () => ({
    v: 3, schema: 2, action: '', filename: '', sheet: '', rows: [], logs: [], index: -1,
    phase: 'idle', running: false, paused: false, mode: 'batch', runCount: 0,
    owner: '', pending: null, clearSale: true, checked: '', tested: false, run: null,
    settings: { delay: 1, mode: 'compatible', workers: 5 }, updated: '', started: ''
  });
  let state = GM_getValue(KEY, null) || defaults();
  if (state.v !== 3 || !Array.isArray(state.rows)) state = defaults();
  state.settings = Object.assign({delay: 1,mode:'compatible',workers:5}, state.settings || {});
  if(!['compatible','fast'].includes(state.settings.mode))state.settings.mode='compatible';
  state.settings.workers=Math.max(1,Math.min(10,Number(state.settings.workers)||5));
  if(typeof state.clearSale!=='boolean')state.clearSale=true;
  // Queues from versions before 2.2 are paused: the action must be confirmed again.
  if(state.schema !== 2){
    state.running=false;state.paused=!!state.rows.length;state.schema=2;
    GM_setValue(KEY,state);
  }
  let root, panel, book = null, fileName = '', excelColumn = -1, priceColumn = -1, nameColumn = -1, columnKind = 'link';
  const TABS=['import','queue','log','settings','sites','help'];
  const savedTab=sessionStorage.getItem(PREFIX+':ui:tab');
  let activeTab=TABS.includes(savedTab)?savedTab:'queue';
  let filter=sessionStorage.getItem(PREFIX+':ui:filter')||'all',search='',page=0;
  let logSearch=sessionStorage.getItem(PREFIX+':ui:logSearch')||'';
  let logLevel=sessionStorage.getItem(PREFIX+':ui:logLevel')||'all';
  let logLimit=Number(sessionStorage.getItem(PREFIX+':ui:logLimit'))||100;
  // Action and Sale-price option chosen for the NEXT import; the queue keeps its own.
  let draftAction=sessionStorage.getItem(PREFIX+':ui:action')||(ACTIONS.includes(state.action)?state.action:'');
  if(!ACTIONS.includes(draftAction))draftAction='';
  let draftClearSale=sessionStorage.getItem(PREFIX+':ui:clearSale')!=='0';
  // «Цена / название»: what to change. The name switch follows the file (on when a name column is found) until toggled.
  let draftDoPrice=sessionStorage.getItem(PREFIX+':ui:doPrice')!=='0';
  let draftDoName=false;
  let busy = false, moving = false, timer = null, heartbeat = null, expanded = false, dragging = null;
  let renderTimer = null, checkJob = null, remote = null, peek = false;
  const fastActive=new Map();
  let fastSaveTimer=null,fastPaintTimer=null,fastLimit=5,fastErrors=0,fastSerial=0;
  const labels = {pending:'Ожидает', opening:'Открытие', deleting:'Удаляется',
    saving:'Сохранение', verifying:'Проверка',done:'Выполнено',
    not_found:'Не найден', failed:'Ошибка', unconfirmed:'Не подтверждено', skipped:'Пропущен'};
  const ACTION_LABELS = {trash:'В корзину (Move to Trash)', private:'Сделать приватным', price:'Изменить цену / название'};
  const actionName = action => ACTION_LABELS[action] || 'Не выбрано';
  const rowLabel = r => r.status==='done'
    ? (r.action==='private'?'Приватный':r.action==='price'?'Цена изменена':'В корзине')
    : r.status==='unchanged'?'Без изменений':(labels[r.status]||r.status);
  const statuses = {done:'done',unchanged:'neutral', failed:'bad', not_found:'bad', unconfirmed:'uncertain', skipped:'neutral',
    opening:'work', deleting:'work', saving:'work', verifying:'work', pending:'neutral'};
  // Saving is immediate (a reload must never repeat Update/Trash); repainting is batched.
  function persist() {
    state.updated = now();
    GM_setValue(KEY, state);
    scheduleRender();
  }
  function scheduleRender(ms=120) {
    if(renderTimer)return;
    renderTimer=setTimeout(()=>{
      renderTimer=null;
      // A panel rendering failure must not block processing the product queue.
      try { render(); }
      catch (e) {
        const message='Ошибка обновления панели: '+(e?.message||String(e));
        console.error('['+APP+']',message,e);
        const last=state.logs[state.logs.length-1];
        if(!last||last.message!==message){
          state.logs.push({time:now(),level:'error',id:current()?.id||'',
            row:current()?.excelRow||'',message});
          if(state.logs.length>MAX_LOGS)state.logs.splice(0,state.logs.length-MAX_LOGS);
          GM_setValue(KEY,state);
        }
      }
    },ms);
  }
  function log(level, message, row) {
    state.logs.push({time:now(),level, id:row ? row.id : '', row:row ? row.excelRow : '',message});
    if (state.logs.length > MAX_LOGS) state.logs.splice(0,state.logs.length - MAX_LOGS);
    persist();
  }
  function toast(message) {
    if (!root) return;
    $('.notice')?.remove();
    const box = document.createElement('div');
    box.className = 'notice';
    box.textContent = message;
    const x = document.createElement('button');
    x.textContent = '×';
    x.title = 'Закрыть';
    x.onclick = () => box.remove();
    box.prepend(x);
    root.appendChild(box);
    setTimeout(() => box.remove(), 14000);
  }
  function ownLease() {
    const lease = GM_getValue(LEASE, null);
    return lease && lease.id === tabId && lease.until > Date.now();
  }
  function claim() {
    const lease = GM_getValue(LEASE, null);
    if (lease && lease.until > Date.now() && lease.id !== tabId) {
      log('warn','Старт заблокирован: очередь управляется другой вкладкой этого сайта.');
      toast('Обработка уже запущена в другой вкладке этого сайта. Сначала остановите её там.');
      return false;
    }
    GM_setValue(LEASE, {id:tabId, until:Date.now() + 25000});
    const good = ownLease();
    if (good) startHeartbeat();
    return good;
  }
  function startHeartbeat() {
    clearInterval(heartbeat);
    heartbeat = setInterval(() => {
      if ((!state.running&&!fastActive.size) || !ownLease()) { clearInterval(heartbeat); return; }
      GM_setValue(LEASE, {id:tabId,until:Date.now() + 25000});
    },4000);
  }
  function release() {
    if(fastActive.size)return; // In-flight POST/Trash must finish before releasing the lease.
    clearInterval(heartbeat);
    if (ownLease()) GM_setValue(LEASE, null);
  }
  function readState() {
    const fresh = GM_getValue(KEY, null);
    if (fresh?.v === 3 && Array.isArray(fresh.rows)) state = fresh;
  }
  function canEdit() {
    const lease = GM_getValue(LEASE,null);
    if (busy || fastActive.size || (state.running && (state.owner===tabId || (lease && lease.until>Date.now())))) {
      toast('Сначала приостановите обработку.'); return false;
    }
    if (lease && lease.until > Date.now() && lease.id !== tabId) {
      toast('Очередь используется другой вкладкой.'); return false;
    }
    if (state.running && state.owner!==tabId) {
      state.running=false;state.paused=true;persist();
    }
    return true;
  }
  function move(url, row) {
    if (moving) return;
    const u = new URL(url, location.href);
    if (u.origin !== location.origin || !u.pathname.startsWith('/wp-admin/')) {
      throw new Error('Заблокирован переход на сторонний URL.');
    }
    moving = true;
    state.phase='open';
    if (row) {
      row.status='opening';
      row.message='Переходим по product_link: '+u.href;
    }
    log('info','Открываем редактор по прямой ссылке: '+u.href,row);
    persist();
    // Direct top-frame navigation; preserve ALL WPML query parameters (lang, trid, update_needed...).
    window.location.assign(u.href);
    setTimeout(() => {
      if (!moving || document.visibilityState === 'hidden') return;
      moving = false;
      state.running = false;
      state.paused = true;
      persist(); release();
      log('error','Переход по product_link не завершился. Адрес: '+u.href,row);
      toast('Переход не завершился. Обработка остановлена; проверьте страницу и нажмите «Продолжить».');
    }, 18000);
  }
  function current() { return state.rows[state.index] || null; }
  function nextPending() { return state.rows.findIndex(r => r.status === 'pending'); }
  function schedule(ms = 80) {
    clearTimeout(timer);
    if (state.running && !busy && !moving) timer = setTimeout(()=>{
      try{runStep();}
      catch(e){
        const row=current();
        const message='Неожиданная ошибка скрипта: '+(e?.message||String(e));
        if(row&&!TERMINAL.has(row.status))finalize(row,'failed',message);
        else {log('error',message,row);state.running=false;state.paused=true;persist();release();}
      }
    },ms);
  }
  function pause(reason = 'Пауза по запросу пользователя') {
    clearTimeout(timer);
    state.running = false;
    state.paused = true;
    log('info', reason+(fastActive.size?' Активные запросы ('+fastActive.size+') завершатся без запуска новых.':''), current());
    release();
  }
  function stop() { pause('Остановлено пользователем. Сохранённые результаты не потеряны.'); }
  function finalize(row, status, message) {
    if (!row) return;
    if(!row.action && ['trash','private','price'].includes(state.action))row.action=state.action;
    row.status = status;
    row.message = message;
    row.finished = now();
    state.pending = null;
    state.phase = 'idle';
    state.index = -1;
    state.runCount++;
    log(status === 'done' ? 'ok' : (status==='not_found'||status==='unconfirmed'?'warn':'error'), '['+actionName(row.action)+'] '+message, row);
    if (state.mode === 'one' && state.runCount >= 1) {
      state.running = false;
      state.paused = true;
      state.tested = true;
      log('info','Тест одного товара завершён. Остальная очередь не затронута.');
      release();
      notifyDone(true);
      return;
    }
    if (nextPending() < 0) {
      state.running = false;
      state.paused = false;
      log('ok','Обработка файла закончена. Можно скачать отчёт.');
      release();
      notifyDone(false);
    } else {
      schedule(Math.max(500,Number(state.settings.delay) * 1000));
    }
  }
  function failFatal(message,row) {
    if (row && !TERMINAL.has(row.status)) {
      row.status='failed';row.message=message;row.finished=now();
    }
    state.running=false;state.paused=true;state.index=-1;state.phase='idle';state.pending=null;
    log('error','Обработка остановлена: ' + message,row);
    release();toast(message);
  }

  // A product_link must point to the editor of a product on the CURRENT site.
  function parseProductLink(text) {
    const raw=clean(text);
    if(!raw)throw new Error('Пустая ссылка product_link.');
    let u;
    try{u=new URL(raw,location.origin);}catch{throw new Error('Неверный URL product_link.');}
    if(u.origin!==location.origin||u.protocol!=='https:'||u.username||u.password)throw new Error('Ссылка относится к другому сайту или использует не HTTPS.');
    if(u.pathname!=='/wp-admin/post.php')throw new Error('Нужна ссылка вида /wp-admin/post.php?post=ID&action=edit.');
    const id=u.searchParams.get('post');
    if(!idValid(id))throw new Error('В product_link нет числового параметра post=ID.');
    if(![null,'edit'].includes(u.searchParams.get('action')))throw new Error('Ссылка должна открывать редактор (action=edit), а не другое действие.');
    u.searchParams.set('action','edit');u.hash='';
    return {id,url:u.href};
  }
  function isProductEditor(row) {
    const u=new URL(location.href);
    return u.origin===location.origin&&u.pathname==='/wp-admin/post.php'&&
      [null,'edit'].includes(u.searchParams.get('action'))&&u.searchParams.get('post')===row.id;
  }
  function safeTrashLink(link,row) {
    if(!link)return null;
    let u;
    try{u=new URL(link.getAttribute('href'),location.href);}catch{return null;}
    if(u.origin!==location.origin||u.username||u.password||u.pathname!=='/wp-admin/post.php'||
      u.searchParams.get('post')!==row.id||
      u.searchParams.get('action')!=='trash'||!u.searchParams.get('_wpnonce'))return null;
    return u.href;
  }
  // WordPress Classic Editor: Edit visibility -> Private -> OK -> Update.
  function makePrivate(row,status) {
    // This is a freshly loaded editor page: radio visibility is authoritative
    // even when WPML keeps the hidden #post_status field at "publish".
    const before=privateVisibility(document);
    if(before.id===row.id && (before.private || status==='private'))
      return finalize(row,'done','Товар уже приватный (Visibility: Private). Update не требуется.');
    const edit=document.querySelector('a.edit-visibility[href="#visibility"]');
    const radio=document.querySelector('#visibility-radio-private');
    const ok=document.querySelector('a.save-post-visibility[href="#visibility"]');
    const update=document.querySelector('#publish');
    const missing=[];
    if(!edit)missing.push('Edit visibility');
    if(!radio)missing.push('#visibility-radio-private');
    if(!ok)missing.push('OK / save-post-visibility');
    if(!update)missing.push('Update / #publish');
    if(missing.length)return finalize(row,'failed',
      'Редактор открыт, но не найдены элементы приватности: '+missing.join(', ')+'.');
    if(update.disabled)return finalize(row,'failed','Кнопка Update недоступна (disabled).');
    try{
      log('info','ID '+row.id+': открываем Edit visibility.',row);
      edit.click();
      radio.click(); // Triggers native input/change listeners for Classic Editor.
      if(!radio.checked)throw new Error('Не удалось выбрать radio Private.');
      ok.click();
      if(!radio.checked)throw new Error('После OK переключатель Private не выбран.');
    }catch(e){
      return finalize(row,'failed','Не удалось выбрать Private → OK: '+(e.message||e));
    }
    // Persist BEFORE Update: after a page reload, only verification is permitted.
    state.phase='verify-private';
    state.pending={id:row.id,action:'private',pageInstance:PAGE_INSTANCE,at:now()};
    row.status='saving';
    row.message='Private выбран и подтверждён через OK; выполняется Update.';
    log('info','ID '+row.id+': выбран Private, подтверждено OK. Нажимаем Update.',row);
    try{
      update.click();
    }catch(e){
      return finalize(row,'failed','Не удалось нажать Update: '+(e.message||e)+
        '. Повторный Update автоматически не выполняется.');
    }
    // If an on-page handler suppressed navigation, verify server-side without submitting again.
    setTimeout(()=>{
      if(state.running&&ownLease()&&current()?.id===row.id&&
        state.phase==='verify-private'&&!busy&&!moving)verifyPrivate(row);
    },4500);
  }
  // Classic Editor / WPML: post_status can remain "publish" for a Private
  // product. Prefer the saved Visibility controls over the hidden status field.
  function privateVisibility(doc) {
    const get=selector=>doc.querySelector(selector);
    const id=clean(get('#post_ID,input[name="post_ID"]')?.value)||
      (clean(doc.body?.className).match(/\bpostid-(\d+)\b/)||[])[1]||'';
    const type=clean(get('#post_type,input[name="post_type"]')?.value)||
      (doc.body?.classList?.contains('post-type-product')?'product':'');
    const status=clean(get('#post_status,input[name="post_status"]')?.value);
    const originalStatus=clean(get('#original_post_status,input[name="original_post_status"]')?.value);
    const radio=get('#visibility-radio-private');
    const publicRadio=get('#visibility-radio-public');
    const passwordRadio=get('#visibility-radio-password');
    const display=clean(get('#post-visibility-display')?.textContent);
    const radioPrivate=radio?.checked===true;
    const publicSelected=publicRadio?.checked===true || passwordRadio?.checked===true;
    const displayPrivate=/(?:\bprivate\b|приватн|личн(?:ое|ая)|закрыт)/i.test(display);
    const statusPrivate=status==='private' || originalStatus==='private';
    const isPrivate=!publicSelected && (statusPrivate || radioPrivate ||
      (displayPrivate && !radio));
    return {id,type,status,originalStatus,radioPrivate,display,isPrivate};
  }
  async function verifyPrivate(row) {
    if(busy)return;
    busy=true;
    row.status='verifying';
    row.message='Быстрая проверка Visibility: Private после Update.';
    persist();
    try {
      // A new userscript instance means WordPress has completed navigation:
      // inspect the already loaded editor instead of fetching the same page again.
      const fresh=!!(state.pending?.pageInstance &&
        state.pending.pageInstance!==PAGE_INSTANCE);
      const sameEditor=isProductEditor(row);
      const usePage=fresh && sameEditor;
      const doc=usePage?document:await fetchAdmin(row.productLink);
      const source=usePage?'загруженная после Update страница':'один запрос к карточке';
      if(doc.querySelector('#loginform'))throw new Error('Требуется войти в WordPress.');
      const info=privateVisibility(doc);
      if(info.id!==row.id || info.type!=='product')
        throw new Error('Проверка ID/типа не пройдена: ожидался product '+row.id+
          ', получены ID='+(info.id||'—')+', тип='+(info.type||'—')+'.');
      log('info','Private: '+source+'; ID '+row.id+
        '; visibility-radio-private='+(info.radioPrivate?'checked':'unchecked')+
        '; display='+(info.display||'—')+
        '; post_status='+(info.status||'—')+'.',row);
      if(info.isPrivate)
        return finalize(row,'done','Visibility: Private подтверждён после Update. ID '+row.id+'.');
      // Never resend Update. If the saved page does not confirm Private,
      // classify as unconfirmed instead of misreporting WPML "publish" as failure.
      return finalize(row,'unconfirmed',
        'После Update приватность не подтверждена: Visibility='+(info.display||'—')+
        ', post_status='+(info.status||'—')+'. Повторный Update не выполняется.');
    }catch(e) {
      const message=String(e?.message||e);
      finalize(row,/сессия|войти|авторизац/i.test(message)?'failed':'unconfirmed',
        'Проверка приватности ID '+row.id+': '+message+
        '. Повторный Update не выполняется.');
      if(/сессия|войти|авторизац/i.test(message)){
        state.running=false;state.paused=true;persist();release();
      }
    }finally {
      busy=false;
      if(state.running)schedule(Math.max(500,Number(state.settings.delay)*1000));
    }
  }
  // Common action «Цена / название»: Regular price and/or product title from the Excel row.
  // Sale price is cleared only when the price is changed and «Очищать Sale price» was on at import.
  const doesPrice=r=>r.setPrice!==false;
  const doesSale=r=>doesPrice(r)&&r.clearSale!==false;
  const doesName=r=>!!titleText(r.newName);
  // Human-readable summary of what a price/name row has changed.
  function priceDoneText(row){
    const parts=[];
    if(doesPrice(row))parts.push('Regular price: '+(row.before||'(пусто)')+' → '+(row.after||row.price));
    if(doesSale(row))parts.push('Sale price очищена'+(row.saleBefore?' (была '+row.saleBefore+')':''));
    if(doesName(row))parts.push(sameTitle(row.nameBefore,row.newName)?'название уже было «'+titleText(row.newName)+'»':
      'название: «'+(row.nameBefore||'(пусто)')+'» → «'+(row.nameAfter||titleText(row.newName))+'»');
    return parts.join('; ')+'.';
  }
  // Compare the current editor values with the task. Returns {noop, value, sep}.
  function priceCompare(row,regular,sale,title,doc){
    let regularMatches=!doesPrice(row);
    if(doesPrice(row)){
      try{regularMatches=parseRegularPrice(regular).cents===row.cents;}
      catch{/* An empty or unusual old price can still be replaced. */}
    }
    const saleMatches=!doesSale(row)||!clean(sale);
    const nameMatches=!doesName(row)||sameTitle(title,row.newName);
    const sep=priceDecimal(doc);
    return {noop:regularMatches&&saleMatches&&nameMatches,nameMatches,sep,
      value:doesPrice(row)?formatPrice(row.cents,sep||','):''};
  }
  function unchangedText(row){
    const parts=[];
    if(doesPrice(row))parts.push('Regular price уже '+(row.before||row.price));
    if(doesSale(row))parts.push('Sale price пустая');
    if(doesName(row))parts.push('название уже «'+titleText(row.newName)+'»');
    const text=parts.join(', ');
    return text.charAt(0).toUpperCase()+text.slice(1)+'. Update не требуется.';
  }
  function planText(row,cmp){
    const parts=[];
    if(doesPrice(row))parts.push('Regular price '+(row.before||'(пусто)')+' → '+cmp.value+
      ' (разделитель копеек: «'+(cmp.sep||'не найден, запятая')+'»)');
    if(doesSale(row))parts.push('Sale price '+(row.saleBefore||'(пусто)')+' → (пусто)');
    else if(doesPrice(row))parts.push('Sale price не меняется');
    if(doesName(row)&&!cmp.nameMatches)parts.push('название «'+(row.nameBefore||'(пусто)')+'» → «'+titleText(row.newName)+'»');
    if(!doesPrice(row))parts.push('цена не меняется');
    return parts.join('; ')+'.';
  }
  function rowTaskError(row){
    if(doesPrice(row)&&(!Number.isSafeInteger(row.cents)||!row.price))
      return 'Для товара ID '+row.id+' отсутствует корректная цена из Excel.';
    if(!doesPrice(row)&&!doesName(row))return 'Для товара ID '+row.id+' нет ни цены, ни нового названия.';
    return '';
  }
  function applyPrice(row) {
    const setPrice=doesPrice(row),clearSale=doesSale(row),newName=doesName(row)?titleText(row.newName):'';
    const input=document.querySelector('#_regular_price');
    const sale=document.querySelector('#_sale_price');
    const update=document.querySelector('#publish');
    const title=newName?document.querySelector('#title'):null;
    if(!update)return finalize(row,'failed','Не найдена кнопка Update.');
    if(setPrice&&!input || clearSale&&!sale)
      return finalize(row,'failed','Не найдено поле Regular price'+(clearSale?' / Sale price':'')+'.');
    if(newName&&(!title||title.name!=='post_title'||title.disabled))
      return finalize(row,'failed','Не найдено редактируемое поле названия (post_title); товар не менялся.');
    if(setPrice&&input.name!=='_regular_price'||(clearSale&&sale.name!=='_sale_price'))
      return finalize(row,'failed','Поля цен не совпадают с ожидаемыми WooCommerce _regular_price / _sale_price.');
    if(setPrice&&input.disabled||(clearSale&&sale.disabled)||update.disabled)
      return finalize(row,'failed','Поле цены или кнопка Update недоступны (disabled).');
    const label=clean(update.value||update.textContent);
    if(!/^(?:update|обновить)$/i.test(label))
      return finalize(row,'failed','Ожидалась кнопка Update, но найдена «'+(label||'неизвестно')+'».');
    const taskError=rowTaskError(row);
    if(taskError)return finalize(row,'failed',taskError);
    row.before=clean(input?.value);
    row.saleBefore=clean(sale?.value);
    if(newName)row.nameBefore=clean(title.value);
    const cmp=priceCompare(row,row.before,row.saleBefore,row.nameBefore,document);
    if(cmp.noop){
      row.after=row.before;row.saleAfter=row.saleBefore;
      if(newName)row.nameAfter=row.nameBefore;
      return finalize(row,'unchanged',unchangedText(row));
    }
    log('info','ID '+row.id+': '+planText(row,cmp),row);
    try {
      const setter=Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value')?.set;
      const put=(el,v)=>{
        if(setter)setter.call(el,v);else el.value=v;
        el.dispatchEvent(new Event('input',{bubbles:true}));
        el.dispatchEvent(new Event('change',{bubbles:true}));
      };
      if(setPrice)put(input,cmp.value);
      if(clearSale)put(sale,'');
      if(newName&&!cmp.nameMatches){
        put(title,newName);
        // Hide the "Enter title here" placeholder label like WordPress does on typing.
        document.querySelector('#title-prompt-text')?.classList.add('screen-reader-text');
        if(!sameTitle(title.value,newName))
          throw new Error('Название после ввода «'+clean(title.value)+'», ожидалось «'+newName+'».');
      }
      if(setPrice&&parseRegularPrice(input.value).cents!==row.cents)
        throw new Error('Regular price после ввода содержит '+clean(input.value)+', ожидалось '+cmp.value+'.');
      if(clearSale&&clean(sale.value)!=='')
        throw new Error('Sale price не очистилась перед Update: '+clean(sale.value)+'.');
    }catch(e){
      return finalize(row,'failed','Не удалось ввести '+(setPrice?'цену':'название')+': '+String(e?.message||e));
    }
    // Save checkpoint BEFORE Update, do not automatically submit twice.
    state.phase='verify-price';
    state.pending={id:row.id,action:'price',pageInstance:PAGE_INSTANCE,at:now()};
    row.status='saving';
    row.message=[setPrice?'Цена введена':'',clearSale?'Sale price очищена':'',
      newName&&!cmp.nameMatches?'название заменено':''].filter(Boolean).join(', ')+'; нажимаем Update.';
    log('info','ID '+row.id+': нажимаем Update.',row);
    try{update.click();}
    catch(e){
      return finalize(row,'unconfirmed','Update вызвал ошибку: '+String(e?.message||e)+
        '. Повторно Update не нажимаем.');
    }
    setTimeout(()=>{
      if(state.running&&ownLease()&&current()?.id===row.id&&
        state.phase==='verify-price'&&!busy&&!moving)verifyPrice(row);
    },4000);
  }
  // Read saved values from an editor page and decide whether the task is fulfilled.
  function priceResult(row,doc){
    const setPrice=doesPrice(row),clearSale=doesSale(row),newName=doesName(row)?titleText(row.newName):'';
    const regular=doc.querySelector('#_regular_price'),sale=doc.querySelector('#_sale_price');
    const titleField=doc.querySelector('#title,input[name="post_title"]');
    row.after=clean(regular?.value);
    row.saleAfter=clean(sale?.value);
    if(newName)row.nameAfter=clean(titleField?.value);
    if(setPrice&&!regular||clearSale&&!sale)
      return {confirmed:false,reason:'не найдены сохранённые поля Regular price / Sale price'};
    if(newName&&!titleField)return {confirmed:false,reason:'не найдено сохранённое поле названия'};
    let regularMatches=!setPrice;
    if(setPrice){
      try{regularMatches=parseRegularPrice(row.after).cents===row.cents;}
      catch{/* field is empty or malformed */}
    }
    const nameMatches=!newName||sameTitle(row.nameAfter,newName);
    if(regularMatches&&(!clearSale||row.saleAfter==='')&&nameMatches)
      return {confirmed:true,detail:priceDoneText(row)};
    const problems=[];
    if(!regularMatches)problems.push('Regular price ожидалась '+row.price+', получено '+(row.after||'пусто'));
    if(clearSale&&row.saleAfter!=='')problems.push('Sale price должна быть пустой, получено '+row.saleAfter);
    if(!nameMatches)problems.push('название ожидалось «'+newName+'», получено «'+(row.nameAfter||'пусто')+'»');
    return {confirmed:false,reason:problems.join('; ')};
  }
  async function verifyPrice(row) {
    if(busy)return;
    busy=true;row.status='verifying';row.message='Проверяем сохранённые данные после Update.';
    persist();
    try{
      const usePage=!!(state.pending?.pageInstance &&
        state.pending.pageInstance!==PAGE_INSTANCE && isProductEditor(row));
      const doc=usePage?document:await fetchAdmin(row.productLink);
      if(doc.querySelector('#loginform'))throw new Error('Требуется войти в WordPress.');
      const id=clean(doc.querySelector('#post_ID,input[name="post_ID"]')?.value);
      const type=clean(doc.querySelector('#post_type,input[name="post_type"]')?.value)||
        (doc.body?.classList.contains('post-type-product')?'product':'');
      if(id!==row.id||type!=='product')
        throw new Error('После Update открыта другая карточка (ID '+id+', тип '+type+').');
      const result=priceResult(row,doc);
      log('info','ID '+row.id+': после Update'+(doesPrice(row)?' Regular price='+(row.after||'(пусто)')+
        ' (ожидалась '+row.price+'); Sale price='+(row.saleAfter||'(пусто)'):'')+
        (doesName(row)?'; название=«'+(row.nameAfter||'')+'»':'')+
        '; источник: '+(usePage?'загруженный редактор':'один контрольный запрос')+'.',row);
      if(result.confirmed)return finalize(row,'done',priceDoneText(row));
      return finalize(row,'unconfirmed','После Update товар не соответствует заданию: '+result.reason+
        '. Повторный Update не выполняется.');
    }catch(e){
      const msg=String(e?.message||e);
      finalize(row,'unconfirmed','Не удалось подтвердить сохранение после Update: '+msg+
        '. Повторного Update не будет.');
      if(/сессия|войти|авторизац/i.test(msg)){
        state.running=false;state.paused=true;persist();release();
      }
    }finally{
      busy=false;
      if(state.running)schedule(Math.max(500,Number(state.settings.delay)*1000));
    }
  }
  function openProduct(row) {
    // Action is fixed for the row once processing starts, regardless of UI changes.
    if(!['trash','private','price'].includes(row.action)) row.action=state.action;
    if(!['trash','private','price'].includes(row.action))return failFatal('Выберите действие перед запуском.',row);
    if(!isProductEditor(row)){
      row.openAttempts=(row.openAttempts||0)+1;
      if(row.openAttempts>2)return finalize(row,'not_found',
        'По ссылке дважды не удалось открыть редактор товара. Возможна переадресация или отсутствие товара.');
      row.status='opening';row.message='Открываем ссылку товара.';
      state.phase='open';
      log('info','Переход к product_link: '+row.productLink,row);
      return move(row.productLink,row);
    }
    const err=document.querySelector('.wp-die-message,#loginform');
    if(err){
      const message=clean(err.textContent).slice(0,200);
      if(/log.?in|войти|авторизац/i.test(message))return failFatal('Требуется вход в WordPress: '+message,row);
      return finalize(row,'not_found','По ссылке не открылся редактор: '+(message||'ошибка WordPress'));
    }
    const form=document.querySelector('form#post');
    const hiddenId=clean(document.querySelector('#post_ID,input[name="post_ID"]')?.value);
    const bodyId=(document.body.className.match(/\bpostid-(\d+)\b/)||[])[1]||'';
    const actualId=hiddenId||bodyId;
    log('info','Карточка загружена: URL='+location.href+
      '; post_ID='+(hiddenId||'—')+'; body ID='+(bodyId||'—')+
      '; form#post='+(form?'да':'нет')+'; режим='+actionName(row.action)+'.',row);
    const type=clean(document.querySelector('#post_type,input[name="post_type"]')?.value)||
      (document.body.classList.contains('post-type-product')?'product':'');
    const status=clean(document.querySelector('#post_status,input[name="post_status"]')?.value);
    if(hiddenId&&hiddenId!==row.id)return finalize(row,'failed',
      'В редакторе обнаружен post_ID '+hiddenId+', а в Excel указан '+row.id+'.');
    if(bodyId&&bodyId!==row.id)return finalize(row,'failed',
      'WordPress body сообщает ID '+bodyId+', а в Excel указан '+row.id+'.');
    // Some editor variants omit form#post or post_ID. The matched URL and a
    // nonce-protected #delete-action link (checked below) still identify the item.
    if(!actualId && !form && !document.querySelector('#delete-action'))
      return finalize(row,'not_found','По ссылке не открылась карточка товара WordPress.');
    if(type!=='product')return finalize(row,'failed',
      'Карточка ID '+row.id+': не удалось подтвердить тип product (найден: '+(type||'неизвестно')+').');
    row.wpPostId=actualId||row.id;
    row.foundName=clean(document.querySelector('#title,input[name="post_title"]')?.value)||
      clean(document.querySelector('.editor-post-title__input')?.textContent)||'';
    if(status==='trash') {
      if(row.action==='trash')return finalize(row,'done','Товар уже находится в корзине.');
      return finalize(row,'failed','Нельзя сделать приватным товар, который уже находится в корзине.');
    }
    if(row.action==='private')return makePrivate(row,status);
    if(row.action==='price')return applyPrice(row);
    const anchor=document.querySelector('#delete-action a.submitdelete.deletion')||
      document.querySelector('#delete-action a.submitdelete');
    const link=safeTrashLink(anchor,row);
    if(!link) {
      const raw=anchor?.getAttribute('href')||'';
      let reason='Не найдена ссылка #delete-action → Move to Trash.';
      if(anchor && raw) {
        try{
          const ref=new URL(raw,location.href),target=ref.searchParams.get('post');
          if(target!==row.id)
            reason='Ссылка редактора относится к товару ID '+row.id+
              ', но Move to Trash ведёт на ID '+(target||'неизвестно')+
              '. Удаление другого товара заблокировано.';
          else reason='Найдена кнопка Move to Trash, но её URL некорректен или отсутствует _wpnonce.';
        }catch{reason='Некорректный URL кнопки Move to Trash.';}
      }
      return finalize(row,'failed',reason);
    }
    // A persisted verify checkpoint ensures a reload never clicks Move to Trash a second time.
    state.phase='verify';state.pending={id:row.id,action:'trash',href:link,at:now()};
    row.status='deleting';row.message='Отправляем Move to Trash и ждём перенаправление WordPress.';
    log('info','ID '+row.id+': кнопка #delete-action → Move to Trash найдена. Открываем её WP URL.',row);
    // WordPress button is a nonce-protected GET link. Navigating to its href is
    // equivalent to clicking the link, but avoids JS handlers swallowing the click.
    // State is saved BEFORE the request, so reloading never submits Trash again.
    moving=true;
    try {window.location.assign(link);}
    catch(error){
      moving=false;
      return finalize(row,'failed','Ошибка перехода по Move to Trash: '+(error.message||error));
    }
    // If navigation is unexpectedly blocked, verify the outcome instead of retrying.
    setTimeout(()=>{
      if(state.running&&ownLease()&&current()?.id===row.id&&state.phase==='verify'&&!busy){
        moving=false;
        log('warn','После Trash страница не изменилась. Проверяем только ответ на текущей странице.',row);
        verifyTrash(row);
      }
    },4000);
  }
  function successRedirect(row) {
    const u=new URL(location.href);
    if(u.origin!==location.origin||u.pathname!=='/wp-admin/edit.php'||
      u.searchParams.get('trashed')!=='1')return false;
    const ids=u.searchParams.get('ids');
    // WordPress and WPML may omit post_type and ids from a normal redirect.
    // Explicitly mismatched IDs are NEVER accepted.
    return !ids || ids.split(/[,\s]+/).includes(row.id);
  }
  async function fetchAdmin(url) {
    const response=await fetch(url,{credentials:'same-origin',redirect:'follow',cache:'no-store'});
    if(!response.ok && response.status!==403)throw new Error('HTTP '+response.status);
    const destination=new URL(response.url);
    if(destination.origin!==location.origin||destination.pathname.endsWith('/wp-login.php'))
      throw new Error('Истекла сессия WordPress.');
    const doc=new DOMParser().parseFromString(await response.text(),'text/html');
    if(doc.querySelector('#loginform'))throw new Error('Требуется войти в WordPress.');
    return doc;
  }
  function verifyTrash(row) {
    if(busy)return;
    busy=true;
    row.status='verifying';
    row.message='Читаем подтверждение WordPress после Move to Trash.';
    persist();
    try {
      const u=new URL(location.href);
      const ids=u.searchParams.get('ids');
      const wrongId=ids&&u.searchParams.get('trashed')==='1'&&
        !ids.split(/[,\s]+/).includes(row.id);
      if(wrongId){
        return finalize(row,'failed','После Trash WordPress указал другой ID ('+ids+
          '), а ожидался '+row.id+'. Повторное удаление запрещено.');
      }
      const messages=Array.from(document.querySelectorAll(
        '#wpbody-content .notice, #wpbody-content .updated, #wpbody-content #message, #wpbody-content .error, .wp-die-message'
      )).map(node=>clean(node.textContent)).filter(Boolean);
      const wpml=messages.filter(t=>
        /you are trying to edit a translation that is currently in the process of being added using wpml/i.test(t)
      );
      // WPML warns about translation management, not whether Trash succeeded.
      for(const warning of wpml)
        log('warn','Предупреждение WPML (не ошибка Trash): '+warning.slice(0,220),row);
      if(successRedirect(row)) {
        return finalize(row,'done','WordPress подтвердил Move to Trash (trashed=1). ID '+row.id+'.');
      }
      const positive=messages.find(t=>
        /(?:moved|sent|put).{0,90}trash|trash.{0,90}(?:moved|sent|put)|перемещен.{0,60}корзин|отправлен.{0,60}корзин/i.test(t)
      );
      const listPage=u.origin===location.origin&&u.pathname==='/wp-admin/edit.php'&&
        [null,'product'].includes(u.searchParams.get('post_type'));
      if(listPage&&positive)
        return finalize(row,'done','WordPress подтвердил Trash уведомлением: '+positive.slice(0,170));
      // After a successful WPML hook the normal trashed=1 parameters can be lost.
      // Navigating back to the products list after the nonce-protected Trash URL
      // is treated as completion, with a clear caveat in the operator log.
      const realErrors=messages.filter(t=>!wpml.includes(t)&&
        /(?:cannot|could not|not allowed|permission denied|invalid nonce|link you followed has expired|failed to|не удалось|нет прав|ошибка удален)/i.test(t)
      );
      if(listPage && wpml.length && !realErrors.length) {
        log('warn','После Move to Trash открыт список товаров без trashed=1. WPML мог удалить параметры подтверждения; статус принят по перенаправлению, без проверки корзины.',row);
        return finalize(row,'done','Переход на список товаров после Move to Trash выполнен. WordPress не показал стандартное подтверждение.');
      }
      const liveStatus=clean(document.querySelector('#post_status,input[name="post_status"]')?.value);
      const liveId=clean(document.querySelector('#post_ID,input[name="post_ID"]')?.value);
      if(liveId===row.id && liveStatus==='trash')
        return finalize(row,'done','Страница WordPress показывает статус trash для ID '+row.id+'.');
      if(realErrors.length)
        return finalize(row,'failed','WordPress сообщил об ошибке удаления: '+realErrors[0].slice(0,200));
      if(document.querySelector('#loginform'))
        return finalize(row,'unconfirmed','Сессия WordPress завершилась после запроса Trash; результат неизвестен.');
      return finalize(row,'unconfirmed',
        'Команда Move to Trash отправлена, но ответ WordPress не содержит явного подтверждения. '+
        (wpml.length?'Показано предупреждение WPML, которое не означает ошибку удаления. ':'')+
        'Результат требует ручной проверки. URL: '+location.href);
    }catch(e) {
      finalize(row,'unconfirmed','Не удалось прочитать ответ WordPress после Trash: '+
        (e.message||e)+'. Не повторяем удаление; результат требует проверки.');
    }finally {
      busy=false;
      if(state.running)schedule(Math.max(500,Number(state.settings.delay)*1000));
    }
  }
  function runStep() {
    if(state.settings.mode==='fast')return fastPump();
    if(!state.running||busy||moving)return;
    if(!ownLease()){
      state.running=false;state.paused=true;persist();toast('Очередь остановлена: управление у другой вкладки.');
      return;
    }
    if(state.index<0||!current()){
      state.index=nextPending();
      if(state.index<0){state.running=false;state.phase='idle';log('ok','Очередь закончена.');release();return;}
      state.phase='open';persist();
    }
    const row=current();
    if(!row||TERMINAL.has(row.status)){
      state.index=-1;state.phase='idle';persist();return schedule();
    }
    if(['verify','verifying','deleting','verify-trash'].includes(state.phase)){
      log('warn','Возобновление: проверка предыдущего Trash. Второго нажатия не будет.',row);
      return verifyTrash(row);
    }
    if(state.phase==='verify-price'||(state.phase==='saving'&&row.action==='price')){
      log('info','Возобновление: проверяем сохранение цены без повторного Update.',row);
      return verifyPrice(row);
    }
    if(['verify-private','saving'].includes(state.phase)){
      log('warn','Возобновление: проверяем сохранённую приватность без повторного Update.',row);
      return verifyPrivate(row);
    }
    state.phase='open';openProduct(row);
  }
  function priceNote(){
    const pending=state.rows.filter(r=>r.status==='pending');
    const prices=pending.filter(doesPrice).length,names=pending.filter(doesName).length;
    return '<p>Цена: <b>'+(prices?'меняется у '+prices+' товаров':'не меняется')+'</b>'+
      (prices?'<br>Sale price: <b>'+(state.clearSale?'будет очищена':'не меняется')+'</b>':'')+
      '<br>Название: <b>'+(names?'меняется у '+names+' товаров':'не меняется')+'</b></p>';
  }
  function processedCount(){return state.rows.filter(r=>TERMINAL.has(r.status)).length;}
  async function start(one=false) {
    if(busy||moving||fastActive.size)return toast('Дождитесь завершения текущих запросов.');
    if(checkJob)return toast('Дождитесь окончания проверки на сайте.');
    if(state.settings.mode==='fast')return fastStart(one);
    readState();
    if(!state.rows.length){return toast('Сначала загрузите Excel во вкладке «Импорт».');}
    const pendingAction=state.pending?.action || (state.pending && ['verify','verifying','deleting'].includes(state.phase)?'trash':'');
    const selected=clean(state.action);
    if(!ACTIONS.includes(selected)&&!pendingAction)return toast('У очереди не выбрано действие. Загрузите Excel заново.');
    if(selected==='price' && state.rows.some(r=>r.status==='pending' && rowTaskError(r)))
      return toast('В очереди есть товары без корректной цены или названия. Загрузите Excel заново.');
    const resuming=state.index>=0&&!!current()&&!TERMINAL.has(current().status)&&
      !(current().status==='pending'&&['open','idle'].includes(state.phase));
    if(!resuming){
      const first=state.rows[nextPending()];
      if(!first)return toast('Все товары обработаны. Загрузите новый Excel или нажмите «Повторить ошибки».');
      const count=state.rows.filter(r=>r.status==='pending').length;
      const ok=await ask({title:one?'Тест на одном товаре':'Запустить обработку?',danger:selected==='trash',
        ok:one?'Проверить 1 товар':'Запустить',
        html:'<p>Сайт: <b>'+esc(DOMAIN)+'</b><br>Действие: <b>'+esc(actionName(selected))+'</b><br>'+
          (one?'Товар: <b>'+esc(first.foundName||'ID '+first.id)+'</b><br><small>'+esc(first.productLink)+'</small>':
            'Товаров к обработке: <b>'+count+'</b>')+'</p>'+
          (selected==='price'?priceNote():'')+
          (!one&&!state.tested?'<p class="warn">Вы ещё не делали тест на одном товаре. Рекомендуем сначала нажать «Тест: 1 товар».</p>':'')+
          '<p><small>Режим: совместимый — эта вкладка будет сама открывать карточки товаров. Не закрывайте её до конца.</small></p>'});
      if(!ok)return;
      if(busy||moving||fastActive.size||state.running)return;
    }
    if(!claim())return;
    const ongoing=state.index>=0&&!!current()&&!TERMINAL.has(current().status);
    if(!ongoing){state.index=nextPending();state.phase='open';}
    if(state.index<0){release();return toast('Все ссылки обработаны. Загрузите новый Excel.');}
    const row=current();
    if(pendingAction && !row.action)row.action=pendingAction;
    state.mode=one?'one':'batch';
    state.runCount=0;
    if(!row.action)row.action=state.action;
    state.running=true;state.paused=false;state.owner=tabId;
    state.run={at:Date.now(),base:processedCount()};
    if(!state.started)state.started=now();
    log('info',(one?'Тест одного товара':'Массовая обработка')+' запущен(а). Действие: '+actionName(row.action)+'.',row);
    schedule();
  }

  async function reset() {
    if (!canEdit()) return;
    if (!await ask({title:'Очистить очередь и журнал?',danger:true,ok:'Очистить',
      html:'<p>Будут удалены загруженный файл, результаты и журнал для <b>'+esc(DOMAIN)+'</b>.</p>'+
        '<p>На сайте ничего не меняется: товары, уже перемещённые в корзину или изменённые, такими и останутся. Если нужен отчёт — сначала скачайте его.</p>'})) return;
    release();
    const previousSettings={...state.settings};
    state=defaults();state.settings=Object.assign(state.settings,previousSettings);
    book=null;fileName='';excelColumn=-1;priceColumn=-1;nameColumn=-1;
    $('#file').value='';
    $('#filename').textContent='Файл не выбран';
    $('#mapping').classList.add('hidden');
    persist();
    setTab('import');
    toast('Очередь и журнал очищены.');
  }
  // Put rows with errors / "not found" back into the queue without a new import.
  async function retryProblems(){
    if(!canEdit())return;
    const list=state.rows.filter(r=>r.status==='failed'||r.status==='not_found');
    if(!list.length)return toast('Нет товаров с ошибками.');
    const unconfirmed=state.rows.filter(r=>r.status==='unconfirmed').length;
    if(!await ask({title:'Повторить товары с ошибками?',ok:'Вернуть в очередь',
      html:'<p>В очередь вернутся <b>'+list.length+'</b> товаров со статусами «Ошибка» и «Не найден». Затем нажмите «Продолжить».</p>'+
        (unconfirmed?'<p class="warn">«Не подтверждено» ('+unconfirmed+') не повторяется: изменение могло уже сохраниться. Проверьте такие товары вручную.</p>':'')}))return;
    for(const r of list){
      r.status='pending';r.message='Повтор после ошибки.';r.finished='';r.openAttempts=0;r.fastStage='';r.check=null;
    }
    state.index=-1;state.phase='idle';state.pending=null;state.paused=true;
    log('info','Повтор: '+list.length+' товаров с ошибками возвращены в очередь.');
    filter='pending';sessionStorage.setItem(PREFIX+':ui:filter',filter);
    setTab('queue');
  }
  function sheetRows() {
    const name = book?.SheetNames[Number($('#sheet').value)];
    return name ? XLSX.utils.sheet_to_json(book.Sheets[name],
      {header:1,raw:false,defval:'',blankrows:true}) : [];
  }
  const headerKey = x => normalized(x).replace(/[\s\-]+/g,'_');
  const NAME_HEADERS=['name','title','post_title','product_name','new_name','название','новое_название','название_товара','наименование'];
  let nameTouched=false; // user changed the name switch/column by hand for the current file
  const LINK_HEADERS=['product_link','link','url','ссылка','ссылка_на_товар'];
  const ID_HEADERS=['id','product_id','post_id','id_товара','ид','товар_id'];
  // product_link wins; otherwise a plain ID column is turned into an editor link.
  function findColumn(head){
    const keys=head.map(headerKey);
    let col=keys.findIndex(h=>LINK_HEADERS.includes(h));
    if(col>=0)return {col,kind:'link'};
    col=keys.findIndex(h=>ID_HEADERS.includes(h));
    return {col,kind:col>=0?'id':'link'};
  }
  function linkCell(data,r,c,kind=columnKind) {
    const shown=clean(data[r]?.[c]);
    if(kind==='id'){
      const id=shown.replace(/\.0+$/,'');
      return idValid(id)?location.origin+'/wp-admin/post.php?post='+id+'&action=edit':shown;
    }
    const sheet=book.Sheets[book.SheetNames[Number($('#sheet').value)]];
    const target=clean(sheet[XLSX.utils.encode_cell({r,c})]?.l?.Target);
    return /^https?:\/\//i.test(shown)||shown.startsWith('/wp-admin/')?shown:(target||shown);
  }
  function fillMapping() {
    const isPrice=draftAction==='price';
    $('#priceColumnWrap').classList.toggle('hidden',!isPrice||!draftDoPrice);
    $('#priceColumn').classList.toggle('hidden',!isPrice||!draftDoPrice);
    if(!book){
      excelColumn=-1;priceColumn=-1;nameColumn=-1;
      $('#load').disabled=true;
      return;
    }
    const rows=sheetRows(),head=rows[0]||[];
    const found=findColumn(head),col=found.col;
    excelColumn=col;columnKind=found.kind;
    $('#linkColumn').textContent=col<0?'Не найдена: нужна колонка product_link или ID.':
      (found.kind==='id'?'ID товара — «'+clean(head[col])+'» (колонка '+(col+1)+')':
        'Ссылки — «'+clean(head[col])+'» (колонка '+(col+1)+')');
    $('#linkColumn').className=col<0?'bad':'';
    const select=$('#priceColumn'),previous=select.value;
    select.innerHTML='<option value="">Выберите колонку с ценой...</option>'+
      head.map((h,i)=>'<option value="'+i+'">'+esc(h||'Колонка '+(i+1))+'</option>').join('');
    const names=['price','_regular_price','regular_price','цена','цена_игры','стоимость','цена_товара','price_€','regular_price_(€)','new_price','новая_цена'];
    const suggested=head.map(headerKey).findIndex(h=>names.includes(h));
    let selected=previous!=='' && head[Number(previous)]!==undefined ? Number(previous) :
      suggested>=0?suggested:(head.length===2&&col>=0?1-col:-1);
    if(selected===col)selected=-1;
    select.value=selected>=0?String(selected):'';
    priceColumn=isPrice&&draftDoPrice?selected:-1;
    const nameSelect=$('#nameColumn'),previousName=nameSelect.value;
    nameSelect.innerHTML='<option value="">Выберите колонку с названием...</option>'+
      head.map((h,i)=>'<option value="'+i+'">'+esc(h||'Колонка '+(i+1))+'</option>').join('');
    const nameSuggested=head.map(headerKey).findIndex(h=>NAME_HEADERS.includes(h));
    let nameSelected=previousName!==''&&head[Number(previousName)]!==undefined?Number(previousName):nameSuggested;
    if(nameSelected===col||(draftDoPrice&&nameSelected===selected))nameSelected=-1;
    nameSelect.value=nameSelected>=0?String(nameSelected):'';
    if(!nameTouched)draftDoName=nameSuggested>=0&&nameSelected>=0;
    nameColumn=isPrice&&draftDoName?nameSelected:-1;
    $('#doName').checked=draftDoName;
    $('#nameColumnWrap').classList.toggle('hidden',!isPrice||!draftDoName);
    $('#nameColumn').classList.toggle('hidden',!isPrice||!draftDoName);
    const body=rows.slice(1).filter(r=>r.some(c=>clean(c)));
    $('#preview').innerHTML=col<0?'<span class="bad">В первой строке Excel нужен заголовок product_link или ID. Скачайте шаблон — там всё уже подписано.</span>':
      '<b>Строк с данными: '+body.length+'.</b> Первые строки:<br>'+
      rows.slice(1,6).map((r,i)=>'Строка '+(i+2)+': '+esc(clean(linkCell(rows,i+1,col)))+
        (isPrice&&priceColumn>=0?' · цена <b>'+esc(clean(r[priceColumn])||'не меняется')+'</b>':'')+
        (isPrice&&nameColumn>=0?' · название <b>'+esc(clean(r[nameColumn])||'не меняется')+'</b>':'')).join('<br>')+
      (isPrice&&!draftDoPrice&&!draftDoName?'<br><span class="bad">Отметьте, что менять: цену, название или оба.</span>':'')+
      (isPrice&&draftDoName&&nameColumn<0?'<br><span class="bad">Выберите колонку с новым названием.</span>':'');
    render();
  }

  async function readExcel(file) {
    if (!file || !canEdit()) return;
    try {
      if (typeof XLSX==='undefined')throw new Error('Библиотека XLSX недоступна.');
      if (file.size>25*1024*1024)throw new Error('Максимальный размер файла — 25 МБ.');
      book=XLSX.read(await file.arrayBuffer(),{type:'array'});
      fileName=file.name;nameTouched=false;
      $('#filename').textContent=file.name + ' · листов: ' + book.SheetNames.length;
      $('#sheet').innerHTML=book.SheetNames.map((name,i)=>'<option value="'+i+'">'+esc(name)+'</option>').join('');
      $('#mapping').classList.remove('hidden');
      fillMapping();
      setTab('import');
    } catch (e) {log('error','Не удалось прочитать Excel: '+e.message);toast('Не удалось прочитать Excel: '+e.message);}
  }
  async function importQueue(){
    if(!book||!canEdit())return;
    if(!ACTIONS.includes(draftAction))return toast('Сначала выберите, что сделать с товарами (шаг 1).');
    const data=sheetRows(),{col,kind}=findColumn(data[0]||[]);
    if(col<0)return toast('В первой строке Excel нужна колонка product_link или ID.');
    columnKind=kind;
    const isPrice=draftAction==='price',chosenPrice=$('#priceColumn').value;
    const doPrice=isPrice&&draftDoPrice,doName=isPrice&&draftDoName;
    if(isPrice&&!doPrice&&!doName)return toast('Отметьте, что менять: цену, название или оба.');
    const pc=doPrice && chosenPrice!==''?Number(chosenPrice):-1;
    if(doPrice&&(pc<0||pc===col||!Number.isInteger(pc)))
      return toast('Для изменения цены выберите колонку с ценой.');
    const chosenName=$('#nameColumn').value;
    const nc=doName&&chosenName!==''?Number(chosenName):-1;
    if(doName&&(nc<0||!Number.isInteger(nc)))return toast('Для замены названия выберите колонку с названием.');
    if(nc>=0&&(nc===col||nc===pc))
      return toast('Колонка названия не может совпадать с колонкой товаров или цены.');
    const seen=new Set(),rows=[];
    for(let i=1;i<data.length;i++){
      const raw=clean(linkCell(data,i,col,kind));
      if(!raw && !(pc>=0&&clean(data[i]?.[pc])) && !(nc>=0&&clean(data[i]?.[nc])))continue;
      const rawPrice=pc>=0?clean(data[i]?.[pc]):'';
      // With both switches on, an empty price cell means «only the name» for this row.
      const setPrice=doPrice&&!(doName&&!rawPrice&&clean(data[i]?.[nc]));
      const row={excelRow:i+1,productLink:raw,id:'',name:'',status:'pending',
        message:'',foundName:'',wpPostId:'',finished:'',action:draftAction,
        setPrice:isPrice?setPrice:undefined,clearSale:setPrice&&draftClearSale,
        rawPrice,price:'',cents:null,before:'',after:'',
        newName:nc>=0?titleText(data[i]?.[nc]):'',nameBefore:'',nameAfter:''};
      try{
        const p=parseProductLink(raw);
        row.productLink=p.url;row.id=p.id;
        if(isPrice&&setPrice){
          const result=parseRegularPrice(row.rawPrice);
          row.price=result.value;row.cents=result.cents;
        }
        if(isPrice&&!setPrice&&!row.newName)throw new Error('Пустая ячейка названия — менять нечего.');
        if(seen.has(row.id))throw new Error('Дубликат: товар ID '+row.id+' уже есть выше в файле.');
        seen.add(row.id);
      }catch(e){row.status='skipped';row.message=e.message;}
      rows.push(row);
    }
    if(!rows.length)return toast('В файле нет строк с товарами.');
    const good=rows.filter(r=>r.status==='pending').length;
    if(!good)return toast('Нет корректных ссылок на товары сайта '+DOMAIN+'. Проверьте, что ссылки ведут на этот сайт.');
    if(state.rows.length&&!await ask({title:'Заменить текущую очередь?',ok:'Заменить',
      html:'<p>Сейчас в очереди <b>'+state.rows.length+'</b> товаров (файл «'+esc(state.filename)+'»). Её результаты и журнал будут заменены.</p><p>Если нужен отчёт по ней — сначала нажмите «↓ Отчёт Excel».</p>'}))return;
    if(!canEdit())return;
    const chosenSettings={...state.settings};
    state=defaults();state.action=draftAction;state.clearSale=doPrice&&draftClearSale;
    state.doPrice=doPrice;state.doName=doName;
    state.settings=Object.assign(state.settings,chosenSettings);state.filename=fileName;state.sheet=book.SheetNames[Number($('#sheet').value)];state.rows=rows;
    for(const r of rows){
      if(r.status!=='skipped')continue;
      state.logs.push({time:now(),level:'warn',id:r.id,row:r.excelRow,
        message:'Пропуск строки '+r.excelRow+' ('+(r.productLink||'пусто')+'): '+r.message});
    }
    if(state.logs.length>MAX_LOGS)state.logs.splice(0,state.logs.length-MAX_LOGS);
    log('info','Импорт '+fileName+': '+rows.length+' строк, к обработке '+good+', пропущено '+(rows.length-good)+'. Действие: '+actionName(state.action)+
      (isPrice?'; цена: '+(doPrice?'колонка «'+clean(data[0]?.[pc])+'», Sale price '+(state.clearSale?'очищается':'не меняется'):'не меняется')+
        '; название: '+(doName?'колонка «'+clean(data[0]?.[nc])+'»':'не меняется'):'')+'.');
    filter='all';$('#filter').value='all';
    sessionStorage.setItem(PREFIX+':ui:filter','all');
    setTab('queue');
    toast('Загружено '+good+' товаров'+(rows.length-good?', пропущено '+(rows.length-good)+' (причины — фильтр «Пропущено»)':'')+'. Следующий шаг — «Проверить на сайте».');
  }

  // === Проверка на сайте до изменений: только GET, ничего не сохраняется ===
  const STATUS_NAMES={publish:'опубликован',draft:'черновик',pending:'на проверке',private:'приватный',trash:'в корзине',future:'запланирован'};
  async function preflight(){
    if(checkJob){checkJob.cancel=true;return;}
    if(!canEdit())return;
    const rows=state.rows.filter(r=>r.status==='pending');
    if(!rows.length)return toast('Нет ожидающих товаров для проверки.');
    checkJob={cancel:false,done:0,total:rows.length};render();
    let next=0,authError='';
    const inspect=async r=>{
      try{
        const {doc}=await fastRequest(r.productLink);
        const id=clean(doc.querySelector('#post_ID,input[name="post_ID"]')?.value);
        const type=clean(doc.querySelector('#post_type,input[name="post_type"]')?.value)||
          (doc.body?.classList.contains('post-type-product')?'product':'');
        if(id!==r.id||type!=='product'){
          r.check={missing:true,reason:'по ссылке открылся не товар ID '+r.id+(type?' (тип '+type+', ID '+(id||'—')+')':'')};
          return;
        }
        const vis=privateVisibility(doc);
        const status=clean(doc.querySelector('#original_post_status,#post_status')?.value);
        r.foundName=clean(doc.querySelector('#title,input[name="post_title"]')?.value)||r.foundName;
        r.check={status:vis.isPrivate&&status!=='trash'?'private':status,
          title:clean(doc.querySelector('#title,input[name="post_title"]')?.value),
          regular:clean(doc.querySelector('#_regular_price')?.value),
          sale:clean(doc.querySelector('#_sale_price')?.value),
          sep:priceDecimal(doc)};
      }catch(e){
        const message=String(e?.message||e);
        if(/авторизац|войти|wp-login/i.test(message)||[401,403].includes(e?.httpStatus)){authError=message;checkJob.cancel=true;return;}
        if(/^WordPress:/.test(message)||e?.httpStatus===404)r.check={missing:true,reason:message};
        else r.check={error:message};
      }finally{
        checkJob.done++;scheduleRender(250);
      }
    };
    await Promise.all(Array.from({length:Math.min(5,rows.length)},async()=>{
      while(!checkJob.cancel&&next<rows.length)await inspect(rows[next++]);
    }));
    const cancelled=checkJob.cancel;
    checkJob=null;
    let missing=0,same=0,change=0,errors=0;
    for(const r of rows){
      const c=r.check;if(!c)continue;
      if(c.missing){r.status='not_found';r.message='Проверка: '+c.reason;r.finished=now();missing++;}
      else if(c.error)errors++;
      else if(checkNoop(r))same++;
      else change++;
    }
    if(!cancelled)state.checked=now();
    log(missing||errors?'warn':'ok','Проверка на сайте'+(cancelled?' (прервана)':'')+': изменится '+change+', уже как нужно '+same+
      ', не найдено '+missing+(errors?', не удалось проверить '+errors:'')+'. На сайте ничего не менялось.');
    if(authError)toast('Проверка остановлена: '+authError+' Войдите в WordPress и повторите.');
    else toast((cancelled?'Проверка прервана. ':'Проверка закончена. ')+'Изменится: '+change+', уже как нужно: '+same+', не найдено: '+missing+
      (errors?', не удалось проверить: '+errors:'')+'. Колонка «Сейчас → станет» — в очереди.');
    filter='all';$('#filter').value='all';setTab('queue');
  }
  // True when the product already matches the task (the run will skip it).
  function checkNoop(r){
    const c=r.check;if(!c||c.missing||c.error)return false;
    if(r.action==='trash')return c.status==='trash';
    if(r.action==='private')return c.status==='private';
    let same=!doesPrice(r);
    if(!same){try{same=parseRegularPrice(c.regular).cents===r.cents;}catch{}}
    return same&&(!doesSale(r)||!c.sale)&&(!doesName(r)||sameTitle(c.title,r.newName));
  }
  function checkText(r){
    const c=r.check;if(!c)return '';
    if(c.missing)return '';
    if(c.error)return '<small class="warnText">Не удалось проверить: '+esc(c.error)+'</small>';
    const st=STATUS_NAMES[c.status]||c.status||'—';
    let text;
    if(r.action==='trash')text=c.status==='trash'?'Уже в корзине — изменений не будет':'Сейчас: '+st+' → <b>в корзину</b>';
    else if(r.action==='private')text=c.status==='private'?'Уже приватный — изменений не будет':
      c.status==='trash'?'<span class="bad">Товар в корзине — сделать приватным нельзя</span>':'Сейчас: '+st+' → <b>приватный</b>';
    else{
      const newName=doesName(r)?titleText(r.newName):'';
      const nameChange=newName&&!sameTitle(c.title,newName);
      if(checkNoop(r))text=(doesPrice(r)?'Цена уже '+esc(c.regular)+(newName?', название уже такое':''):'Название уже такое')+
        ' — изменений не будет';
      else text=(doesPrice(r)?'Цена: '+esc(c.regular||'пусто')+' → <b>'+esc(formatPrice(r.cents,c.sep||','))+'</b>'+
          (c.sale?(doesSale(r)?' · скидка '+esc(c.sale)+' → <b>убрать</b>':' · скидка '+esc(c.sale)+' остаётся'):''):
          'Цена не меняется ('+esc(c.regular||'пусто')+')')+
        (nameChange?'<br>Название: '+esc(c.title||'пусто')+' → <b>'+esc(newName)+'</b>':'');
    }
    return '<small class="checkText">'+text+'</small>';
  }
  function report(){
    if(!state.rows.length)return toast('Очередь пуста.');
    if(typeof XLSX==='undefined')return toast('Библиотека XLSX недоступна.');
    const cols=['Строка Excel','product_link','ID из ссылки','Название на сайте','Действие',
      'Цена из Excel','Нормализованная цена','Regular до','Regular после',
      'Sale до','Sale после','Название из Excel','Название до','Название после','Режим','Поток','Время (с)','Статус','Комментарий','Завершено'];
    const line=r=>[r.excelRow,r.productLink,r.id,r.foundName,actionName(r.action||state.action),
      r.rawPrice||'',r.price||'',r.before||'',r.after||'',
      r.saleBefore||'',r.saleAfter??'',r.newName||'',r.nameBefore||'',r.nameAfter||'',
      r.fastWorker?'Быстрый':'Совместимый',r.fastWorker||'',
      r.elapsedMs!=null?Number((r.elapsedMs/1000).toFixed(2)):'',rowLabel(r),r.message,r.finished];
    const wb=XLSX.utils.book_new();
    const add=(name,rows)=>{
      const ws=XLSX.utils.aoa_to_sheet([cols,...rows.map(line)]);
      ws['!cols']=[{wch:13},{wch:95},{wch:18},{wch:40},{wch:25},{wch:20},{wch:20},{wch:16},{wch:16},{wch:16},{wch:16},{wch:40},{wch:40},{wch:40},{wch:15},{wch:10},{wch:13},{wch:22},{wch:95},{wch:25}];
      XLSX.utils.book_append_sheet(wb,ws,name);
    };
    add('Все товары',state.rows);
    add('Удалено',state.rows.filter(r=>r.status==='done'&&r.action==='trash'));
    add('Цена и название',state.rows.filter(r=>r.status==='done'&&r.action==='price'));
    add('Без изменений',state.rows.filter(r=>r.status==='unchanged'));
    add('Приватные',state.rows.filter(r=>r.status==='done'&&r.action==='private'));
    add('Не найдено',state.rows.filter(r=>r.status==='not_found'));
    add('Не подтверждено',state.rows.filter(r=>r.status==='unconfirmed'));
    add('Ошибки обработки',state.rows.filter(r=>r.status==='failed'));
    add('Пропущено',state.rows.filter(r=>r.status==='skipped'));
    const ws=XLSX.utils.aoa_to_sheet([['Время','Уровень','ID','Строка','Сообщение'],
      ...state.logs.map(x=>[x.time,x.level,x.id,x.row,x.message])]);
    ws['!cols']=[{wch:26},{wch:14},{wch:20},{wch:14},{wch:100}];
    XLSX.utils.book_append_sheet(wb,ws,'Журнал');
    const safe=(state.filename||'products').replace(/\.(xlsx|xls|csv)$/i,'').replace(/[\\/:*?"<>|]/g,'_');
    XLSX.writeFile(wb,safe+'_'+DOMAIN+'_steam_site_editor_result.xlsx');
    log('info','Отчёт по ссылкам product_link скачан.');
  }
  function downloadLog() {
    const text=state.logs.map(x=>[new Date(x.time).toLocaleString('ru-RU'),x.level,
      'ID '+(x.id||'—'),x.message].join(' | ')).join('\n');
    const blob=new Blob([text],{type:'text/plain;charset=utf-8'});
    const url=URL.createObjectURL(blob),a=document.createElement('a');
    a.href=url;a.download='steam_site_editor_log_'+DOMAIN+'.txt';a.click();
    setTimeout(()=>URL.revokeObjectURL(url),1000);
  }

  // Shared price input normalization for the unified Price action.
  function parseRegularPrice(input){
    const raw=clean(input).replace(/[\u00A0\u202F\u2009]/g,' ');
    if(!raw)throw new Error('Цена отсутствует.');
    let number=raw.replace(/\b(?:EUR|USD|GBP|RUB|UAH|PLN|CHF|CAD|AUD|TRY|KZT|euro|euros)\b/gi,'')
      .replace(/[€$£₽₴₺₸¥₹₪]/g,'').replace(/\s+/g,'');
    if(!/^\d[\d,.]*$/.test(number))throw new Error('Недопустимый формат цены: '+raw.slice(0,90));
    const dots=(number.match(/\./g)||[]).length,commas=(number.match(/,/g)||[]).length;
    let whole=number,fract='';
    if(dots&&commas){
      const pos=Math.max(number.lastIndexOf('.'),number.lastIndexOf(','));
      whole=number.slice(0,pos).replace(/[.,]/g,'');
      fract=number.slice(pos+1);
      if(!/^\d{1,2}$/.test(fract))throw new Error('Ожидается максимум 2 цифры после запятой.');
    }else if(dots||commas){
      const separator=commas?',':'.';
      const pieces=number.split(separator);
      const tail=pieces[pieces.length-1];
      if(pieces.length===2&&tail.length<=2&&tail.length>=1){
        whole=pieces[0];fract=tail;
      }else if(pieces.length>=2&&pieces.slice(1).every(p=>p.length===3)&&
        pieces[0].length>=1&&pieces[0].length<=3){
        whole=pieces.join('');
      }else if(pieces.length>2&&/^\d{1,2}$/.test(tail)&&
        pieces.slice(1,-1).every(p=>p.length===3)){
        whole=pieces.slice(0,-1).join('');fract=tail;
      }else throw new Error('Неоднозначное число: '+raw.slice(0,90));
    }
    if(!/^\d+$/.test(whole)||fract&&!/^\d{1,2}$/.test(fract))
      throw new Error('Некорректная цена.');
    whole=whole.replace(/^0+(?=\d)/,'');
    const cents=Number(whole)*100+Number(fract.padEnd(2,'0')||'0');
    if(!Number.isSafeInteger(cents))throw new Error('Слишком большая цена.');
    return {value:whole+(fract?','+fract.padEnd(2,'0'):''),cents};
  }
  // WooCommerce prints its price decimal separator (Settings → General) as
  // "mon_decimal_point" in the admin scripts. A wrong separator can turn 18,60 into 1860.
  function priceDecimal(doc){
    for(const script of doc.querySelectorAll('script:not([src])')){
      const m=(script.textContent||'').match(/"mon_decimal_point"\s*:\s*"([.,])"/);
      if(m)return m[1];
    }
    return '';
  }
  function formatPrice(cents,sep){
    const whole=Math.floor(cents/100),fract=cents%100;
    return fract?whole+sep+String(fract).padStart(2,'0'):String(whole);
  }


  // === Fast mode: bounded same-origin fetch workers; no page navigation or image loading. ===
  function fastSave(critical=false) {
    if(critical){
      clearTimeout(fastSaveTimer);fastSaveTimer=null;
      state.updated=now();GM_setValue(KEY,state);
    }else if(!fastSaveTimer){
      fastSaveTimer=setTimeout(()=>{
        fastSaveTimer=null;state.updated=now();GM_setValue(KEY,state);
      },160);
    }
    if(!fastPaintTimer){
      fastPaintTimer=setTimeout(()=>{
        fastPaintTimer=null;
        try{render();}catch(e){console.error('[Steam Site Editor: fast UI]',e);}
      },250);
    }
  }
  function fastLog(level,message,row,critical=false){
    state.logs.push({time:now(),level,id:row?.id||'',row:row?.excelRow||'',message});
    if(state.logs.length>MAX_LOGS)state.logs.splice(0,state.logs.length-MAX_LOGS);
    fastSave(critical);
  }
  function fastReadyToWrite(row) {
    return state.running && state.owner===tabId && ownLease() &&
      fastActive.has(row.id);
  }
  function fastNoWriteOnPause(row) {
    if(fastReadyToWrite(row))return false;
    row.status='pending';row.fastStage='';row.message='Пауза до сохранения: товар не изменён.';
    fastLog('info','ID '+row.id+': остановлено до отправки изменений.',row,true);
    return true;
  }
  function fastFinish(row,status,message,elapsed=0){
    if(TERMINAL.has(row.status))return;
    row.status=status;row.message=message;row.fastStage='';
    row.finished=now();row.elapsedMs=Math.round(elapsed);
    state.runCount++;
    fastLog(status==='done'||status==='unchanged'?'ok':
      status==='failed'?'error':'warn',
      '['+actionName(row.action)+'] '+message+
      (elapsed?' ('+(elapsed/1000).toFixed(2)+' с)':''),row);
    if(state.mode==='one'&&state.runCount>=1){
      state.running=false;state.paused=true;state.tested=true;
      fastLog('info','Тест одного товара завершён. Остальная очередь не затронута.',row,true);
      notifyDone(true);
    }
  }
  function fastUrlAllowed(raw){
    const u=new URL(raw,location.href);
    if(u.origin!==location.origin||!u.pathname.startsWith('/wp-admin/')||
      u.username||u.password)throw new Error('Переход за пределы текущего wp-admin заблокирован.');
    return u;
  }
  function fastSanitizeMedia(html){
    const rawBlocks=/(<textarea\b[^>]*>[\s\S]*?<\/textarea\s*>|<script\b[^>]*>[\s\S]*?<\/script\s*>|<style\b[^>]*>[\s\S]*?<\/style\s*>|<template\b[^>]*>[\s\S]*?<\/template\s*>)/gi;
    return String(html).split(rawBlocks).map(part=>{
      if(/^<(?:textarea|script|style|template)\b/i.test(part))return part;
      return part.replace(/<img\b[^>]*>/gi,'')
        .replace(/<source\b[^>]*>/gi,'')
        .replace(/<iframe\b[^>]*>[\s\S]*?<\/iframe\s*>/gi,'')
        .replace(/<video\b[^>]*>[\s\S]*?<\/video\s*>/gi,'');
    }).join('');
  }
  async function fastRequest(url,options={}) {
    const u=fastUrlAllowed(url);
    const controller=new AbortController();
    const timeout=setTimeout(()=>controller.abort(),30000);
    let response;
    try{
      response=await fetch(u.href,{credentials:'same-origin',redirect:'follow',
        cache:'no-store',signal:controller.signal,...options});
      const redirected=new URL(response.url||u.href,location.href);
      if(redirected.origin!==location.origin||redirected.pathname.endsWith('/wp-login.php'))
        throw new Error('Требуется авторизация WordPress (redirect за пределы wp-admin).');
      const final=fastUrlAllowed(redirected.href);
      if(!response.ok){
        const ex=new Error('HTTP '+response.status+' при запросе '+u.pathname);
        ex.httpStatus=response.status;throw ex;
      }
      const mime=response.headers?.get('content-type')||'';
      if(mime&&!/(html|text\/plain|application\/xhtml)/i.test(mime))
        throw new Error('Неожиданный тип ответа: '+mime);
      const html=await response.text();
      // Strip resource elements BEFORE parsing, but DO NOT alter markup in
      // <textarea> (product description), scripts, styles or <template>.
      const doc=new DOMParser().parseFromString(fastSanitizeMedia(html),'text/html');
      if(doc.querySelector('#loginform'))
        throw new Error('Требуется войти в WordPress.');
      const die=doc.querySelector('.wp-die-message');
      if(die)throw new Error('WordPress: '+clean(die.textContent).slice(0,200));
      return {doc,url:final,response};
    }finally{clearTimeout(timeout);}
  }
  function fastEditor(row,doc) {
    const form=doc.querySelector('form#post');
    const id=clean(doc.querySelector('#post_ID,input[name="post_ID"]')?.value);
    const type=clean(doc.querySelector('#post_type,input[name="post_type"]')?.value)||
      (doc.body?.classList.contains('post-type-product')?'product':'');
    if(id!==row.id||type!=='product')
      throw new Error('ID или тип товара не совпадает: ожидался product '+row.id+
        ', получено '+(type||'—')+' '+(id||'—')+'.');
    if(!form)throw new Error('На странице отсутствует форма form#post.');
    const editpost=form.querySelector('input[name="action"][value="editpost"]');
    const nonce=form.querySelector('input[name="_wpnonce"]');
    const button=form.querySelector('#publish');
    const label=clean(button?.value||button?.textContent);
    if(!editpost||!nonce?.value||!button||button.disabled||
      !/^(?:update|обновить)$/i.test(label))
      throw new Error('Не подтверждены безопасная форма editpost, nonce или кнопка Update.');
    const action=fastUrlAllowed(new URL(form.getAttribute('action')||'post.php',row.productLink).href);
    if(action.pathname!=='/wp-admin/post.php')
      throw new Error('Отправка формы вне /wp-admin/post.php запрещена.');
    if(form.getAttribute('method')?.toLowerCase()!=='post')
      throw new Error('Форма не использует метод POST.');
    return {form,action:action.href,button};
  }
  function fastPayload(row,editor){
    const data=new FormData(editor.form);
    if(clean(data.get('post_ID'))!==row.id||
      clean(data.get('action'))!=='editpost'||!clean(data.get('_wpnonce')))
      throw new Error('Поля ID, action или nonce в форме не совпадают.');
    data.set('save',clean(editor.button.value)||'Update');
    return data;
  }
  function fastPrepareSubmission(row){
    row.fastStage='submitted';row.status='saving';
    row.message='Запрос на сохранение отправляется; повторно не отправлять.';
    fastLog('info','ID '+row.id+': этап сохранения, установлен контроль от повторного Update/Trash.',row,true);
  }
  function fastResultDoc(row,doc,kind){
    const id=clean(doc.querySelector('#post_ID,input[name="post_ID"]')?.value);
    const type=clean(doc.querySelector('#post_type,input[name="post_type"]')?.value)||
      (doc.body?.classList.contains('post-type-product')?'product':'');
    if(id!==row.id||type!=='product')return {confirmed:false,reason:'нет редактора с ожидаемым ID'};
    if(kind==='price')return priceResult(row,doc);
    const info=privateVisibility(doc);
    return info.id===row.id&&info.type==='product'&&info.isPrivate?
      {confirmed:true,detail:'Visibility Private'}:
      {confirmed:false,reason:'сохранённая Visibility не подтверждена'};
  }
  async function fastVerifySaved(row,postResult,kind){
    let result=fastResultDoc(row,postResult.doc,kind);
    if(result.confirmed)return result;
    // The POST response may be a short/partial admin reply; exactly one read-only fallback.
    const verify=await fastRequest(row.productLink);
    result=fastResultDoc(row,verify.doc,kind);
    return result;
  }
  function fastTrashEvidence(row,result){
    const u=result.url,ids=u.searchParams.get('ids'),trashed=u.searchParams.get('trashed');
    if(ids&&ids.split(/[,\s]+/).some(id=>id&&id!==row.id))
      return {confirmed:false,reason:'в URL перенаправления указан другой ID: '+ids};
    if(u.pathname==='/wp-admin/edit.php'&&trashed==='1'&&(!ids||ids.split(/[,\s]+/).includes(row.id)))
      return {confirmed:true,reason:'WordPress trashed=1'+(ids?' ID '+ids:'')};
    const notices=Array.from(result.doc.querySelectorAll('.notice-success,.updated,#message'))
      .map(x=>clean(x.textContent)).filter(Boolean);
    const evidence=notices.find(t=>/(?:moved|sent|put).{0,90}trash|trash.{0,90}(?:moved|sent|put)|перемещен.{0,60}корзин|отправлен.{0,60}корзин/i.test(t));
    if(u.pathname==='/wp-admin/edit.php'&&evidence)
      return {confirmed:true,reason:evidence.slice(0,150)};
    return {confirmed:false,reason:'нет подтверждения Trash в ответе WordPress'};
  }
  async function fastProcess(row,worker) {
    const started=performance.now();
    let stage='read';
    try{
      row.fastWorker=worker;row.fastStage='loading';row.status='opening';
      row.message='Поток '+worker+': получаем HTML без картинок.';
      fastLog('info','Поток '+worker+' · ID '+row.id+': GET редактора, без отображения страницы и загрузки изображений.',row);
      const opened=await fastRequest(row.productLink);
      const doc=opened.doc;
      // Check exact URL/product identity before touching any product.
      const hiddenId=clean(doc.querySelector('#post_ID,input[name="post_ID"]')?.value);
      const type=clean(doc.querySelector('#post_type,input[name="post_type"]')?.value)||
        (doc.body?.classList.contains('post-type-product')?'product':'');
      if(hiddenId!==row.id||type!=='product')
        throw new Error('Неверная карточка товара: '+type+' '+hiddenId+' (ожидался '+row.id+').');
      row.foundName=clean(doc.querySelector('#title,input[name="post_title"]')?.value)||'';
      if(row.action==='trash'){
        const anchor=doc.querySelector('#delete-action a.submitdelete.deletion')||
          doc.querySelector('#delete-action a.submitdelete');
        const link=safeTrashLink(anchor,row);
        if(!link)throw new Error('Неверная или отсутствующая ссылка Trash с ID и nonce.');
        if(fastNoWriteOnPause(row))return;
        fastPrepareSubmission(row);
        stage='write';
        const res=await fastRequest(link);
        const confirmation=fastTrashEvidence(row,res);
        fastFinish(row,confirmation.confirmed?'done':'unconfirmed',
          confirmation.confirmed?'Товар ID '+row.id+' перемещён в Trash. '+confirmation.reason:
          'Trash отправлен, но результат не подтверждён: '+confirmation.reason,
          performance.now()-started);
        return;
      }
      const editor=fastEditor(row,doc);
      const payload=fastPayload(row,editor);
      if(row.action==='price'){
        const setPrice=doesPrice(row),clearSale=doesSale(row),newName=doesName(row)?titleText(row.newName):'';
        const field=editor.form.querySelector('#_regular_price');
        const sale=editor.form.querySelector('#_sale_price');
        const title=editor.form.querySelector('input[name="post_title"]');
        if(setPrice&&(!field||field.disabled||field.name!=='_regular_price'))
          throw new Error('Отсутствует редактируемое поле _regular_price.');
        if(clearSale&&(!sale||sale.disabled||sale.name!=='_sale_price'))
          throw new Error('Отсутствует редактируемое поле _sale_price; изменение цены остановлено.');
        if(newName&&(!title||title.disabled))
          throw new Error('Отсутствует редактируемое поле названия post_title; изменение остановлено.');
        const taskError=rowTaskError(row);
        if(taskError)throw new Error(taskError);
        row.before=clean(field?.value);
        row.saleBefore=clean(sale?.value);
        if(newName)row.nameBefore=clean(title.value);
        const cmp=priceCompare(row,row.before,row.saleBefore,row.nameBefore,doc);
        if(cmp.noop){
          row.after=row.before;row.saleAfter=row.saleBefore;
          if(newName)row.nameAfter=row.nameBefore;
          return fastFinish(row,'unchanged',unchangedText(row),performance.now()-started);
        }
        if(setPrice)payload.set('_regular_price',cmp.value);
        if(clearSale)payload.set('_sale_price','');
        if(newName&&!cmp.nameMatches)payload.set('post_title',newName);
        fastLog('info','Поток '+worker+' · ID '+row.id+': '+planText(row,cmp),row);
      }else if(row.action==='private'){
        const info=privateVisibility(doc);
        if(info.isPrivate)
          return fastFinish(row,'done','Товар уже Private; Update не требуется.',performance.now()-started);
        if(!editor.form.querySelector('#visibility-radio-private'))
          throw new Error('Нет переключателя Visibility Private; быстрый POST отменён.');
        payload.set('visibility','private');
        payload.set('post_status','private');
        payload.set('post_password','');
        fastLog('info','Поток '+worker+' · ID '+row.id+': меняем Visibility на Private.',row);
      }else throw new Error('Неизвестное действие '+row.action+'.');
      if(fastNoWriteOnPause(row))return;
      fastPrepareSubmission(row);
      stage='write';
      const res=await fastRequest(editor.action,{method:'POST',body:payload});
      row.fastStage='verifying';stage='verify';
      fastLog('info','ID '+row.id+': Update отправлен; сверяем результат.',row);
      const confirmation=await fastVerifySaved(row,res,row.action);
      if(confirmation.confirmed)
        fastFinish(row,'done',row.action==='price'?'Сохранено: '+priceDoneText(row):
          'Visibility Private подтверждена после Update.',
          performance.now()-started);
      else fastFinish(row,'unconfirmed','Update выполнен, но сохранение не подтверждено: '+
        confirmation.reason+'. Повторный Update не выполняется.',performance.now()-started);
    }catch(e){
      const message=String(e?.message||e),submitted=stage!=='read';
      const code=e?.httpStatus||0;
      if([429,502,503,504].includes(code)){
        fastErrors++;
        fastLimit=Math.max(1,Math.floor(fastLimit/2));
        fastLog('warn','Сервер вернул HTTP '+code+'. Параллельность снижена до '+fastLimit+'.',row);
      }
      fastFinish(row,submitted?'unconfirmed':'failed',
        (submitted?'Результат операции неизвестен. Повторная запись запрещена: ':
          'Операция не начата: ')+message,performance.now()-started);
      if(/авторизац|войти|wp-login\.php|требуется войти/i.test(message)||[401,403].includes(code)){
        state.running=false;state.paused=true;
        fastLog('error','Сессия или права WordPress требуют проверки. Новые задачи остановлены.',row,true);
      }
    }
  }
  function fastPump(){
    if(!state.running||state.settings.mode!=='fast')return;
    if(!ownLease()){
      state.running=false;state.paused=true;
      fastLog('error','Очередь остановлена: потеряно управление вкладкой.',null,true);
      return;
    }
    const cap=state.mode==='one'?1:Math.max(1,fastLimit);
    while(state.running&&fastActive.size<cap){
      const row=state.rows.find(r=>r.status==='pending');
      if(!row)break;
      row.action=row.action||state.action;
      const worker=++fastSerial;
      // Reserve synchronously to prevent two workers receiving the same ID.
      row.status='opening';row.fastStage='loading';row.fastWorker=worker;
      fastActive.set(row.id,true);
      fastSave(); // GET reservation is safe to restart after a reload; save batches.
      Promise.resolve().then(()=>fastProcess(row,worker))
        .catch(e=>{if(!TERMINAL.has(row.status))
          fastFinish(row,'unconfirmed','Неожиданная ошибка потока: '+String(e?.message||e));})
        .finally(()=>{
          fastActive.delete(row.id);
          if(!state.running){if(!fastActive.size){fastSave(true);release();}return;}
          if(state.mode==='one'&&state.runCount>=1){
            state.running=false;state.paused=true;
            fastSave(true);if(!fastActive.size)release();return;
          }
          if(!state.rows.some(r=>r.status==='pending')&&!fastActive.size){
            state.running=false;state.paused=false;
            fastLog('ok','Быстрая обработка файла завершена. Можно скачать Excel-отчёт.',null,true);
            release();notifyDone(false);return;
          }
          fastPump();
        });
    }
    fastSave();
  }
  async function fastStart(one=false){
    if(fastActive.size||busy||moving)return toast('Дождитесь завершения текущих запросов.');
    readState();
    if(!state.rows.length)return toast('Сначала загрузите Excel во вкладке «Импорт».');
    if(!ACTIONS.includes(state.action))
      return toast('У очереди не выбрано действие. Загрузите Excel заново.');
    const ready=state.rows.filter(r=>r.status==='pending');
    if(!ready.length)return toast('Нет ожидающих товаров. Загрузите новый Excel или нажмите «Повторить ошибки».');
    if(state.action==='price'&&ready.some(r=>rowTaskError(r)))
      return toast('В очереди есть товары без корректной цены или названия.');
    const ok=await ask({title:one?'Быстрый тест на одном товаре':'Запустить быструю обработку?',danger:state.action==='trash',
      ok:one?'Проверить 1 товар':'Запустить',
      html:'<p>Сайт: <b>'+esc(DOMAIN)+'</b><br>Действие: <b>'+esc(actionName(state.action))+'</b><br>'+
        (one?'Товар: <b>'+esc(ready[0].foundName||'ID '+ready[0].id)+'</b>':
          'Товаров: <b>'+ready.length+'</b> · параллельных запросов: <b>'+state.settings.workers+'</b>')+'</p>'+
        (state.action==='price'?priceNote():'')+
        (!one&&!state.tested?'<p class="warn">Вы ещё не делали тест на одном товаре. Рекомендуем сначала нажать «Тест: 1 товар».</p>':'')+
        '<p><small>Быстрый режим: карточки не открываются, изменения отправляются запросами прямо из этой вкладки.</small></p>'});
    if(!ok||fastActive.size||busy||moving||state.running)return;
    if(!claim())return;
    fastErrors=0;fastLimit=Math.min(10,Math.max(1,Number(state.settings.workers)||5));
    state.mode=one?'one':'batch';state.runCount=0;
    state.running=true;state.paused=false;state.owner=tabId;
    state.phase='fast';state.index=-1;
    state.run={at:Date.now(),base:processedCount()};
    if(!state.started)state.started=now();
    fastLog('info','Быстрый режим: '+(one?'тест 1 товара':'массовая обработка')+
      '; потоков '+(one?1:fastLimit)+'; '+actionName(state.action)+
      '. Редактор не отображается, изображения не скачиваются.',null,true);
    fastPump();
  }
  // On reload, all POST/Trash sent before the reload are NEVER submitted again.
  function fastRecoverAfterReload(){
    if(state.settings.mode!=='fast')return;
    let changed=false;
    for(const row of state.rows){
      if(TERMINAL.has(row.status))continue;
      if(row.fastStage==='submitted'||row.fastStage==='verifying'||
        row.status==='saving'||row.status==='verifying'){
        row.status='unconfirmed';row.finished=now();
        row.message='Страница перезагружена во время сохранения. Результат требует проверки; повторной отправки нет.';
        row.fastStage='';changed=true;
      }else if(row.fastStage==='loading'||row.status==='opening'){
        row.status='pending';row.fastStage='';changed=true;
      }
    }
    // One-item test must never silently continue with the next row after a reload.
    if(state.mode==='one'&&state.running){
      state.running=false;state.paused=true;state.runCount=Math.max(1,state.runCount);
      changed=true;
    }
    if(changed){
      state.index=-1;state.phase='fast';
      state.logs.push({time:now(),level:'warn',id:'',row:'',
        message:'Восстановление очереди после перезагрузки: операции с отправленным Update/Trash отмечены «Не подтверждено», без повторной отправки.'});
      fastSave(true);
    }
  }

  const CSS = `
:host{all:initial;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#182438;color-scheme:light}
*{box-sizing:border-box}button,input,select{font:inherit}
button{cursor:pointer;border:1px solid #d9e1eb;border-radius:9px;padding:8px 12px;background:#fff;color:#26354c;font-weight:600}
button:hover{background:#f0f4fa}button:disabled{opacity:.42;cursor:default}
button:focus-visible,input:focus-visible,select:focus-visible{outline:2px solid #4f7df3;outline-offset:2px}
.panel{position:fixed;right:22px;bottom:20px;width:760px;height:740px;max-width:calc(100vw - 24px);max-height:calc(100vh - 40px);background:#fff;box-shadow:0 18px 70px #0f233b40;border:1px solid #dae2ee;border-radius:16px;display:flex;flex-direction:column;overflow:hidden;resize:both;pointer-events:auto}
.panel.full{inset:24px!important;width:auto!important;height:auto!important;max-width:none;max-height:none;resize:none}
.panel.standalone{inset:0!important;width:auto!important;height:auto!important;max-width:none;max-height:none;border-radius:0;border:0;resize:none;box-shadow:none;background:#f3f6fb}
.panel.standalone .body{width:100%;max-width:1100px;margin:0 auto;background:#fff;border-left:1px solid #e4eaf2;border-right:1px solid #e4eaf2}
.head{background:#14263e;color:#fff;padding:14px 18px;display:flex;align-items:center;gap:10px;cursor:move;touch-action:none;user-select:none}
.standalone .head{cursor:default}
.logo{height:36px;width:36px;background:#4275ed;display:grid;place-items:center;border-radius:10px;font-size:18px;font-weight:800;flex:none}
.head b{font-size:16px;letter-spacing:.2px}.head small{color:#b1c2d9;display:block;font-size:11px}.head .spacer{flex:1}
.icon{background:#ffffff13;color:#fff;border-color:#ffffff22;padding:5px 10px;font-size:12px}.icon:hover{background:#ffffff26}
.body{display:flex;flex-direction:column;min-height:0;flex:1}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;padding:12px 16px 8px}
.card{border:1px solid #e4eaf2;border-radius:10px;padding:6px 12px;background:#fafbfd}.card b{display:block;font-size:19px;line-height:1.25}.card span{font-size:11px;color:#68778c}
.card.done b{color:#16835e}.card.bad b{color:#bd4f39}
.progress{height:5px;background:#eaf0f8;margin:0 16px;border-radius:5px;overflow:hidden}.progress i{height:100%;display:block;background:#4076ed;transition:width .3s}
.current{padding:9px 16px;display:flex;gap:8px;align-items:center;color:#586b83;min-height:40px}
.dot{height:8px;width:8px;background:#93a1b3;border-radius:50%;flex:none}.dot.run{background:#3974ee;box-shadow:0 0 0 4px #e5edff}
.current span:last-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.steps{display:flex;gap:6px;padding:0 16px 10px;margin:0;list-style:none}
.steps li{flex:1;min-width:0;font-size:10px;padding:5px 8px;border-radius:8px;background:#f1f4f9;color:#7a889a;cursor:pointer;border:1px solid transparent;line-height:1.35}
.steps li b{display:block;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.steps li.done{background:#e4f5ec;color:#147c55}.steps li.now{background:#e7efff;color:#2559c9;border-color:#9bb6f3}
.nexthint{margin:0 16px 10px;padding:9px 12px;border-radius:10px;background:#fffaf0;border:1px solid #efdcb4;color:#6b5521;display:flex;gap:10px;align-items:center;font-size:12px}
.nexthint span{flex:1}.nexthint button{flex:none}
.actions{display:flex;gap:6px;flex-wrap:wrap;padding:0 16px 10px}.actions button{padding:7px 11px;font-size:12px}
.primary{background:#3468df!important;border-color:#3468df!important;color:#fff!important}
.danger{color:#b04439;border-color:#eabcb6;background:#fff7f6}
.dangerSolid{background:#c2412f!important;border-color:#c2412f!important;color:#fff!important}
.tabs{display:flex;gap:18px;overflow:auto;flex-shrink:0;padding:0 16px;border-bottom:1px solid #e4eaf2}
.tabs button{flex-shrink:0;border:0;border-radius:0;padding:10px 0;color:#7a889a;background:none;font-size:12px}
.tabs button.on{color:#265cce;border-bottom:2px solid #3468df}
.view{padding:12px 16px;min-height:0;flex:1;overflow:auto}.hidden{display:none!important}
.tools{display:flex;gap:8px;margin-bottom:10px;flex-wrap:wrap}
input,select{border:1px solid #dce3ed;border-radius:8px;background:#fff;padding:8px;color:#22324a;min-width:0}input[type=search]{flex:1}
table{border-collapse:collapse;width:100%;table-layout:fixed;font-size:12px}
th{text-align:left;color:#7c899b;font-size:10px;text-transform:uppercase;letter-spacing:.5px;padding:8px 6px;background:#f7f9fc;position:sticky;top:0}
td{padding:9px 6px;border-bottom:1px solid #edf1f6;vertical-align:top}tr.currentrow{background:#eff5ff}
td .title{font-weight:600;display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
td small{color:#8290a2;display:block;font-size:10px;overflow-wrap:anywhere}
.badge{font-size:10px;padding:3px 7px;border-radius:6px;display:inline-block;white-space:nowrap;background:#eef2f7;color:#62738a}
.badge.done{background:#e4f5ec;color:#147c55}.badge.bad{background:#fff0e8;color:#b24b28}.badge.uncertain{background:#fff6dc;color:#956400}.badge.work{background:#e7efff;color:#2b62ce}
.foot{padding:9px 16px;border-top:1px solid #e4eaf2;display:flex;align-items:center;gap:8px;background:#fafbfd;font-size:11px;color:#7a889a}
.foot span:first-child{flex:1}.foot button{padding:4px 8px;font-size:11px}
.empty{text-align:center;padding:28px 16px;color:#77869b}.empty b{display:block;color:#31435c;font-size:16px;margin-bottom:6px}
.drop{border:2px dashed #c4d2e9;border-radius:12px;text-align:center;padding:18px;margin:4px 0 12px;background:#f7faff}
.drop.over{border-color:#3468df;background:#eaf1ff}.drop label{cursor:pointer;color:#2b63d4;font-weight:700}.drop small{display:block;margin-top:5px;color:#7b8a9e}
.mapping{display:grid;grid-template-columns:130px 1fr;gap:8px;align-items:center}.mapping label{color:#61728a}
.previewbox{background:#f6f8fc;padding:10px;border-radius:9px;margin:10px 0;font-size:12px;overflow-wrap:anywhere}
.hint{font-size:12px;color:#6d7e94;margin:10px 0}
h4.step{margin:6px 0 8px;font-size:13px;color:#263d5c}h4.step+*{margin-top:0}h4.step:not(:first-child){margin-top:16px}
.choices{display:grid;grid-template-columns:repeat(3,1fr);gap:8px}
.choice{border:1px solid #dce3ed;border-radius:10px;padding:10px;cursor:pointer;display:block}
.choice input{margin:0 6px 0 0;vertical-align:-2px}.choice.on{border-color:#3468df;background:#eef3ff}
.choice small{display:block;color:#6b7b92;font-size:11px;margin-top:4px}
.check{display:block;margin-top:10px;padding:9px 12px;border:1px solid #e4eaf2;border-radius:10px;background:#fafbfd;cursor:pointer}
.check small{display:block;color:#6b7b92;font-size:11px;margin:3px 0 0 22px}
.setting{display:flex;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid #edf1f6}.setting>div{flex:1}
.setting input[type=number]{width:80px}.setting small{display:block;color:#7a899c}
.logfilters{display:grid;grid-template-columns:minmax(0,1fr) 160px 120px;gap:8px}
.logsummary{justify-content:space-between;align-items:center;color:#64758c;font-size:11px}
.loglist{display:grid;gap:5px}
.logline{display:grid;grid-template-columns:85px 145px 1fr;gap:8px;background:#f9fbff;border:1px solid #e5ebf4;border-radius:9px;padding:9px 12px;color:#324960;font-size:12px}
.logline>span:last-child{line-height:1.55;overflow-wrap:anywhere;white-space:pre-wrap}.logline time{color:#657a95;font-variant-numeric:tabular-nums}
.logtitle{display:block;color:#728096;overflow-wrap:anywhere;font-size:10px;line-height:1.4}
.logline.warn{border-left:3px solid #c8942a}.logline.error{border-left:3px solid #b55346;color:#a83f2f}.logline.ok{border-left:3px solid #4c9a73}
.pill{position:fixed;right:22px;bottom:20px;border-radius:14px;background:#14263e;color:#fff;padding:11px 18px;box-shadow:0 8px 30px #0f233b40;pointer-events:auto;border:0;max-width:calc(100vw - 44px)}
.pill:hover{background:#24466b;color:#fff}.pill.remote{background:#4b3a8c}.pill.remote:hover{background:#5d4aa6}
.popover{position:fixed;right:22px;bottom:74px;width:min(380px,calc(100vw - 44px));background:#fff;border:1px solid #dae2ee;border-radius:12px;box-shadow:0 12px 40px #0f233b40;padding:14px 16px;pointer-events:auto}
.popover p{margin:0 0 10px;color:#4d607a;font-size:12px}.popover .row{display:flex;gap:8px;flex-wrap:wrap}
.notice{position:fixed;right:22px;bottom:78px;width:min(440px,calc(100vw - 44px));z-index:60;padding:12px;background:#fff7e7;border:1px solid #e3cdab;border-radius:10px;color:#75551f;box-shadow:0 6px 20px #0002;pointer-events:auto}
.notice button{float:right;padding:0 6px;margin-left:8px}
.overlay{position:absolute;inset:0;z-index:40;background:#14263ecc;display:grid;place-items:center;padding:16px}
.dialog{background:#fff;border-radius:14px;max-width:540px;width:100%;max-height:100%;overflow:auto;padding:20px 22px;box-shadow:0 20px 60px #0006}
.dialog h2{margin:0 0 8px;font-size:17px;color:#14263e}.dialog p,.dialog li{color:#4d607a}.dialog ol{padding-left:20px}.dialog li{margin-bottom:6px}
.dialog .row{display:flex;gap:8px;justify-content:flex-end;margin-top:14px;flex-wrap:wrap}.dialog .row .space{flex:1}
.warn{background:#fff6dc;color:#7a5600;padding:8px 10px;border-radius:8px}
.bad{color:#b24b28}.warnText{color:#956400!important}.checkText{color:#2b5bbf!important;font-size:11px!important}
.summary{background:#f4f7fc;border:1px solid #dce6f3;border-radius:10px;padding:8px 12px;margin-bottom:10px;font-size:12px;color:#40546e}
details.hi{border:1px solid #e4eaf2;border-radius:10px;padding:8px 12px;margin-bottom:8px}
details.hi summary{cursor:pointer;font-weight:700;color:#263d5c}details.hi p,details.hi li{font-size:12px;color:#55677f}details.hi ol,details.hi ul{padding-left:20px}
#sitesView h3{font-size:13px;color:#2c405c}#sitesView a{color:#2863da}tr.here{background:#eff5ff}
@media(max-width:620px){.panel{right:8px;bottom:8px;max-width:calc(100vw - 16px)}.stats{grid-template-columns:repeat(2,1fr);gap:4px}.choices{grid-template-columns:1fr}.steps li b{font-size:10px}.tabs{gap:12px}.actions button{font-size:11px;padding:7px}.logfilters{grid-template-columns:1fr 1fr}.logfilters input{grid-column:1/-1}.logline{grid-template-columns:70px 100px 1fr}}
`;
  const HELP_HTML=`
<details class="hi" open><summary>Как начать — 5 шагов</summary><ol>
<li><b>Действие.</b> Во вкладке «Импорт» выберите: в корзину, сделать приватным или «Цена / название».</li>
<li><b>Файл.</b> Скачайте шаблон Excel, заполните и перетащите его в панель. Нажмите «Загрузить в очередь».</li>
<li><b>Проверка.</b> «🔍 Проверить на сайте» — скрипт только читает карточки и показывает «сейчас → станет». Ненайденные товары сразу помечаются.</li>
<li><b>Тест.</b> «Тест: 1 товар» — обработается один товар. Откройте его на сайте и убедитесь, что всё верно.</li>
<li><b>Запуск.</b> «▶ Начать». В конце скачайте «↓ Отчёт Excel».</li></ol></details>
<details class="hi"><summary>Какой нужен Excel</summary><ul>
<li>Первая строка — заголовки. Обязательна колонка <b>product_link</b> — ссылка на редактор товара: <code>https://сайт/wp-admin/post.php?post=12345&amp;action=edit</code>.</li>
<li>Вместо ссылки можно дать колонку <b>ID</b> с номером товара — ссылка соберётся сама.</li>
<li>Для изменения цены нужна колонка <b>price</b> (или «цена»). Подходят 18,60 · 18.60 · €18,60 · 1 299,00. Колонку цены можно выбрать вручную.</li>
<li>Действие «Цена / название»: отметьте <b>Менять цену</b>, <b>Менять название</b> или оба. Название берётся из колонки <b>name</b> (или «название», title). Пустая ячейка названия — название этого товара не меняется; если отмечены оба пункта, пустая ячейка цены — меняется только название.</li>
<li>Строки со ссылками на другой сайт, без ID и повторы одного товара пропускаются — их видно в фильтре «Пропущено».</li></ul></details>
<details class="hi"><summary>Что делает каждое действие</summary><ul>
<li><b>В корзину</b> — кнопка Move to Trash в карточке. Товар можно восстановить из корзины WordPress.</li>
<li><b>Сделать приватным</b> — Visibility: Private → Update. Товар пропадает с витрины, но остаётся в админке.</li>
<li><b>Цена / название</b> — Regular price и/или название из Excel → Update. Галочка «Очищать Sale price» убирает скидочную цену; без галочки скидка не трогается. Разделитель копеек (запятая или точка) скрипт берёт из настроек WooCommerce сайта.</li>
<li>Если товар уже в нужном состоянии, Update не нажимается — статус «Без изменений» / «Выполнено».</li></ul></details>
<details class="hi"><summary>Отдельная вкладка</summary><p>Кнопка «⧉ Отдельная вкладка» в шапке открывает панель в своей вкладке на весь экран. В заголовке этой вкладки виден прогресс, например «[45/200]». Пока она открыта, на остальных страницах wp-admin панель свёрнута в кнопку «открыт в отдельной вкладке» и не мешает работать. Закрыли отдельную вкладку — через несколько секунд всё возвращается как было.</p></details>
<details class="hi"><summary>Режимы: совместимый и быстрый</summary><ul>
<li><b>Совместимый</b> (по умолчанию) — вкладка сама открывает карточку каждого товара и нажимает кнопки, как человек. Медленнее, но работает везде. Не закрывайте вкладку до конца.</li>
<li><b>Быстрый</b> — 1–10 товаров одновременно, без открытия карточек и картинок. Включается во вкладке «Настройки». Сначала сделайте тест на 1 товаре. Если сервер перегружен (ошибки 429/502/503), скрипт сам снижает число потоков.</li></ul></details>
<details class="hi"><summary>Статусы товаров</summary><ul>
<li><b>Выполнено</b> / <b>Без изменений</b> — всё в порядке.</li>
<li><b>Не найден</b> — по ссылке нет товара. <b>Ошибка</b> — изменение не делалось. Обе группы можно вернуть в очередь кнопкой «↻ Повторить ошибки».</li>
<li><b>Не подтверждено</b> — запрос на изменение ушёл, но скрипт не увидел результат. Такие товары проверьте вручную: повторно скрипт их не меняет, чтобы ничего не сделать дважды.</li>
<li><b>Пропущен</b> — строка Excel с неверной ссылкой или повтор.</li></ul></details>
<details class="hi"><summary>Безопасность</summary><ul>
<li>После перезагрузки страницы Update и Trash повторно не отправляются никогда.</li>
<li>Очередь одного сайта обрабатывает только одна вкладка. Очереди разных сайтов независимы.</li>
<li>Если сессия WordPress закончилась, обработка встаёт на паузу. Войдите снова и нажмите «▶ Продолжить».</li>
<li>«■ Стоп» не теряет результаты: продолжить можно в любой момент.</li></ul></details>
<details class="hi"><summary>Сайты</summary><p>Скрипт работает на сайтах из вкладки «Сайты». Добавить новый сайт можно там же или через меню Tampermonkey на странице wp-admin этого сайта: «Включить ${APP} на …». Код править не нужно.</p></details>`;

  let askResolve=null;
  function ask({title,html,ok='OK',cancel='Отмена',danger=false}){
    if(askResolve)askResolve(false);
    showPanel(false);
    $('#dialog').innerHTML='<h2>'+esc(title)+'</h2>'+html+
      '<div class="row"><button id="askNo">'+esc(cancel)+'</button><button id="askYes" class="'+(danger?'dangerSolid':'primary')+'">'+esc(ok)+'</button></div>';
    $('#modal').classList.remove('hidden');
    return new Promise(resolve=>{
      const done=value=>{if(askResolve!==finish)return;askResolve=null;$('#modal').classList.add('hidden');resolve(value);};
      const finish=done;askResolve=finish;
      $('#askNo').onclick=()=>done(false);
      $('#askYes').onclick=()=>done(true);
      $('#askYes').focus();
    });
  }
  function fmtDuration(ms){
    const sec=Math.max(1,Math.round(ms/1000));
    if(sec<60)return sec+' с';
    const min=Math.round(sec/60);
    if(min<60)return min+' мин';
    return Math.floor(min/60)+' ч '+(min%60)+' мин';
  }
  function etaText(){
    if(!state.running||!state.run)return '';
    const doneNow=processedCount()-state.run.base;
    const left=state.rows.filter(r=>!TERMINAL.has(r.status)).length;
    if(doneNow<2||!left)return '';
    return '≈ '+fmtDuration((Date.now()-state.run.at)/doneNow*left);
  }
  function progressLine(){
    if(!state.rows.length)return '';
    const p=processedCount()+'/'+state.rows.length;
    if(state.running){const eta=etaText();return p+(eta?' · '+eta:'');}
    return (state.paused&&state.rows.some(r=>r.status==='pending')?'пауза · ':'')+p;
  }
  function notifyDone(test){
    const c=s=>state.rows.filter(r=>r.status===s).length;
    const issues=c('failed')+c('not_found')+c('unconfirmed');
    const text=test?'Тест на 1 товаре завершён. Откройте товар на сайте и проверьте; если всё верно — нажмите «▶ Начать».':
      'Готово: выполнено '+(c('done')+c('unchanged'))+' из '+state.rows.length+
      (issues?', требуют внимания '+issues:'')+'. Скачайте отчёт Excel.';
    setTimeout(()=>toast(text),50);
    if((document.hidden||!IS_STANDALONE)&&typeof GM_notification==='function'){
      try{GM_notification({title:APP+' · '+DOMAIN,text,timeout:20000});}catch{/* notifications are optional */}
    }
  }
  function downloadTemplate(){
    if(typeof XLSX==='undefined')return toast('Библиотека XLSX недоступна.');
    const link=id=>location.origin+'/wp-admin/post.php?post='+id+'&action=edit';
    const wb=XLSX.utils.book_new();
    const ws=XLSX.utils.aoa_to_sheet([['product_link','price','name'],[link(12345),'18,60','Новое название игры'],[link(12346),'24.99',''],[link(12347),'€9,90','']]);
    ws['!cols']=[{wch:72},{wch:12},{wch:40}];
    XLSX.utils.book_append_sheet(wb,ws,'Товары');
    const info=XLSX.utils.aoa_to_sheet([
      ['Колонка','Что писать','Когда нужна'],
      ['product_link','Ссылка на редактор товара: откройте товар в админке и скопируйте адрес (…/wp-admin/post.php?post=12345&action=edit)','Всегда (или колонка ID)'],
      ['ID','Вместо product_link можно дать номер товара — число из адреса post=12345. Назовите колонку ID','Если нет ссылок'],
      ['price','Новая Regular price: 18,60 или 18.60, можно со знаком €. Не больше 2 знаков после запятой','«Цена / название» с галочкой «Менять цену»'],
      ['name','Новое название товара. Пустая ячейка — название не меняется','«Цена / название» с галочкой «Менять название»'],
      [],
      ['Примеры на листе «Товары» замените своими данными. Для «В корзину» и «Сделать приватным» колонки price и name можно удалить.'],
      ['Одна строка — один товар. Повторы и ссылки на другой сайт скрипт пропустит и покажет в фильтре «Пропущено».']]);
    info['!cols']=[{wch:14},{wch:95},{wch:34}];
    XLSX.utils.book_append_sheet(wb,info,'Инструкция');
    XLSX.writeFile(wb,'steam-site-editor-template.xlsx');
  }

  // === Отдельная вкладка ===
  function standaloneElsewhere(){
    const v=GM_getValue(STANDALONE_KEY,null);
    return v&&v.until>Date.now()&&v.tab!==tabId?v:null;
  }
  let lastBeat=0;
  function standaloneBeat(force=false){
    if(!IS_STANDALONE||(!force&&Date.now()-lastBeat<1000))return;
    lastBeat=Date.now();
    GM_setValue(STANDALONE_KEY,{tab:tabId,until:Date.now()+9000,progress:progressLine(),running:!!state.running});
  }
  function openStandalone(){
    if(IS_STANDALONE)return;
    if(standaloneElsewhere())return toast('Отдельная вкладка уже открыта — найдите вкладку «'+APP+' · '+DOMAIN+'».');
    const url=LIST+'&sse=tab';
    let opened=null;
    try{opened=window.open(url,'_blank');}catch{opened=null;}
    if(!opened){try{GM_openInTab(url,{active:true,setParent:true});opened=true;}catch{opened=null;}}
    if(!opened)return toast('Браузер заблокировал новую вкладку. Разрешите всплывающие окна для '+DOMAIN+'.');
    // Collapse here at once; the new tab's heartbeat keeps this page collapsed.
    GM_setValue(STANDALONE_KEY,{tab:'opening',until:Date.now()+15000,progress:''});
    updateRemote();
  }
  async function closeStandalone(fromOtherTab=false){
    if(!IS_STANDALONE)return;
    const working=state.running&&state.owner===tabId;
    if(!fromOtherTab&&working&&!await ask({title:'Закрыть отдельную вкладку?',ok:'Остановить и закрыть',
      html:'<p>Сейчас здесь идёт обработка. Она встанет на паузу, результаты сохранятся — продолжить можно из любой вкладки сайта.</p>'}))return;
    if(state.running&&state.owner===tabId)pause('Отдельная вкладка закрыта: обработка поставлена на паузу.');
    GM_setValue(STANDALONE_KEY,null);
    sessionStorage.removeItem(STANDALONE_FLAG);
    IS_STANDALONE=false;
    try{window.close();}catch{/* the browser may refuse */}
    setTimeout(()=>{
      applyLayout();showPanel(false);
      toast('Браузер не дал закрыть вкладку автоматически — закройте её вручную. Здесь панель вернулась в обычный режим.');
    },400);
  }
  function updateRemote(){
    if(!root)return;
    if(IS_STANDALONE){remote=null;return;}
    const info=standaloneElsewhere(),was=!!remote;
    remote=info;
    if(info&&!was){peek=false;hidePanel(false);}
    else if(!info&&was){peek=false;$('#remoteBox').classList.add('hidden');if(ui().open)showPanel(false);}
    renderPill();
  }
  function applyLayout(){
    panel.classList.toggle('standalone',IS_STANDALONE);
    $('#tabBtn').classList.toggle('hidden',IS_STANDALONE);
    $('#full').classList.toggle('hidden',IS_STANDALONE);
    $('#min').classList.toggle('hidden',IS_STANDALONE);
    $('#closeTab').classList.toggle('hidden',!IS_STANDALONE);
    document.documentElement.style.overflow=IS_STANDALONE?'hidden':'';
  }
  function showPanel(remember){
    panel.classList.remove('hidden');$('#pill').classList.add('hidden');$('#remoteBox').classList.add('hidden');
    if(remember)setUI({open:true});
    render();
  }
  function hidePanel(remember){
    if(IS_STANDALONE)return;
    panel.classList.add('hidden');$('#pill').classList.remove('hidden');
    if(remember)setUI({open:false});
    renderPill();
  }
  function showWelcome(){showPanel(false);$('#welcome').classList.remove('hidden');}
  function closeWelcome(){$('#welcome').classList.add('hidden');setUI({welcomed:true,open:true});}

  function mount() {
    const host=document.createElement('div');
    host.id='sb-product-trash-app';
    host.style.cssText='position:fixed;z-index:2147483646;inset:0;pointer-events:none';
    document.documentElement.append(host);
    root=host.attachShadow({mode:'open'});
    root.innerHTML='<style>'+CSS+'</style>'+
      '<button class="pill hidden" id="pill">'+APP+'</button>'+
      '<div class="popover hidden" id="remoteBox"><p id="remoteText"></p><div class="row">'+
      '<button class="primary" id="remoteShow">Показать панель здесь</button>'+
      '<button id="remoteClose">Закрыть отдельную вкладку</button></div></div>'+
      '<section class="panel hidden" id="panel"><header class="head" id="drag">'+
      '<div class="logo">S</div><div><b>'+APP+'</b><small>'+esc(DOMAIN)+' · v'+VERSION+'</small></div>'+
      '<span class="spacer"></span>'+
      '<button class="icon" id="tabBtn" title="Открыть панель в отдельной вкладке браузера">⧉ Отдельная вкладка</button>'+
      '<button class="icon" id="helpBtn" title="Инструкция">?</button>'+
      '<button class="icon" id="full" title="На весь экран">⛶</button>'+
      '<button class="icon" id="min" title="Свернуть">—</button>'+
      '<button class="icon hidden" id="closeTab" title="Закрыть отдельную вкладку">✕ Закрыть вкладку</button></header>'+
      '<div class="body"><div class="stats">'+
      '<div class="card"><b id="total">0</b><span>Товаров в файле</span></div>'+
      '<div class="card done"><b id="done">0</b><span id="doneLabel">Выполнено</span></div>'+
      '<div class="card"><b id="left">0</b><span>Осталось</span></div>'+
      '<div class="card bad"><b id="issues">0</b><span>Требуют внимания</span></div></div>'+
      '<div class="progress"><i id="bar"></i></div>'+
      '<div class="current"><i class="dot" id="dot"></i><span id="current"></span></div>'+
      '<ol class="steps" id="steps"></ol>'+
      '<div class="nexthint hidden" id="hint"><span id="hintText"></span><button class="primary" id="hintBtn"></button></div>'+
      '<div class="actions"><button class="primary" id="start">▶ Начать</button><button id="one">Тест: 1 товар</button>'+
      '<button class="danger" id="stop">■ Стоп</button><button id="check">🔍 Проверить на сайте</button>'+
      '<button class="hidden" id="retry">↻ Повторить ошибки</button>'+
      '<button id="report">↓ Отчёт Excel</button></div>'+
      '<nav class="tabs">'+
      '<button data-tab="import">Импорт</button><button data-tab="queue">Очередь</button>'+
      '<button data-tab="log">Журнал</button><button data-tab="settings">Настройки</button>'+
      '<button data-tab="sites">Сайты</button><button data-tab="help">Справка</button></nav>'+
      '<div class="view hidden" id="import">'+
      '<h4 class="step">Шаг 1. Что сделать с товарами</h4><div class="choices">'+
      '<label class="choice" data-choice="trash"><input type="radio" name="act" value="trash"><b>В корзину</b><small>Move to Trash. Товар можно восстановить из корзины WordPress.</small></label>'+
      '<label class="choice" data-choice="private"><input type="radio" name="act" value="private"><b>Сделать приватным</b><small>Visibility: Private. Пропадёт с витрины, останется в админке.</small></label>'+
      '<label class="choice" data-choice="price"><input type="radio" name="act" value="price"><b>Цена / название</b><small>Regular price из колонки price и/или название из колонки name.</small></label></div>'+
      '<div class="hidden" id="priceWhat"><label class="check"><input type="checkbox" id="doPrice"> <b>Менять цену</b>'+
      '<small>Regular price из колонки цены.</small></label>'+
      '<label class="check"><input type="checkbox" id="doName"> <b>Менять название</b>'+
      '<small>Название товара из колонки name. Пустая ячейка — название этого товара не меняется. Если отмечены оба пункта, пустая ячейка цены — меняется только название.</small></label></div>'+
      '<label class="check hidden" id="saleWrap"><input type="checkbox" id="clearSale"> <b>Очищать Sale price</b> (цену со скидкой)'+
      '<small>С галочкой у товара убирается скидка и действует только новая цена. Без галочки Sale price не меняется.</small></label>'+
      '<h4 class="step">Шаг 2. Файл Excel</h4>'+
      '<div class="tools"><button id="template">↓ Скачать шаблон Excel</button></div>'+
      '<div class="drop" id="drop"><label for="file">Выбрать Excel / CSV</label><input type="file" id="file" accept=".xlsx,.xls,.csv" hidden>'+
      '<small>или перетащите файл сюда · колонки: product_link (или ID), price — новая цена, name — новое название</small><small id="filename">Файл не выбран</small></div>'+
      '<div class="hidden" id="mapping"><div class="mapping"><label for="sheet">Лист Excel</label><select id="sheet"></select>'+
      '<label>Товары</label><strong id="linkColumn">—</strong>'+
      '<label id="priceColumnWrap" class="hidden" for="priceColumn">Колонка цены</label>'+
      '<select class="hidden" id="priceColumn"></select>'+
      '<label id="nameColumnWrap" class="hidden" for="nameColumn">Колонка названия</label>'+
      '<select class="hidden" id="nameColumn"></select></div>'+
      '<div class="previewbox" id="preview"></div>'+
      '<button class="primary" id="load">Загрузить в очередь</button></div>'+
      '<p class="hint">Дальше: шаг 3 — «🔍 Проверить на сайте» (только чтение), шаг 4 — «Тест: 1 товар», шаг 5 — «▶ Начать».</p></div>'+
      '<div class="view hidden" id="queue"><div class="summary hidden" id="checkSummary"></div><div class="tools">'+
      '<input type="search" id="search" placeholder="Поиск: ссылка, ID, название…">'+
      '<select id="filter"><option value="all">Все</option><option value="pending">Ожидают</option>'+
      '<option value="done">Выполнены</option><option value="unchanged">Без изменений</option>'+
      '<option value="not_found">Не найдены</option><option value="failed">Ошибки</option>'+
      '<option value="unconfirmed">Не подтверждено</option><option value="skipped">Пропущено</option>'+
      '</select></div><div id="rows"></div></div>'+
      '<div class="view hidden" id="log"><div class="tools logfilters">'+
      '<input id="logSearch" type="search" placeholder="Поиск: ID, товар или текст ошибки">'+
      '<select id="logLevel"><option value="all">Все события</option>'+
      '<option value="error">Ошибки</option><option value="warn">Предупреждения</option>'+
      '<option value="ok">Успешно</option><option value="info">Действия</option></select>'+
      '<select id="logLimit"><option value="50">50 событий</option>'+
      '<option value="100" selected>100 событий</option><option value="200">200 событий</option></select>'+
      '</div><div class="tools logsummary"><span id="logFound">Журнал пуст</span>'+
      '<button id="downloadLog">↓ Скачать весь журнал TXT</button></div>'+
      '<div id="logs" class="loglist"></div></div>'+
      '<div class="view hidden" id="settings">'+
      '<div class="setting"><div><b>Режим обработки</b><small>Совместимый открывает каждую карточку, как человек. Быстрый отправляет 1–10 запросов одновременно, без картинок. Меняется до запуска очереди.</small></div>'+
      '<select id="processingMode"><option value="compatible">Совместимый</option>'+
      '<option value="fast">Быстрый</option></select></div>'+
      '<div class="setting" id="fastWorkersWrap"><div><b>Параллельные запросы</b><small>1–10. Начните с теста на 1 товаре, затем 3–5.</small></div>'+
      '<input id="fastWorkers" type="number" min="1" max="10" step="1" value="5"></div>'+
      '<div class="setting" id="delayWrap"><div><b>Пауза между товарами</b><small>Совместимый режим, секунды: 0.5–30.</small></div>'+
      '<input id="delay" type="number" min="0.5" max="30" step="0.5" value="1"></div>'+
      '<div class="setting"><div><b>Приветствие и инструкция</b><small>Показать окно первого запуска ещё раз.</small></div><button id="showWelcome">Показать</button></div>'+
      '<div class="setting"><div><b>Очистить очередь и журнал</b><small>Только для этого сайта. На сайте ничего не меняется.</small></div><button class="danger" id="reset">Очистить</button></div>'+
      '<p class="hint">Ошибка у отдельного товара не останавливает очередь. Если сессия WordPress закончилась, обработка встаёт на паузу до повторного входа.</p></div>'+
      '<div class="view hidden" id="sites"><div id="sitesView"></div></div>'+
      '<div class="view hidden" id="help">'+HELP_HTML+'</div>'+
      '<footer class="foot"><span id="footer">Очередь сохраняется в Tampermonkey</span>'+
      '<button id="prev" title="Предыдущая страница">←</button><span id="pages">1 / 1</span>'+
      '<button id="next" title="Следующая страница">→</button></footer></div>'+
      '<div class="overlay hidden" id="modal"><div class="dialog" id="dialog"></div></div>'+
      '<div class="overlay hidden" id="welcome"><div class="dialog">'+
      '<h2>'+APP+' — как пользоваться</h2>'+
      '<p>Скрипт делает одно действие сразу со многими товарами WooCommerce по списку из Excel: <b>удаляет в корзину</b>, <b>делает приватными</b> или <b>меняет цену</b>.</p>'+
      '<ol><li><b>Выберите действие и скачайте шаблон Excel.</b> Вставьте ссылки на товары (или их ID), а для цены — новую цену.</li>'+
      '<li><b>Загрузите файл и нажмите «🔍 Проверить на сайте».</b> Скрипт покажет, что изменится, ничего не сохраняя.</li>'+
      '<li><b>Нажмите «Тест: 1 товар»</b>, проверьте товар на сайте, затем — <b>«▶ Начать»</b>.</li></ol>'+
      '<p class="warn">Совет: кнопка <b>«⧉ Отдельная вкладка»</b> открывает панель в своей вкладке. Обработка идёт там, а на остальных страницах панель свёрнута и не мешает.</p>'+
      '<div class="row"><button id="welcomeTemplate">↓ Шаблон Excel</button><button id="welcomeHelp">Подробная справка</button><span class="space"></span>'+
      '<button class="primary" id="welcomeOk">Понятно, начать</button></div>'+
      '<p class="hint">Свернуть панель — кнопка «—», открыть снова — кнопка внизу справа или меню Tampermonkey. Скрипт включён на сайте <b>'+esc(SITE)+'</b>; список сайтов — вкладка «Сайты».</p>'+
      '</div></div></section>';
    panel=$('#panel');
    const layout=GM_getValue(LAYOUT,null);
    if (layout && typeof layout==='object') {
      for (const p of ['left','top','width','height']) {
        if (Number.isFinite(layout[p])) panel.style[p]=layout[p]+'px';
      }
      if (Number.isFinite(layout.left)) panel.style.right='auto';
      if (Number.isFinite(layout.top)) panel.style.bottom='auto';
    }
    $('#min').onclick=()=>{peek=false;hidePanel(!remote);};
    $('#pill').onclick=()=>{
      if(remote&&!peek)return $('#remoteBox').classList.toggle('hidden');
      showPanel(!remote);
    };
    $('#remoteShow').onclick=()=>{peek=true;showPanel(false);};
    $('#remoteClose').onclick=()=>{
      GM_setValue(STANDALONE_CMD,{cmd:'close',from:tabId,at:Date.now()});
      $('#remoteText').textContent='Команда отправлена. Если вкладка не закроется сама, закройте её вручную.';
    };
    $('#tabBtn').onclick=openStandalone;
    $('#closeTab').onclick=()=>closeStandalone(false);
    $('#helpBtn').onclick=()=>setTab('help');
    $('#full').onclick=()=>{
      expanded=!expanded;panel.classList.toggle('full',expanded);
      if (!expanded) {panel.style.left='';panel.style.top='';panel.style.right='22px';panel.style.bottom='20px';}
    };
    $('#drag').addEventListener('pointerdown',e=>{
      if (e.target.closest('button')||expanded||IS_STANDALONE||e.button!==0)return;
      const r=panel.getBoundingClientRect();
      dragging={dx:e.clientX-r.left,dy:e.clientY-r.top};
      e.currentTarget.setPointerCapture(e.pointerId);
    });
    $('#drag').addEventListener('pointermove',e=>{
      if(!dragging)return;
      panel.style.left=Math.max(0,Math.min(innerWidth-panel.offsetWidth,e.clientX-dragging.dx))+'px';
      panel.style.top=Math.max(0,Math.min(innerHeight-panel.offsetHeight,e.clientY-dragging.dy))+'px';
      panel.style.right='auto';panel.style.bottom='auto';
    });
    $('#drag').addEventListener('pointerup',()=>dragging=null);
    $('#drag').addEventListener('pointercancel',()=>dragging=null);
    const layoutSave=()=>{
      if(expanded||IS_STANDALONE||panel.classList.contains('hidden'))return;
      const r=panel.getBoundingClientRect();
      GM_setValue(LAYOUT,{left:r.left,top:r.top,width:r.width,height:r.height});
    };
    $('#drag').addEventListener('pointerup',layoutSave);
    if (typeof ResizeObserver!=='undefined') {
      let timeout;
      new ResizeObserver(()=>{clearTimeout(timeout);timeout=setTimeout(layoutSave,600);}).observe(panel);
    }
    $$('[data-tab]').forEach(b=>b.onclick=()=>setTab(b.dataset.tab));
    $$('input[name="act"]').forEach(r=>r.onchange=()=>{
      draftAction=r.value;sessionStorage.setItem(PREFIX+':ui:action',draftAction);
      fillMapping();render();
    });
    $('#clearSale').onchange=e=>{draftClearSale=e.target.checked;sessionStorage.setItem(PREFIX+':ui:clearSale',draftClearSale?'1':'0');};
    $('#doPrice').onchange=e=>{draftDoPrice=e.target.checked;sessionStorage.setItem(PREFIX+':ui:doPrice',draftDoPrice?'1':'0');fillMapping();render();};
    $('#doName').onchange=e=>{draftDoName=e.target.checked;nameTouched=true;fillMapping();render();};
    $('#start').onclick=()=>start(false);
    $('#one').onclick=()=>start(true);
    $('#stop').onclick=stop;
    $('#check').onclick=preflight;
    $('#retry').onclick=retryProblems;
    $('#report').onclick=report;
    $('#template').onclick=downloadTemplate;
    $('#downloadLog').onclick=downloadLog;
    $('#reset').onclick=reset;
    $('#showWelcome').onclick=showWelcome;
    $('#welcomeOk').onclick=()=>{closeWelcome();setTab(state.rows.length?'queue':'import');};
    $('#welcomeHelp').onclick=()=>{closeWelcome();setTab('help');};
    $('#welcomeTemplate').onclick=downloadTemplate;
    $('#hintBtn').onclick=()=>hintAction?.();
    $('#prev').onclick=()=>{page=Math.max(0,page-1);renderRows();};
    $('#next').onclick=()=>{page++;renderRows();};
    $('#search').oninput=e=>{search=e.target.value;page=0;renderRows();};
    $('#filter').onchange=e=>{filter=e.target.value;sessionStorage.setItem(PREFIX+':ui:filter',filter);page=0;renderRows();};
    $('#file').onchange=e=>readExcel(e.target.files?.[0]);
    $('#sheet').onchange=fillMapping;
    $('#priceColumn').onchange=e=>{
      priceColumn=e.target.value===''?-1:Number(e.target.value);
      fillMapping();
    };
    $('#nameColumn').onchange=()=>{nameTouched=true;fillMapping();};
    $('#logSearch').oninput=e=>{logSearch=e.target.value;sessionStorage.setItem(PREFIX+':ui:logSearch',logSearch);renderLogs();};
    $('#logLevel').onchange=e=>{logLevel=e.target.value;sessionStorage.setItem(PREFIX+':ui:logLevel',logLevel);renderLogs();};
    $('#logLimit').onchange=e=>{logLimit=Number(e.target.value)||100;sessionStorage.setItem(PREFIX+':ui:logLimit',String(logLimit));renderLogs();};
    $('#load').onclick=importQueue;
    const drop=$('#drop');
    drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});
    drop.addEventListener('dragleave',()=>drop.classList.remove('over'));
    drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('over');readExcel(e.dataTransfer.files[0]);});
    root.addEventListener('keydown',e=>{if(e.key==='Escape'&&askResolve)askResolve(false);});
    $('#filter').value=filter;
    $('#logSearch').value=logSearch;
    $('#logLevel').value=logLevel;
    $('#logLimit').value=String(logLimit);
    $('#processingMode').value=state.settings.mode;
    $('#fastWorkers').value=state.settings.workers;
    $('#processingMode').onchange=e=>{
      if(!canEdit()){e.target.value=state.settings.mode;return;}
      if(state.started&&state.rows.some(r=>r.status==='pending')){e.target.value=state.settings.mode;return toast('Режим меняется до запуска очереди. Загрузите файл заново или дождитесь окончания.');}
      state.settings.mode=e.target.value==='fast'?'fast':'compatible';
      log('info','Режим обработки: '+(state.settings.mode==='fast'?'быстрый параллельный':'совместимый')+'.');
    };
    $('#fastWorkers').onchange=e=>{
      if(!canEdit()){e.target.value=state.settings.workers;return;}
      state.settings.workers=Math.max(1,Math.min(10,Math.round(Number(e.target.value)||5)));
      e.target.value=state.settings.workers;
      log('info','Количество параллельных запросов: '+state.settings.workers+'.');
    };
    $('#delay').value=state.settings.delay;
    $('#delay').onchange=e=>{
      if(!canEdit()){e.target.value=state.settings.delay;return;}
      state.settings.delay=Math.round(Math.min(30,Math.max(0.5,Number(e.target.value)||1))*2)/2;
      e.target.value=state.settings.delay;persist();
    };
    if (typeof GM_registerMenuCommand==='function'){
      GM_registerMenuCommand('Открыть '+APP,()=>{if(remote)peek=true;showPanel(!remote);});
      GM_registerMenuCommand('Открыть '+APP+' в отдельной вкладке',openStandalone);
      GM_registerMenuCommand('Показать приветствие и инструкцию',showWelcome);
    }
    applyLayout();
    setTab(TABS.includes(savedTab)?activeTab:(state.rows.length?'queue':'import'));
  }
  function setTab(tab) {
    activeTab=tab;sessionStorage.setItem(PREFIX+':ui:tab',tab);page=0;
    for(const name of TABS)
      $('#'+name).classList.toggle('hidden',name!==tab);
    $$('[data-tab]').forEach(b=>b.classList.toggle('on',b.dataset.tab===tab));
    if(tab==='sites')renderSites();
    render();
  }
  function subset() {
    return state.rows.filter(r=>{
      const matches=filter==='all'||(filter==='pending'?
        ['pending','opening','deleting','saving','verifying'].includes(r.status) : r.status===filter);
      return matches && normalized(r.id+' '+r.productLink+' '+r.foundName+
        ' '+r.price+' '+r.before+' '+r.after).includes(normalized(search));
    });
  }
  function renderRows() {
    if(!root)return;
    if(activeTab!=='queue')return;
    const rows=subset();
    const pages=Math.max(1,Math.ceil(rows.length/PAGESIZE));
    page=Math.min(page,pages-1);
    $('#pages').textContent=(page+1)+' / '+pages;
    $('#prev').disabled=page===0;$('#next').disabled=page>=pages-1;
    const target=$('#rows');
    if(!rows.length){
      target.innerHTML='<div class="empty"><b>'+(state.rows.length?'Нет товаров с таким фильтром':'Очередь пуста')+'</b>'+
        (state.rows.length?'Измените фильтр или поиск.':'Загрузите Excel во вкладке «Импорт».')+'</div>';
      return;
    }
    target.innerHTML='<table><thead><tr><th style="width:50px">Строка</th><th>Товар</th>'+
      '<th style="width:118px">Статус</th></tr></thead><tbody>'+
      rows.slice(page*PAGESIZE,page*PAGESIZE+PAGESIZE).map(r=>
        '<tr class="'+(current()===r?'currentrow':'')+'"><td>'+r.excelRow+'</td>'+
        '<td><span class="title" title="'+esc(r.foundName||r.productLink||'—')+'">'+esc(r.foundName||('Товар ID '+(r.id||'—')))+
        '</span><small>'+esc(r.productLink||'')+'</small>'+
        (r.status==='pending'?checkText(r):'')+
        (r.action==='price'&&r.status!=='pending'&&(r.before||r.after||r.nameBefore||r.nameAfter)?'<small>'+
          [doesPrice(r)?'Цена: '+esc(r.price||r.rawPrice||'—')+' · было: '+esc(r.before||'—')+' · стало: '+esc(r.after||'—')+
            (doesSale(r)?' · Sale price: '+esc(r.saleBefore||'пусто')+' → '+esc(r.saleAfter??'—'):''):'',
           doesName(r)&&(r.nameBefore||r.nameAfter)?'Название: '+esc(r.nameBefore||'—')+' → '+esc(r.nameAfter||'—'):'']
            .filter(Boolean).join('<br>')+'</small>':
          (r.action==='price'&&!r.check&&!(r.before||r.after)&&!['skipped','not_found'].includes(r.status)?'<small>'+
            [doesPrice(r)?'Новая цена: '+esc(r.price||r.rawPrice||'—'):'',doesName(r)?'новое название: '+esc(r.newName):'']
              .filter(Boolean).join(' · ')+'</small>':''))+
        (r.message?'<small>'+esc(r.message)+'</small>':'')+'</td>'+
        '<td><span class="badge '+(statuses[r.status]||'neutral')+'">'+esc(rowLabel(r))+
        '</span></td></tr>'
      ).join('')+'</tbody></table>';
  }
  function renderLogs() {
    const query=normalized(logSearch),names=new Map(
      state.rows.filter(r=>r.id).map(r=>[r.id,r.foundName||'']));
    const found=state.logs.filter(x=>(logLevel==='all'||x.level===logLevel) &&
      normalized(x.id+' '+x.row+' '+x.message+' '+(names.get(x.id)||'')).includes(query));
    const latest=found.slice(-logLimit).reverse();
    $('#logFound').textContent='Найдено: '+found.length+' из '+state.logs.length+
      ' · показано '+latest.length;
    $('#logs').innerHTML=latest.map(x=>
      '<div class="logline '+esc(x.level)+'"><time>'+esc(new Date(x.time).toLocaleTimeString('ru-RU'))+
      '</time><span>'+esc(x.id?'ID '+x.id:'Система')+
      (names.get(x.id)?'<small class="logtitle">'+esc(names.get(x.id))+'</small>':'')+
      '</span><span>'+esc(x.message)+'</span></div>'
    ).join('')||'<div class="empty">Нет сообщений по выбранному фильтру.</div>';
  }
  function renderSites(){
    const box=$('#sitesView');if(!box)return;
    const extra=extraSites();
    const stats=h=>{
      const d=GM_getValue('sb-product-trash-v3:'+h+':state',null)||GM_getValue('sb-product-trash-v3:www.'+h+':state',null);
      const rows=Array.isArray(d?.rows)?d.rows:[];
      if(!rows.length)return '<small>очереди нет</small>';
      const c=list=>rows.filter(r=>list.includes(r.status)).length;
      const bad=c(['failed','not_found','unconfirmed']);
      return c(['done','unchanged'])+'/'+rows.length+' готово'+(bad?' · <span class="bad">'+bad+' с ошибками</span>':'');
    };
    box.innerHTML='<h3>Сайты, где работает скрипт</h3>'+
      '<table><thead><tr><th>Сайт</th><th style="width:38%">Очередь</th><th style="width:100px"></th></tr></thead><tbody>'+
      allSites().map(h=>'<tr'+(h===SITE?' class="here"':'')+'><td><a href="https://'+esc(h)+'/wp-admin/" target="_blank" rel="noopener">'+esc(h)+'</a>'+
        (h===SITE?' <small>· этот сайт</small>':'')+'</td><td>'+stats(h)+'</td><td>'+
        (extra.includes(h)?'<button data-remove-site="'+esc(h)+'">Отключить</button>':'<small>встроен</small>')+'</td></tr>').join('')+
      '</tbody></table><h3>Добавить сайт</h3>'+
      '<div class="tools"><input id="siteNew" placeholder="example.com" style="flex:1"><button class="primary" id="siteAdd">Добавить</button></div>'+
      '<p class="hint" id="siteMsg">Сайт должен быть на WordPress + WooCommerce. После добавления откройте его wp-admin — кнопка '+APP+' появится внизу справа. Другой способ: на странице wp-admin нужного сайта откройте меню Tampermonkey → «Включить '+APP+' на …».</p>';
    box.querySelector('#siteAdd').onclick=()=>{
      let text;
      try{const h=addSite(box.querySelector('#siteNew').value);text='Сайт '+h+' включён. Откройте https://'+h+'/wp-admin/, чтобы начать работу.';}
      catch(ex){text=ex.message;}
      renderSites();box.querySelector('#siteMsg').textContent=text;
    };
    box.querySelectorAll('[data-remove-site]').forEach(b=>b.onclick=async()=>{
      const h=b.dataset.removeSite;
      if(!await ask({title:'Отключить '+h+'?',ok:'Отключить',html:'<p>Панель перестанет появляться на этом сайте. Сохранённая очередь не удаляется — сайт можно включить снова.</p>'}))return;
      removeSite(h);renderSites();
    });
  }
  function stepList(){
    const has=state.rows.length>0,pending=state.rows.some(r=>r.status==='pending');
    return [
      {t:'Действие',d:has||ACTIONS.includes(draftAction),tab:'import',sub:has?actionName(state.action).replace(/ \(.+\)$/,''):(ACTIONS.includes(draftAction)?actionName(draftAction).replace(/ \(.+\)$/,''):'не выбрано')},
      {t:'Файл Excel',d:has,tab:'import',sub:has?state.rows.length+' строк':'не загружен'},
      {t:'Проверка',d:!!state.checked||(has&&!pending),tab:'queue',sub:state.checked?'готово':'на сайте'},
      {t:'Тест 1 товара',d:!!state.tested||(has&&!pending),tab:'queue',sub:state.tested?'готово':'рекомендуем'},
      {t:'Запуск',d:has&&!pending&&!state.running,tab:'queue',sub:state.running?'идёт':has&&!pending?'готово':'▶ Начать'}
    ];
  }
  let hintAction=null;
  function renderHint(){
    const box=$('#hint'),has=state.rows.length>0,pending=state.rows.some(r=>r.status==='pending');
    let text='',label='',fn=null;
    if(checkJob){text='Проверка на сайте: '+checkJob.done+' из '+checkJob.total+'… Ничего не сохраняется.';label='Остановить';fn=preflight;}
    else if(state.running){text='';}
    else if(!has&&!ACTIONS.includes(draftAction)){text='Шаг 1: выберите, что сделать с товарами.';label='Выбрать';fn=()=>setTab('import');}
    else if(!has){text='Шаг 2: скачайте шаблон Excel, заполните и загрузите файл во вкладке «Импорт».';label='↓ Шаблон Excel';fn=downloadTemplate;}
    else if(pending&&!state.checked){text='Шаг 3: проверьте файл на сайте — скрипт только прочитает карточки и покажет «сейчас → станет».';label='🔍 Проверить на сайте';fn=preflight;}
    else if(pending&&!state.tested){text='Шаг 4: запустите тест на одном товаре, затем откройте этот товар на сайте и проверьте результат.';label='Тест: 1 товар';fn=()=>start(true);}
    else if(pending){text='Шаг 5: всё готово к запуску.'+(IS_STANDALONE?'':' Совет: «⧉ Отдельная вкладка» — обработка пойдёт там, а здесь можно работать дальше.');label=state.paused?'▶ Продолжить':'▶ Начать';fn=()=>start(false);}
    else if(has){
      const bad=state.rows.filter(r=>r.status==='failed'||r.status==='not_found').length;
      text='Готово. Скачайте отчёт Excel.'+(bad?' '+bad+' товаров с ошибками можно вернуть в очередь кнопкой «↻ Повторить ошибки».':'');
      label='↓ Отчёт Excel';fn=report;
    }
    hintAction=fn;
    box.classList.toggle('hidden',!text);
    $('#hintText').textContent=text;
    $('#hintBtn').textContent=label;
    $('#hintBtn').classList.toggle('hidden',!fn);
  }
  function renderPill(){
    if(!root)return;
    const pill=$('#pill');
    if(remote&&!IS_STANDALONE){
      pill.classList.add('remote');
      pill.textContent='⧉ '+APP+' открыт в отдельной вкладке'+(remote.progress?' · '+remote.progress:'');
      $('#remoteText').textContent='Панель открыта в отдельной вкладке браузера'+(remote.progress?' (прогресс '+remote.progress+')':'')+
        '. Переключитесь на вкладку с заголовком «'+APP+' · '+DOMAIN+'». Закрытие отдельной вкладки ставит обработку на паузу, результаты сохраняются.';
      return;
    }
    pill.classList.remove('remote');
    const issues=state.rows.filter(r=>['failed','not_found','unconfirmed'].includes(r.status)).length;
    pill.textContent=state.running?'▶ '+APP+' · '+progressLine():
      APP+(state.rows.length?' · '+progressLine():'')+(issues?' · ⚠ '+issues:'')+' · открыть';
  }
  let baseTitle=null;
  function renderTitle(activeHere){
    if(baseTitle===null)baseTitle=document.title;
    const prefix=state.running&&(activeHere||IS_STANDALONE)?'['+processedCount()+'/'+state.rows.length+'] ':'';
    const title=IS_STANDALONE?prefix+APP+' · '+DOMAIN:prefix+baseTitle;
    if(document.title!==title)document.title=title;
  }
  function render() {
    if(!root)return;
    const counts=Object.create(null);
    for(const r of state.rows)counts[r.status]=(counts[r.status]||0)+1;
    const count=s=>counts[s]||0;
    const done=count('done')+count('unchanged'),missing=count('not_found'),error=count('failed'),unconfirmed=count('unconfirmed');
    const pending=count('pending')+count('opening')+count('deleting')+count('saving')+count('verifying');
    $('#total').textContent=state.rows.length;
    $('#done').textContent=done;
    $('#left').textContent=pending;
    $('#doneLabel').textContent=state.action==='private'?'Приватных':state.action==='price'?'Цены готовы':state.action==='trash'?'В корзине':'Выполнено';
    $('#issues').textContent=missing+error+unconfirmed;
    $('#bar').style.width=(state.rows.length?Math.round(100*processedCount()/state.rows.length):0)+'%';
    const row=current();
    const eta=etaText();
    $('#current').textContent=checkJob?'Проверка на сайте: '+checkJob.done+' из '+checkJob.total+'…':
      state.running&&state.settings.mode==='fast'?
      'Быстрый режим · '+actionName(state.action)+' · активных запросов '+fastActive.size+'/'+
      (state.mode==='one'?1:fastLimit)+(eta?' · осталось '+eta:''):
      state.running?
      actionName(row?.action||state.action)+' · товар ID '+(row?.id||'—')+' · '+(labels[row?.status]||'открытие')+(eta?' · осталось '+eta:''):
      state.rows.length?(state.paused&&pending?'Пауза · ':'')+(state.filename||'Очередь')+' · '+actionName(state.action)+
        (state.action==='price'?(state.doPrice===false?' · только название':state.doName?' · цена и название':' · только цена')+
          (state.doPrice!==false?' · Sale price '+(state.clearSale?'очищается':'не меняется'):''):'')+' · ожидают: '+pending:
      'Очередь пуста — начните с вкладки «Импорт»';
    $('#dot').classList.toggle('run',!!state.running||!!checkJob);
    const hasPending=nextPending()>=0||!!(row&&!TERMINAL.has(row.status))||fastActive.size>0;
    const lease=GM_getValue(LEASE,null);
    const lockedElsewhere=!!(lease && lease.until>Date.now() && lease.id!==tabId);
    const activeHere=state.running && state.owner===tabId;
    const recoverable=state.running && state.owner!==tabId && !lockedElsewhere;
    const blocked=activeHere||lockedElsewhere||busy||fastActive.size>0||!!checkJob;
    $('#start').textContent=recoverable?'▶ Возобновить':state.paused&&hasPending?'▶ Продолжить':'▶ Начать';
    $('#start').disabled=blocked||!hasPending||!ACTIONS.includes(state.action);
    $('#one').disabled=blocked||!hasPending||!ACTIONS.includes(state.action);
    $('#stop').disabled=!activeHere;
    $('#check').textContent=checkJob?'■ Остановить проверку':'🔍 Проверить на сайте';
    $('#check').disabled=!checkJob&&(blocked||!state.rows.some(r=>r.status==='pending'));
    $('#retry').classList.toggle('hidden',!(error+missing));
    $('#retry').disabled=blocked;
    $('#report').disabled=!state.rows.length;
    $('#tabBtn').disabled=!!standaloneElsewhere();
    // Import step
    $$('.choice').forEach(c=>c.classList.toggle('on',c.dataset.choice===draftAction));
    $$('input[name="act"]').forEach(r=>{r.checked=r.value===draftAction;});
    $('#priceWhat').classList.toggle('hidden',draftAction!=='price');
    $('#doPrice').checked=draftDoPrice;$('#doName').checked=draftDoName;
    $('#saleWrap').classList.toggle('hidden',draftAction!=='price'||!draftDoPrice);
    $('#clearSale').checked=draftClearSale;
    $('#load').disabled=state.running||busy||fastActive.size>0||!!checkJob||!book||excelColumn<0||!ACTIONS.includes(draftAction)||
      (draftAction==='price'&&((!draftDoPrice&&!draftDoName)||(draftDoPrice&&priceColumn<0)||(draftDoName&&nameColumn<0)));
    $('#load').textContent=!ACTIONS.includes(draftAction)?'Сначала выберите действие (шаг 1)':
      state.rows.length?'Загрузить в очередь (заменит текущую)':'Загрузить в очередь';
    $('#reset').disabled=state.running||busy||fastActive.size>0||!!checkJob;
    $('#priceColumn').disabled=state.running||busy||fastActive.size>0||!book;
    $('#nameColumn').disabled=state.running||busy||fastActive.size>0||!book;
    $('#processingMode').disabled=state.running||busy||fastActive.size>0;
    $('#processingMode').value=state.settings.mode;
    $('#fastWorkers').disabled=state.running||busy||fastActive.size>0;
    $('#fastWorkersWrap').classList.toggle('hidden',state.settings.mode!=='fast');
    $('#delayWrap').classList.toggle('hidden',state.settings.mode==='fast');
    $('#delay').disabled=state.running||busy;
    $('#footer').textContent=(state.updated?'Сохранено · '+new Date(state.updated).toLocaleTimeString('ru-RU'):
      'Очередь сохраняется автоматически')+' · режим: '+(state.settings.mode==='fast'?'быстрый':'совместимый');
    const labelsForFilter={
      all:'Все ('+state.rows.length+')',
      pending:'Ожидают ('+pending+')',done:'Выполнены ('+count('done')+')',
      unchanged:'Без изменений ('+count('unchanged')+')',
      not_found:'Не найдены ('+missing+')',failed:'Ошибки ('+error+')',
      unconfirmed:'Не подтверждено ('+unconfirmed+')',skipped:'Пропущено ('+count('skipped')+')'
    };
    $$('#filter option').forEach(opt=>{
      if(labelsForFilter[opt.value])opt.textContent=labelsForFilter[opt.value];
    });
    // Steps, hint, pre-check summary
    const steps=stepList(),nowIndex=steps.findIndex(s=>!s.d);
    $('#steps').innerHTML=steps.map((s,i)=>'<li data-step="'+i+'" class="'+(s.d?'done':i===nowIndex?'now':'')+'"><b>'+(s.d?'✓ ':(i+1)+'. ')+esc(s.t)+'</b>'+esc(s.sub)+'</li>').join('');
    $$('#steps li').forEach(li=>li.onclick=()=>setTab(steps[Number(li.dataset.step)].tab));
    renderHint();
    const checked=state.rows.filter(r=>r.check&&!r.check.missing&&!r.check.error);
    const sum=$('#checkSummary');
    if(state.checked&&state.rows.length){
      const same=checked.filter(checkNoop).length;
      sum.innerHTML='Проверено на сайте в '+esc(new Date(state.checked).toLocaleTimeString('ru-RU'))+': изменится <b>'+(checked.length-same)+
        '</b> · уже как нужно <b>'+same+'</b> · не найдено <b>'+state.rows.filter(r=>r.check?.missing).length+'</b>'+
        ' · подробности «сейчас → станет» — под каждым ожидающим товаром.';
      sum.classList.remove('hidden');
    }else sum.classList.add('hidden');
    renderPill();
    renderTitle(activeHere);
    standaloneBeat();
    if(activeTab==='queue')renderRows();
    if(activeTab==='log')renderLogs();
    for(const id of ['#prev','#next','#pages'])$('.foot '+id).classList.toggle('hidden',activeTab!=='queue');
  }
  // Do not resume unattended after a WordPress login redirect.
  if(location.pathname.endsWith('/wp-login.php')) {
    if(state.running) {
      state.running=false;state.paused=true;
      log('error','Сессия WordPress закончилась. Войдите снова и нажмите «Продолжить» вручную.');
      release();
    }
    return;
  }
  mount();
  // Initial view: collapsed by default; full screen in the separate tab;
  // collapsed while a separate tab of this site is open; welcome on first use.
  updateRemote();
  if(IS_STANDALONE){showPanel(false);standaloneBeat(true);if(!ui().welcomed)showWelcome();}
  else if(remote)hidePanel(false);
  else if(!ui().welcomed)showWelcome();
  else if(ui().open)showPanel(false);
  else hidePanel(false);
  if(typeof GM_addValueChangeListener==='function'){
    GM_addValueChangeListener(STANDALONE_KEY,(name,before,after,fromOther)=>{if(fromOther)updateRemote();});
    GM_addValueChangeListener(STANDALONE_CMD,(name,before,after,fromOther)=>{
      if(fromOther&&IS_STANDALONE&&after?.cmd==='close'&&after.at>Date.now()-15000)closeStandalone(true);
    });
    // Keep the collapsed button's progress fresh while another tab works on this queue.
    GM_addValueChangeListener(KEY,(name,before,after,fromOther)=>{
      if(!fromOther||state.running&&state.owner===tabId||fastActive.size||busy||checkJob)return;
      if(after?.v===3&&Array.isArray(after.rows)){state=after;scheduleRender(300);}
    });
  }
  setInterval(()=>{
    if(IS_STANDALONE)standaloneBeat(true);
    else updateRemote();
    if(state.running)renderPill();
  },3000);
  if(state.settings.mode==='fast')fastRecoverAfterReload();
  if(state.running && state.owner === tabId) {
    if(claim()) {
      if(state.settings.mode==='fast'){
        fastLimit=Math.min(10,Math.max(1,Number(state.settings.workers)||5));
        fastLog('warn','Восстановление быстрого режима после обновления страницы.',null,true);
        fastPump();
      }else{
        log('info','Возобновление после перехода или перезагрузки вкладки.');
        schedule(250);
      }
    } else {
      state.running=false;state.paused=true;persist();
    }
  }
})();