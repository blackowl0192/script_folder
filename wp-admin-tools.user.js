// ==UserScript==
// @name        WP Admin Панель для ЧБ
// @namespace    https://github.com/blackowl0192/script_folder
// @version      2.1.1
// @description  Единая панель для WP Admin: добавление юзера в БД, редактирование ордера ЧБ, редактирование ЛОГ. Отдельная вкладка, подсказки по страницам, управление сайтами без правки кода.
// @author       Black Owl
// @match        *://*/wp-admin/*
// @updateURL    https://raw.githubusercontent.com/blackowl0192/script_folder/main/wp-admin-tools.user.js
// @downloadURL  https://raw.githubusercontent.com/blackowl0192/script_folder/main/wp-admin-tools.user.js
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  /************************************************************
   * 0. ДОСТУПНЫЕ САЙТЫ
   * Скрипт запускается на встроенных доменах и на сайтах, включённых
   * вручную через настройки (localStorage), только внутри /wp-admin/.
   ************************************************************/
  const DEFAULT_SITES = [
    'easycourses.pro',
    'fastedu.pro',
    'courseplanet.shop',
    'helpersm.com',
    'smmfable.com',
    'onlysmm.pro',
    'zonefl.com',
    'freeskillup.com',
    'skilt.net',
    'mysundates.com',
    'feeldate.com',
    'prime2key.com',
    'playcodestore.com',
    'digitplaystore.com',
    'datelya.com',
    'edulecturers.com',
    'skillsmm.com',
    'learnway.shop',
    'studixio.com',
    'keymplace.com',
    'cs2void.com',
    'dota2void.com',
    'hottestcourse.com',
    'dotachamps.com',
    'cs2champs.com',
    'cs2money.shop',
    'yourlibrarium.com',
    'bestsocials.online',
    'profcourse.com',
    'playfun.pro',
    'cs2leader.com',
    'dota2leader.com',
    'dota2money.shop',
    'googolsell.com',
    'steambuy.pro',
    'cs2ultra.com',
    'dota2ultra.com',
    'megadota2.com',
    'megacs2.com',
    'cs2story.com',
    'dota2story.com',
    'cs2ultima.com',
    'cs2skin.pro',
    'dota2skin.pro',
    'dota2ultima.com',
    'smmmaster.net',
    'yourcourse.shop',
    'cs2stock.com',
    'dota2stock.com',
    'easytasks.org',
    'learnmarket.net',
    'bestseminar.net',
    'freelanceweb.online',
    'xxlcs2.com',
    'cs2lux.com',
    'dota2lux.com',
    'xxldota2.com',
    'flprofies.com',
    'educationwebs.com',
    'flmaster.net'
    
    
  ];

  const currentHost = window.location.hostname.replace(/^www\./, '');
  const currentPath = window.location.pathname;

  if (!currentPath.includes('/wp-admin/')) return;

  const EXTRA_SITE_KEY = 'bo_wp_admin_tools_site_enabled';
  const isDefaultSite = DEFAULT_SITES.includes(currentHost);
  const isExtraSite = !isDefaultSite && localStorage.getItem(EXTRA_SITE_KEY) === '1';

  if (!isDefaultSite && !isExtraSite) {
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', showEnableLauncher);
    } else {
      showEnableLauncher();
    }
    return;
  }

  function showEnableLauncher() {
    const id = 'bo-wp-enable-launcher';
    if (document.getElementById(id)) return;

    const s = document.createElement('style');
    s.textContent = `
      #${id} {
        position: fixed;
        bottom: 24px;
        right: 24px;
        z-index: 999999;
        display: flex;
        align-items: center;
        gap: 8px;
        background: linear-gradient(135deg, #1a2338 0%, #0e1525 100%);
        border: 1px solid #38455f;
        border-radius: 12px;
        padding: 10px 16px;
        color: #e8edf5;
        font: 600 13px/1.3 -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        cursor: pointer;
        box-shadow: 0 4px 20px rgba(0,0,0,.35);
        transition: transform .15s, box-shadow .15s;
      }
      #${id}:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 28px rgba(0,0,0,.45);
      }
      #${id} .bo-enable-ico {
        font-size: 18px;
        line-height: 1;
      }
      #${id} .bo-enable-host {
        color: #7eb8ff;
      }
      #${id} .bo-enable-close {
        margin-left: 4px;
        opacity: .5;
        font-size: 15px;
        line-height: 1;
      }
      #${id} .bo-enable-close:hover {
        opacity: 1;
      }
    `;
    document.head.appendChild(s);

    const btn = document.createElement('div');
    btn.id = id;
    btn.innerHTML = '<span class="bo-enable-ico">🔧</span>'
      + '<span>Включить <b>WP Admin Tools</b> на <span class="bo-enable-host">' + currentHost + '</span></span>'
      + '<span class="bo-enable-close" title="Скрыть">×</span>';
    document.body.appendChild(btn);

    btn.addEventListener('click', function(e) {
      if (e.target.closest('.bo-enable-close')) {
        btn.remove();
        return;
      }
      localStorage.setItem(EXTRA_SITE_KEY, '1');
      location.reload();
    });
  }

  /************************************************************
   * 1. ОБЩИЕ НАСТРОЙКИ ПАНЕЛИ
   ************************************************************/
  const APP_ID = 'bo-wp-admin-tools';
  const APP_NAME = 'WP Admin Tools';
  const STORAGE_KEY = 'bo_wp_admin_tools_panel_state_v2';
  const USER_AUTOFILL_DONE_KEY = 'bo_crm_user_autofill_done';

  // --- Режим отдельной вкладки ---
  // Маркер в URL, по которому новая вкладка понимает, что она «отдельная».
  const STANDALONE_URL_MARKER = 'bowa';
  // Флаг в sessionStorage: держит идентичность отдельной вкладки при навигации
  // внутри неё (sessionStorage копируется из открывающей вкладки один раз).
  const STANDALONE_SESSION_FLAG = 'bo_wp_admin_tools_standalone';
  // «Сердцебиение» отдельной вкладки в localStorage (своё на каждый домен),
  // чтобы остальные вкладки знали, что панель открыта отдельно.
  const STANDALONE_BEAT_KEY = 'bo_wp_admin_tools_standalone_beat_' + window.location.hostname;
  const STANDALONE_BEAT_INTERVAL = 2000;
  const STANDALONE_BEAT_STALE = 6000;

  let alreadyAutoFilledUser = false;
  let alreadyRedirectedToEdit = false;

  // Эта вкладка — отдельная?
  let isStandaloneTab = sessionStorage.getItem(STANDALONE_SESSION_FLAG) === '1';
  if (!isStandaloneTab) {
    try {
      const params = new URLSearchParams(window.location.search);
      if (params.get(STANDALONE_URL_MARKER) === 'tab') {
        isStandaloneTab = true;
        sessionStorage.setItem(STANDALONE_SESSION_FLAG, '1');
      }
    } catch (e) { /* no-op */ }
  }

  // Убираем маркер из URL, чтобы перезагрузка/навигация не плодила вкладки,
  // но идентичность отдельной вкладки сохраняется через sessionStorage.
  if (isStandaloneTab) {
    try {
      const url = new URL(window.location.href);
      if (url.searchParams.has(STANDALONE_URL_MARKER)) {
        url.searchParams.delete(STANDALONE_URL_MARKER);
        window.history.replaceState(window.history.state, document.title, url.href);
      }
    } catch (e) { /* no-op */ }
  }

  function loadState() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY)) || {};
    } catch (e) {
      return {};
    }
  }

  function saveState(state) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      ...loadState(),
      ...state
    }));
  }

  const savedState = loadState();

  /************************************************************
   * 2. ОБЩИЕ ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
   ************************************************************/
  function qs(selector, root = document) {
    return root.querySelector(selector);
  }

  function qsa(selector, root = document) {
    return Array.from(root.querySelectorAll(selector));
  }

  function setValue(selector, value) {
    const el = qs(selector);

    if (!el || value === undefined || value === null || value === '') {
      return false;
    }

    el.focus();
    el.value = value;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.dispatchEvent(new Event('blur', { bubbles: true }));

    return true;
  }

  function flashButton(btn, text = '✅ Готово', delay = 1500) {
    const oldText = btn.textContent;
    btn.textContent = text;
    setTimeout(() => {
      btn.textContent = oldText;
    }, delay);
  }

  function showStatus(text, type = 'info') {
    const status = qs('#bo-status');
    if (!status) return;

    status.textContent = text;
    status.className = `bo-status ${type}`;
  }


  /************************************************************
   * 2.1 СОХРАНЕНИЕ ДАННЫХ ПОЛЕЙ И НОРМАЛИЗАЦИЯ ДАТЫ
   ************************************************************/
  const FORM_STORAGE_KEY = 'bo_wp_admin_tools_form_values_v1';

  function loadFormValues() {
    try {
      return JSON.parse(localStorage.getItem(FORM_STORAGE_KEY)) || {};
    } catch (e) {
      return {};
    }
  }

  function saveFormValue(fieldId, value) {
    localStorage.setItem(FORM_STORAGE_KEY, JSON.stringify({
      ...loadFormValues(),
      [fieldId]: value
    }));
  }

  function restoreFormValues() {
    const values = loadFormValues();
    Object.keys(values).forEach(id => {
      const el = qs(`#${id}`, app);
      if (el && values[id] !== undefined && values[id] !== null) {
        el.value = values[id];
      }
    });
  }

  function bindPersistentField(id) {
    const el = qs(`#${id}`, app);
    if (!el) return;

    el.addEventListener('input', () => saveFormValue(id, el.value));
    el.addEventListener('change', () => saveFormValue(id, el.value));
  }

  /**
   * Приводит дату к формату DD.MM.YYYY HH:MM:SS.
   * Понимает варианты с лишними пробелами, запятыми, тире, слешами,
   * одинарными цифрами и ISO-подобный формат YYYY-MM-DD HH:MM:SS.
   */
  function normalizeDateTime(rawValue) {
    if (!rawValue) return null;

    let value = String(rawValue)
      .trim()
      .replace(/\s+/g, ' ')
      .replace(/[，,]+/g, ' ')
      .replace(/[\/\\]/g, '.')
      .replace(/\s*[–—-]\s*/g, '.')
      .replace(/\s*T\s*/i, ' ')
      .trim();

    // DD.MM.YYYY HH:MM[:SS]
    let match = value.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
    if (match) {
      const [, dd, mm, yyyy, hh, min, ss = '00'] = match;
      return `${dd.padStart(2, '0')}.${mm.padStart(2, '0')}.${yyyy} ${hh.padStart(2, '0')}:${min.padStart(2, '0')}:${ss.padStart(2, '0')}`;
    }

    // YYYY.MM.DD HH:MM[:SS]
    match = value.match(/^(\d{4})\.(\d{1,2})\.(\d{1,2})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
    if (match) {
      const [, yyyy, mm, dd, hh, min, ss = '00'] = match;
      return `${dd.padStart(2, '0')}.${mm.padStart(2, '0')}.${yyyy} ${hh.padStart(2, '0')}:${min.padStart(2, '0')}:${ss.padStart(2, '0')}`;
    }

    return null;
  }

  /************************************************************
   * 3. CSS — ДИЗАЙН ПАНЕЛИ
   ************************************************************/
  const style = document.createElement('style');
  style.textContent = `
    #${APP_ID} {
      position: fixed;
      top: ${savedState.top || 80}px;
      left: ${savedState.left || 80}px;
      width: ${savedState.width || 580}px;
      height: ${savedState.height || 520}px;
      min-width: 400px;
      min-height: 300px;
      z-index: 2147483000;
      background: #0f1629;
      color: #e8edf5;
      border: 1px solid #2b3650;
      border-radius: 16px;
      box-shadow: 0 20px 55px rgba(0,0,0,0.5), 0 2px 8px rgba(0,0,0,0.3);
      font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif;
      font-size: 13px;
      resize: both;
      overflow: hidden;
      box-sizing: border-box;
    }

    #${APP_ID}.bo-collapsed {
      height: 52px !important;
      min-height: 52px;
      resize: none;
    }

    #${APP_ID}.bo-fullscreen {
      top: 0 !important;
      left: 0 !important;
      width: 100vw !important;
      height: 100vh !important;
      min-width: 0;
      min-height: 0;
      border-radius: 0;
      border: 0;
      resize: none;
    }

    /* Отдельная вкладка: панель во весь экран, контент по центру колонкой */
    #${APP_ID}.bo-standalone {
      position: fixed;
      inset: 0 !important;
      top: 0 !important;
      left: 0 !important;
      width: 100vw !important;
      height: 100vh !important;
      min-width: 0;
      min-height: 0;
      border-radius: 0;
      border: 0;
      box-shadow: none;
      resize: none;
      background: #0b1120;
    }

    #${APP_ID}.bo-standalone .bo-header {
      cursor: default;
      justify-content: center;
      position: relative;
    }

    #${APP_ID}.bo-standalone .bo-header-buttons {
      position: absolute;
      right: 14px;
    }

    #${APP_ID}.bo-standalone .bo-tabs,
    #${APP_ID}.bo-standalone #bo-status,
    #${APP_ID}.bo-standalone .bo-content {
      max-width: 860px;
      margin-left: auto;
      margin-right: auto;
      width: 100%;
    }

    #${APP_ID} * {
      box-sizing: border-box;
    }

    .bo-header {
      height: 52px;
      background: linear-gradient(135deg, #1b2540, #0f1629);
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 0 12px 0 18px;
      cursor: move;
      border-bottom: 1px solid #2b3650;
      user-select: none;
    }

    .bo-title {
      font-size: 14px;
      font-weight: 800;
      letter-spacing: .3px;
      display: flex;
      align-items: center;
      gap: 9px;
    }

    .bo-title .bo-dot {
      width: 9px;
      height: 9px;
      border-radius: 50%;
      background: #22c55e;
      box-shadow: 0 0 0 3px rgba(34,197,94,0.18);
      flex: none;
    }

    .bo-title .bo-host {
      font-size: 11px;
      font-weight: 600;
      color: #8ea0bd;
      letter-spacing: 0;
    }

    .bo-header-buttons {
      display: flex;
      gap: 6px;
      align-items: center;
    }

    .bo-icon-btn {
      min-width: 30px;
      height: 30px;
      padding: 0 8px;
      border: 1px solid #38455f;
      background: #1a2338;
      color: #e8edf5;
      border-radius: 9px;
      cursor: pointer;
      font-size: 14px;
      line-height: 1;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 5px;
      transition: background .15s, border-color .15s;
    }

    .bo-icon-btn:hover {
      background: #273350;
      border-color: #4b5d7e;
    }

    .bo-icon-btn.bo-accent {
      background: #1d4ed8;
      border-color: #3b82f6;
      font-size: 12px;
      font-weight: 700;
    }

    .bo-icon-btn.bo-accent:hover {
      background: #2563eb;
    }

    .bo-body {
      height: calc(100% - 52px);
      display: flex;
      flex-direction: column;
    }

    .bo-tabs {
      display: flex;
      gap: 6px;
      padding: 10px 12px;
      background: #0f1629;
      border-bottom: 1px solid #2b3650;
    }

    .bo-tab {
      flex: 1;
      min-height: 40px;
      padding: 8px 6px;
      border: 1px solid #2b3650;
      background: #1a2338;
      color: #c3cee0;
      border-radius: 11px;
      cursor: pointer;
      font-size: 12.5px;
      font-weight: 700;
      line-height: 1.25;
      transition: background .15s, color .15s, border-color .15s;
    }

    .bo-tab:hover {
      background: #273350;
      color: #fff;
    }

    .bo-tab.active {
      background: linear-gradient(135deg, #2563eb, #1d4ed8);
      border-color: #3b82f6;
      color: #fff;
      box-shadow: 0 4px 12px rgba(37,99,235,0.35);
    }

    .bo-content {
      flex: 1;
      overflow: auto;
      padding: 14px;
      background: #0b1120;
    }

    .bo-panel {
      display: none;
      animation: bo-fade .18s ease;
    }

    .bo-panel.active {
      display: block;
    }

    @keyframes bo-fade {
      from { opacity: 0; transform: translateY(4px); }
      to { opacity: 1; transform: none; }
    }

    /* Индикатор нужной страницы */
    .bo-page-hint {
      display: flex;
      align-items: flex-start;
      gap: 8px;
      font-size: 12px;
      line-height: 1.4;
      padding: 9px 11px;
      border-radius: 10px;
      margin-bottom: 12px;
      border: 1px solid #38455f;
      background: #15203a;
      color: #c3cee0;
    }

    .bo-page-hint .bo-page-ico {
      flex: none;
      font-size: 13px;
      line-height: 1.3;
    }

    .bo-page-hint.ok {
      background: rgba(22,101,52,0.18);
      border-color: #166534;
      color: #bbf7d0;
    }

    .bo-page-hint.warn {
      background: rgba(146,64,14,0.16);
      border-color: #a16207;
      color: #fde68a;
    }

    .bo-page-hint a {
      color: inherit;
      font-weight: 700;
      text-decoration: underline;
    }

    .bo-section {
      background: #111a30;
      border: 1px solid #263150;
      border-radius: 13px;
      padding: 15px;
      margin-bottom: 12px;
    }

    .bo-section-title {
      font-size: 14px;
      font-weight: 800;
      margin-bottom: 10px;
      color: #f3f6fb;
      display: flex;
      align-items: center;
      gap: 7px;
    }

    .bo-note {
      font-size: 12.5px;
      color: #93a2c0;
      line-height: 1.5;
      margin-bottom: 11px;
    }

    .bo-grid-2 {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 10px;
    }

    .bo-btn-row {
      display: flex;
      gap: 8px;
      margin-top: 8px;
    }

    .bo-btn {
      padding: 10px 13px;
      border: 0;
      border-radius: 10px;
      background: #2563eb;
      color: #fff;
      cursor: pointer;
      font-weight: 700;
      font-size: 13px;
      transition: background .15s, transform .05s;
    }

    .bo-btn:hover {
      background: #1d4ed8;
    }

    .bo-btn:active {
      transform: translateY(1px);
    }

    .bo-btn.green {
      background: #16a34a;
    }

    .bo-btn.green:hover {
      background: #15803d;
    }

    .bo-btn.purple {
      background: #7c3aed;
    }

    .bo-btn.purple:hover {
      background: #6d28d9;
    }

    .bo-btn.gray {
      background: #334155;
    }

    .bo-btn.gray:hover {
      background: #475569;
    }

    .bo-input,
    .bo-textarea {
      width: 100%;
      background: #060b18;
      color: #f3f6fb;
      border: 1px solid #2b3650;
      border-radius: 10px;
      padding: 10px 11px;
      margin-bottom: 10px;
      outline: none;
      font-size: 13px;
      transition: border-color .15s, box-shadow .15s;
    }

    .bo-input:focus,
    .bo-textarea:focus {
      border-color: #3b82f6;
      box-shadow: 0 0 0 3px rgba(59,130,246,0.18);
    }

    .bo-textarea {
      min-height: 130px;
      resize: vertical;
      font-family: "SF Mono", Consolas, monospace;
      line-height: 1.5;
    }

    .bo-label {
      display: block;
      font-size: 12px;
      color: #c3cee0;
      margin-bottom: 5px;
      font-weight: 700;
    }

    .bo-status {
      font-size: 12px;
      padding: 9px 12px;
      border-radius: 10px;
      margin: 0 14px 12px 14px;
      background: #15203a;
      color: #c3cee0;
      border: 1px solid #2b3650;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .bo-status::before {
      content: "ℹ️";
      font-size: 13px;
      flex: none;
    }

    .bo-status.ok {
      color: #bbf7d0;
      border-color: #166534;
      background: rgba(22,101,52,0.16);
    }

    .bo-status.ok::before { content: "✅"; }

    .bo-status.warn {
      color: #fde68a;
      border-color: #a16207;
      background: rgba(146,64,14,0.14);
    }

    .bo-status.warn::before { content: "⚠️"; }

    .bo-status.error {
      color: #fecaca;
      border-color: #b91c1c;
      background: rgba(153,27,27,0.16);
    }

    .bo-status.error::before { content: "⛔"; }

    /* Справка */
    .bo-help {
      display: none;
      font-size: 12.5px;
      line-height: 1.55;
      color: #c3cee0;
      background: #111a30;
      border: 1px solid #263150;
      border-radius: 12px;
      padding: 14px;
      margin-bottom: 12px;
    }

    .bo-help.active { display: block; }

    .bo-help h4 {
      margin: 0 0 6px;
      font-size: 13px;
      color: #f3f6fb;
    }

    .bo-help p { margin: 0 0 10px; }
    .bo-help p:last-child { margin-bottom: 0; }
    .bo-help b { color: #e8edf5; }

    .bo-site-info {
      margin-top: 12px;
      padding-top: 10px;
      border-top: 1px solid #263150;
    }
    .bo-site-info h4 {
      margin: 0 0 4px;
      font-size: 13px;
      color: #f3f6fb;
    }
    .bo-btn-link {
      background: none;
      border: none;
      color: #ff7b7b;
      font: inherit;
      text-decoration: underline;
      cursor: pointer;
      padding: 0;
    }
    .bo-btn-link:hover { color: #ff5252; }

    /* Плашка «открыт в отдельной вкладке» */
    #${APP_ID}.bo-remote .bo-body { display: none; }

    #${APP_ID}.bo-remote {
      height: 52px !important;
      min-height: 52px;
      width: ${savedState.width || 580}px;
      resize: none;
    }

    .bo-remote-pill {
      display: none;
      align-items: center;
      gap: 10px;
      height: 100%;
      padding: 0 14px;
      font-size: 12.5px;
      color: #c3cee0;
    }

    #${APP_ID}.bo-remote .bo-remote-pill { display: flex; }
    #${APP_ID}.bo-remote .bo-header { display: none; }

    .bo-remote-pill .bo-remote-ico {
      font-size: 15px;
    }

    .bo-remote-pill .bo-remote-text {
      flex: 1;
      line-height: 1.3;
    }

    .bo-remote-pill button {
      border: 1px solid #38455f;
      background: #1a2338;
      color: #e8edf5;
      border-radius: 8px;
      padding: 6px 9px;
      font-size: 11.5px;
      font-weight: 700;
      cursor: pointer;
    }

    .bo-remote-pill button:hover { background: #273350; }
  `;
  document.head.appendChild(style);

  /************************************************************
   * 4. HTML — ПАНЕЛЬ И ВКЛАДКИ
   ************************************************************/
  const oldApp = qs(`#${APP_ID}`);
  if (oldApp) oldApp.remove();

  const app = document.createElement('div');
  app.id = APP_ID;

  app.innerHTML = `
    <div class="bo-remote-pill">
      <span class="bo-remote-ico">⧉</span>
      <span class="bo-remote-text" id="bo-remote-text">Панель открыта в отдельной вкладке браузера.</span>
      <button id="bo-remote-use-here" title="Вернуть панель на эту страницу">Открыть здесь</button>
    </div>

    <div class="bo-header">
      <div class="bo-title">
        <span class="bo-dot"></span>
        <span>WP Admin Tools</span>
        <span class="bo-host">${currentHost}</span>
      </div>
      <div class="bo-header-buttons">
        <button class="bo-icon-btn bo-accent" id="bo-standalone-btn" title="Открыть панель в отдельной вкладке браузера">⧉ Вкладка</button>
        <button class="bo-icon-btn" id="bo-help-btn" title="Справка по панели">?</button>
        <button class="bo-icon-btn" id="bo-fullscreen-btn" title="Развернуть на весь экран">⛶</button>
        <button class="bo-icon-btn" id="bo-collapse-btn" title="Свернуть">—</button>
        <button class="bo-icon-btn" id="bo-close-btn" title="Закрыть">×</button>
      </div>
    </div>

    <div class="bo-body">
      <div class="bo-tabs">
        <button class="bo-tab active" data-tab="user-db">Добавление юзера в БД</button>
        <button class="bo-tab" data-tab="order-chb">Редактирование ордера ЧБ</button>
        <button class="bo-tab" data-tab="log-edit">Редактирование ЛОГ</button>
      </div>

      <div id="bo-status" class="bo-status">Готово. ${isExtraSite ? 'Сайт добавлен вручную' : 'Встроенный сайт'}: ${currentHost}</div>

      <div class="bo-content">
        <div class="bo-help" id="bo-help">
          <h4>Как пользоваться панелью</h4>
          <p><b>Добавление юзера в БД</b> — на страницах <b>user-new.php</b> / <b>user-edit.php</b>: вставь данные пользователя и нажми «Заполнить».</p>
          <p><b>Редактирование ордера ЧБ</b> — на странице заказа WooCommerce: меняет товары, дату, PAN, статус и делает очистку ЧБ.</p>
          <p><b>Редактирование ЛОГ</b> — на странице журнала (WSAL): создаёт шаблонную запись, меняет IP/дату, дублирует строки, распределяет время.</p>
          <p><b>⧉ Вкладка</b> — открывает панель в отдельной вкладке браузера на весь экран. Пока она открыта, на остальных страницах панель сворачивается в компактную плашку и не мешает.</p>
          <p>Индикатор над разделом подсказывает, открыта ли нужная страница для текущей вкладки.</p>
          <div class="bo-site-info">
            <h4>Сайт: ${currentHost}</h4>
            <p>${isExtraSite
              ? 'Добавлен вручную. <button class="bo-btn-link" id="bo-site-disable">Отключить на этом сайте</button>'
              : 'Встроенный (из списка по умолчанию). Чтобы включить скрипт на новом сайте, откройте его <b>/wp-admin/</b> — появится кнопка «Включить».'
            }</p>
          </div>
        </div>

        <div class="bo-panel active" data-panel="user-db">
          <div class="bo-page-hint" data-hint="user-db"></div>
          <div class="bo-section">
            <div class="bo-section-title">Добавление юзера в БД</div>
            <div class="bo-note">
              Работает на страницах <b>user-new.php</b> и <b>user-edit.php</b>. Автоматическая подстановка отключена: данные вставляются из буфера только по кнопке или вручную.
            </div>

            <label class="bo-label">Данные пользователя</label>
            <textarea id="bo-user-data" class="bo-textarea" placeholder="ID юзера\nid923985978\nИмя\nMark Ivanova\nПочта\nmark.ivanova@testuserdb.com\nПароль\nFKwVtMNp7\nАдрес\n...\nГород\n...\nПосткод\n...\nСтрана\n...\nТелефон\n..."></textarea>

            <div class="bo-btn-row">
              <button class="bo-btn gray" id="bo-user-read-clipboard">Вставить из буфера</button>
              <button class="bo-btn green" id="bo-user-fill">Заполнить</button>
            </div>
          </div>
        </div>

        <div class="bo-panel" data-panel="order-chb">
          <div class="bo-page-hint" data-hint="order-chb"></div>
          <div class="bo-section">
            <div class="bo-section-title">Товары ордера</div>
            <div class="bo-note">
              Можно вставлять напрямую из Excel: <b>Полная цена</b> + <b>Кол-во лекции</b> — для сайтов с курсами. Либо для сайтов с играми: <b>Расчетная цена</b> + <b>Кол-во игр</b>.
            </div>

            <label class="bo-label">Данные товаров из Excel или вручную</label>
            <textarea id="bo-order-items-data" class="bo-textarea" placeholder="Полная цена&#9;Кол-во лекции
126,00&#9;35,00
134,00&#9;25,00
90,00&#9;25,00"></textarea>

            <button class="bo-btn green" id="bo-order-items-apply" style="width:100%;">Изменить товары</button>
            <button class="bo-btn" id="bo-order-create" style="width:100%;margin-top:8px;">Создать ордер</button>
          </div>

          <div class="bo-section">
            <div class="bo-section-title">Редактирование ордера ЧБ</div>
            <div class="bo-note">
              Заполняет дату ордера, PAN, ставит статус Completed и выполняет очистку ЧБ.
            </div>

            <label class="bo-label">Дата ордера</label>
            <input id="bo-order-date" class="bo-input" placeholder="21.10.2025 21:00:53">

            <label class="bo-label">PAN</label>
            <input id="bo-order-tx" class="bo-input" placeholder="PAN">

            <div class="bo-btn-row">
              <button class="bo-btn green" id="bo-order-apply">Применить</button>
              <button class="bo-btn" id="bo-order-update">Update</button>
            </div>

            <button class="bo-btn purple" id="bo-order-chb-fix" style="width:100%;margin-top:10px;">Изменить ЧБ</button>
          </div>
        </div>

        <div class="bo-panel" data-panel="log-edit">
          <div class="bo-page-hint" data-hint="log-edit"></div>
          <div class="bo-section">
            <div class="bo-section-title">Редактирование ЛОГ</div>
            <div class="bo-note">
              Меняет IP, дату, дублирует строки и распределяет время по диапазону.
            </div>

            <label class="bo-label">Имя User для шаблонной записи</label>
            <input id="bo-log-template-user-name" class="bo-input" placeholder="Wassim Elghazi">
            <button class="bo-btn green" id="bo-log-create-template" style="width:100%;margin-bottom:10px;">Создать шаблонную запись</button>

            <label class="bo-label">IP</label>
            <input id="bo-log-ip" class="bo-input" placeholder="192.168.1.1">
            <button class="bo-btn" id="bo-log-change-ip" style="width:100%;margin-bottom:10px;">Изменить IP</button>

            <label class="bo-label">Дата</label>
            <input id="bo-log-date" class="bo-input" placeholder="16.10.2025 20:26:18">
            <button class="bo-btn" id="bo-log-change-date" style="width:100%;margin-bottom:10px;">Изменить дату</button>

            <label class="bo-label">Количество строк для дублирования</label>
            <input id="bo-log-duplicate-count" class="bo-input" type="number" value="16" min="1">
            <button class="bo-btn green" id="bo-log-duplicate" style="width:100%;margin-bottom:10px;">Clear & Duplicate</button>

            <div class="bo-grid-2">
              <div>
                <label class="bo-label">Время от, 24ч</label>
                <input id="bo-log-time-from" class="bo-input" type="text" value="10:15:00" placeholder="10:15:00">
              </div>
              <div>
                <label class="bo-label">Время до, 24ч</label>
                <input id="bo-log-time-to" class="bo-input" type="text" value="12:20:00" placeholder="12:20:00">
              </div>
            </div>

            <label class="bo-label">Created — время из полной даты</label>
            <input id="bo-log-created-datetime" class="bo-input" type="text" placeholder="02.11.2025 22:03:58">
            <div class="bo-note" style="margin-bottom:10px;">
              Можно вставить полную дату. Скрипт удалит лишние пробелы, отбросит дату и возьмёт только время.
            </div>

            <button class="bo-btn purple" id="bo-log-time-range" style="width:100%;">Применить диапазон</button>
          </div>
        </div>
      </div>
    </div>
  `;

  document.body.appendChild(app);

  /************************************************************
   * 5. ПЕРЕКЛЮЧЕНИЕ ВКЛАДОК
   ************************************************************/
  const tabs = qsa('.bo-tab', app);
  const panels = qsa('.bo-panel', app);

  tabs.forEach(tab => {
    tab.addEventListener('click', () => {
      const target = tab.dataset.tab;

      tabs.forEach(t => t.classList.remove('active'));
      panels.forEach(p => p.classList.remove('active'));

      tab.classList.add('active');
      qs(`[data-panel="${target}"]`, app).classList.add('active');
      saveState({ activeTab: target });
      updatePageHint(target);
    });
  });

  /**
   * Определяет, открыта ли нужная для вкладки страница wp-admin.
   * Возвращает { ok, text, linkUrl, linkText }.
   */
  function detectPageMatch(target) {
    const origin = window.location.origin;

    if (target === 'user-db') {
      const ok = currentPath === '/wp-admin/user-new.php' || currentPath === '/wp-admin/user-edit.php';
      return ok
        ? { ok: true, text: 'Вы на странице пользователя — кнопки сработают.' }
        : {
            ok: false,
            text: 'Откройте страницу создания пользователя:',
            linkUrl: `${origin}/wp-admin/user-new.php`,
            linkText: 'user-new.php'
          };
    }

    if (target === 'order-chb') {
      const ok = Boolean(
        qs('#order_line_items') ||
        qs('.woocommerce-order-data') ||
        qs('h2.woocommerce-order-data__heading')
      );
      return ok
        ? { ok: true, text: 'Открыт заказ WooCommerce — кнопки сработают.' }
        : {
            ok: false,
            text: 'Откройте нужный заказ в разделе заказов:',
            linkUrl: `${origin}/wp-admin/admin.php?page=wc-orders`,
            linkText: 'Список заказов'
          };
    }

    if (target === 'log-edit') {
      const isLogPage = /[?&]page=wsal-auditlog/.test(window.location.search);
      const hasLogTable = Boolean(qs('.column-crtd, .column-scip, .column-event_type'));
      const ok = isLogPage || hasLogTable;
      return ok
        ? { ok: true, text: 'Открыт журнал активности — кнопки сработают.' }
        : {
            ok: false,
            text: 'Откройте журнал активности (WSAL):',
            linkUrl: `${origin}/wp-admin/admin.php?page=wsal-auditlog`,
            linkText: 'Журнал активности'
          };
    }

    return { ok: true, text: '' };
  }

  function updatePageHint(target) {
    const hint = qs(`.bo-page-hint[data-hint="${target}"]`, app);
    if (!hint) return;

    const match = detectPageMatch(target);
    hint.classList.toggle('ok', match.ok);
    hint.classList.toggle('warn', !match.ok);

    const icon = match.ok ? '✅' : '➜';
    let html = `<span class="bo-page-ico">${icon}</span><span>${match.text}`;
    if (!match.ok && match.linkUrl) {
      html += ` <a href="${match.linkUrl}">${match.linkText}</a>`;
    }
    html += '</span>';
    hint.innerHTML = html;
  }

  function refreshAllPageHints() {
    ['user-db', 'order-chb', 'log-edit'].forEach(updatePageHint);
  }

  refreshAllPageHints();

  if (savedState.activeTab) {
    const savedTab = qs(`[data-tab="${savedState.activeTab}"]`, app);
    if (savedTab) savedTab.click();
  }

  /************************************************************
   * 5.1 СПРАВКА
   ************************************************************/
  const helpBtn = qs('#bo-help-btn', app);
  const helpBox = qs('#bo-help', app);
  if (helpBtn && helpBox) {
    helpBtn.addEventListener('click', () => {
      helpBox.classList.toggle('active');
    });
  }

  const siteDisableBtn = qs('#bo-site-disable', app);
  if (siteDisableBtn) {
    siteDisableBtn.addEventListener('click', () => {
      if (confirm('Отключить WP Admin Tools на ' + currentHost + '? Скрипт перестанет запускаться здесь до повторного включения.')) {
        localStorage.removeItem(EXTRA_SITE_KEY);
        location.reload();
      }
    });
  }

  /************************************************************
   * 6. ПЕРЕТАСКИВАНИЕ ПАНЕЛИ
   ************************************************************/
  const header = qs('.bo-header', app);
  let isDragging = false;
  let offsetX = 0;
  let offsetY = 0;

  header.addEventListener('mousedown', (e) => {
    if (e.target.tagName === 'BUTTON') return;
    if (app.classList.contains('bo-fullscreen')) return;

    isDragging = true;
    offsetX = e.clientX - app.offsetLeft;
    offsetY = e.clientY - app.offsetTop;
    document.body.style.userSelect = 'none';
  });

  document.addEventListener('mousemove', (e) => {
    if (!isDragging) return;

    const left = Math.max(0, e.clientX - offsetX);
    const top = Math.max(0, e.clientY - offsetY);

    app.style.left = `${left}px`;
    app.style.top = `${top}px`;
  });

  document.addEventListener('mouseup', () => {
    if (!isDragging) return;

    isDragging = false;
    document.body.style.userSelect = '';

    saveState({
      left: app.offsetLeft,
      top: app.offsetTop
    });
  });

  /************************************************************
   * 7. РЕСАЙЗ + СВЕРНУТЬ / ЗАКРЫТЬ
   ************************************************************/
  const resizeObserver = new ResizeObserver(() => {
    if (app.classList.contains('bo-collapsed')) return;
    if (app.classList.contains('bo-fullscreen')) return;

    saveState({
      width: app.offsetWidth,
      height: app.offsetHeight
    });
  });
  resizeObserver.observe(app);

  const fullscreenBtn = qs('#bo-fullscreen-btn', app);
  const collapseBtn = qs('#bo-collapse-btn', app);
  const closeBtn = qs('#bo-close-btn', app);

  fullscreenBtn.addEventListener('click', () => {
    if (app.classList.contains('bo-collapsed')) {
      app.classList.remove('bo-collapsed');
      collapseBtn.textContent = '—';
      saveState({ collapsed: false });
    }

    app.classList.toggle('bo-fullscreen');
    const fullscreen = app.classList.contains('bo-fullscreen');
    fullscreenBtn.textContent = fullscreen ? '❐' : '⛶';
    fullscreenBtn.title = fullscreen ? 'Вернуть прежний размер' : 'Развернуть на весь экран';
    saveState({ fullscreen });
  });

  collapseBtn.addEventListener('click', () => {
    app.classList.toggle('bo-collapsed');
    const collapsed = app.classList.contains('bo-collapsed');
    collapseBtn.textContent = collapsed ? '+' : '—';
    saveState({ collapsed });
  });

  closeBtn.addEventListener('click', () => {
    app.remove();
  });

  if (savedState.collapsed) {
    app.classList.add('bo-collapsed');
    collapseBtn.textContent = '+';
  }

  if (savedState.fullscreen && !savedState.collapsed) {
    app.classList.add('bo-fullscreen');
    fullscreenBtn.textContent = '❐';
    fullscreenBtn.title = 'Вернуть прежний размер';
  }

  /**
   * Не позволяет стилям сайта или старым координатам скрыть панель.
   * Если панель оказалась за пределами экрана, возвращает её в видимую область.
   */
  function ensurePanelVisible() {
    if (!app.isConnected) return;

    app.style.setProperty('display', 'block', 'important');
    app.style.setProperty('visibility', 'visible', 'important');
    app.style.setProperty('opacity', '1', 'important');
    app.style.setProperty('position', 'fixed', 'important');
    app.style.setProperty('z-index', '2147483647', 'important');

    if (app.classList.contains('bo-fullscreen')) return;
    if (app.classList.contains('bo-standalone')) return;
    if (app.classList.contains('bo-remote')) return;

    let rect = app.getBoundingClientRect();

    if (rect.width > window.innerWidth) {
      app.style.width = `${Math.max(390, window.innerWidth - 20)}px`;
    }

    if (rect.height > window.innerHeight) {
      app.style.height = `${Math.max(280, window.innerHeight - 20)}px`;
    }

    rect = app.getBoundingClientRect();
    const isOutsideViewport =
      rect.right < 48 ||
      rect.bottom < 48 ||
      rect.left > window.innerWidth - 48 ||
      rect.top > window.innerHeight - 48;

    if (isOutsideViewport) {
      const safeLeft = Math.max(10, window.innerWidth - Math.min(rect.width, window.innerWidth - 20) - 10);
      app.style.left = `${safeLeft}px`;
      app.style.top = '20px';
      saveState({ left: safeLeft, top: 20 });
    }
  }

  ensurePanelVisible();
  setTimeout(ensurePanelVisible, 500);
  setTimeout(ensurePanelVisible, 2000);
  window.addEventListener('resize', ensurePanelVisible);

  /************************************************************
   * 7.5 ОТДЕЛЬНАЯ ВКЛАДКА
   ************************************************************/
  const standaloneBtn = qs('#bo-standalone-btn', app);
  const remoteUseHereBtn = qs('#bo-remote-use-here', app);
  const remoteTextEl = qs('#bo-remote-text', app);

  // Уникальный идентификатор этой вкладки, чтобы отличать своё «сердцебиение».
  const TAB_ID = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

  function readStandaloneBeat() {
    try {
      const raw = localStorage.getItem(STANDALONE_BEAT_KEY);
      if (!raw) return null;
      const data = JSON.parse(raw);
      if (!data || typeof data.ts !== 'number') return null;
      if (Date.now() - data.ts > STANDALONE_BEAT_STALE) return null;
      return data;
    } catch (e) {
      return null;
    }
  }

  // Открыта ли отдельная вкладка в ДРУГОЙ вкладке (не в этой).
  function standaloneOpenElsewhere() {
    const beat = readStandaloneBeat();
    return Boolean(beat && beat.tabId !== TAB_ID);
  }

  // --- Поведение самой отдельной вкладки ---
  function initStandaloneTab() {
    app.classList.add('bo-standalone');
    app.classList.remove('bo-collapsed', 'bo-fullscreen', 'bo-remote');

    // В отдельной вкладке не нужны «свернуть», «во весь экран» и «ещё одна вкладка».
    if (standaloneBtn) standaloneBtn.style.display = 'none';
    if (collapseBtn) collapseBtn.style.display = 'none';
    if (fullscreenBtn) fullscreenBtn.style.display = 'none';
    if (closeBtn) {
      closeBtn.title = 'Закрыть отдельную вкладку';
      closeBtn.addEventListener('click', () => {
        try { window.close(); } catch (e) { /* no-op */ }
      });
    }

    const baseTitle = `${APP_NAME} · ${currentHost}`;
    document.title = baseTitle;

    function beat() {
      try {
        localStorage.setItem(STANDALONE_BEAT_KEY, JSON.stringify({ tabId: TAB_ID, ts: Date.now() }));
      } catch (e) { /* no-op */ }
    }
    beat();
    const beatTimer = setInterval(beat, STANDALONE_BEAT_INTERVAL);

    // При закрытии вкладки убираем «сердцебиение», чтобы другие вкладки сразу вернулись.
    window.addEventListener('beforeunload', () => {
      clearInterval(beatTimer);
      try {
        const current = readStandaloneBeat();
        if (!current || current.tabId === TAB_ID) {
          localStorage.removeItem(STANDALONE_BEAT_KEY);
        }
      } catch (e) { /* no-op */ }
    });
  }

  // --- Поведение обычных вкладок, когда отдельная вкладка открыта ---
  function applyRemoteState() {
    if (isStandaloneTab) return;

    const elsewhere = standaloneOpenElsewhere();
    const isRemote = app.classList.contains('bo-remote');

    if (elsewhere && !isRemote) {
      app.classList.add('bo-remote');
      if (remoteTextEl) {
        remoteTextEl.textContent = `Панель открыта в отдельной вкладке «${APP_NAME} · ${currentHost}». Переключитесь на неё или нажмите «Открыть здесь».`;
      }
    } else if (!elsewhere && isRemote) {
      app.classList.remove('bo-remote');
      ensurePanelVisible();
    }

    if (standaloneBtn) {
      standaloneBtn.disabled = elsewhere;
      standaloneBtn.style.opacity = elsewhere ? '0.5' : '';
      standaloneBtn.style.cursor = elsewhere ? 'not-allowed' : '';
    }
  }

  function openStandalone() {
    if (standaloneOpenElsewhere()) {
      showStatus(`Отдельная вкладка уже открыта — найдите вкладку «${APP_NAME} · ${currentHost}».`, 'warn');
      return;
    }
    try {
      const url = new URL(window.location.href);
      url.searchParams.set(STANDALONE_URL_MARKER, 'tab');
      window.open(url.href, '_blank');
      showStatus('Открываю панель в отдельной вкладке…', 'ok');
    } catch (e) {
      showStatus('Не удалось открыть отдельную вкладку.', 'error');
    }
  }

  if (isStandaloneTab) {
    initStandaloneTab();
  } else {
    if (standaloneBtn) standaloneBtn.addEventListener('click', openStandalone);

    // «Открыть здесь» — временно вернуть панель на текущую страницу,
    // не закрывая отдельную вкладку.
    let forcedLocalUntil = 0;
    if (remoteUseHereBtn) {
      remoteUseHereBtn.addEventListener('click', () => {
        forcedLocalUntil = Date.now() + 60000;
        app.classList.remove('bo-remote');
        ensurePanelVisible();
      });
    }

    applyRemoteState();
    setInterval(() => {
      if (Date.now() < forcedLocalUntil && standaloneOpenElsewhere()) return;
      applyRemoteState();
    }, STANDALONE_BEAT_INTERVAL);

    // Другая вкладка могла открыться/закрыться — реагируем сразу.
    window.addEventListener('storage', (e) => {
      if (e.key === STANDALONE_BEAT_KEY) {
        if (Date.now() < forcedLocalUntil && standaloneOpenElsewhere()) return;
        applyRemoteState();
      }
    });
  }

  /************************************************************
   * 8. ВКЛАДКА 1 — ДОБАВЛЕНИЕ ЮЗЕРА В БД
   ************************************************************/
  function parseUserData(data) {
    const lines = String(data || '')
      .trim()
      .split(/\r?\n/)
      .map(line => line.trim())
      .filter(Boolean);

    const result = {};

    for (let i = 0; i < lines.length; i++) {
      const key = lines[i].toLowerCase();
      const value = lines[i + 1];
      if (!value) continue;

      if (key.includes('id юзера')) {
        result.id = value;
        i++;
      } else if (key.includes('имя')) {
        result.name = value;
        i++;
      } else if (key.includes('почта')) {
        result.email = value;
        i++;
      } else if (key.includes('пароль')) {
        result.password = value;
        i++;
      } else if (key.includes('адрес')) {
        result.address = value;
        i++;
      } else if (key.includes('город')) {
        result.city = value;
        i++;
      } else if (key.includes('пост код') || key.includes('посткод')) {
        result.postcode = value;
        i++;
      } else if (key.includes('страна')) {
        result.state = value;
        result.country = value;
        i++;
      } else if (key.includes('телефон')) {
        result.phone = value;
        i++;
      }
    }

    return result;
  }

  function isValidClipboardUserData(text) {
    return Boolean(
      text &&
      text.includes('ID юзера') &&
      text.includes('Имя') &&
      text.includes('Почта') &&
      text.includes('Пароль')
    );
  }

  function fillUserForm(rawData) {
    const isUserNewPage = currentPath === '/wp-admin/user-new.php';
    const isUserEditPage = currentPath === '/wp-admin/user-edit.php';

    if (!isUserNewPage && !isUserEditPage) {
      showStatus('Вкладка юзера работает только на user-new.php или user-edit.php', 'warn');
      return false;
    }

    if (!rawData || !rawData.trim()) {
      showStatus('Нет данных пользователя для заполнения', 'warn');
      return false;
    }

    const userData = parseUserData(rawData);

    if (!userData.id && !userData.email && !userData.password) {
      showStatus('Данные не похожи на данные пользователя', 'error');
      return false;
    }

    const fullName = userData.name || '';
    const nameParts = fullName.split(' ').filter(Boolean);
    const firstName = nameParts[0] || '';
    const lastName = nameParts.slice(1).join(' ') || '';

    setValue('input[name="user_login"]', userData.id);
    setValue('input[name="email"]', userData.email);
    setValue('input[name="first_name"]', firstName);
    setValue('input[name="last_name"]', lastName);
    setValue('input[name="pass1"]', userData.password);

    setValue('input[name="billing_first_name"]', firstName);
    setValue('input[name="billing_last_name"]', lastName);
    setValue('input[name="billing_email"]', userData.email);
    setValue('input[name="billing_address_1"]', userData.address);
    setValue('input[name="billing_city"]', userData.city);
    setValue('input[name="billing_postcode"]', userData.postcode);
    setValue('input[name="billing_state"]', userData.state);
    setValue('input[name="billing_phone"]', userData.phone);

    setValue('input[name="shipping_first_name"]', firstName);
    setValue('input[name="shipping_last_name"]', lastName);
    setValue('input[name="shipping_address_1"]', userData.address);
    setValue('input[name="shipping_city"]', userData.city);
    setValue('input[name="shipping_postcode"]', userData.postcode);
    setValue('input[name="shipping_state"]', userData.state);

    const notificationCheckbox = qs('input[name="send_user_notification"]');
    if (notificationCheckbox) {
      notificationCheckbox.checked = false;
      notificationCheckbox.dispatchEvent(new Event('change', { bubbles: true }));
    }

    setTimeout(() => {
      const copyBillingBtn = qs('#copy_billing');
      if (copyBillingBtn) copyBillingBtn.click();
    }, 300);

    if (isUserEditPage) {
      sessionStorage.setItem(USER_AUTOFILL_DONE_KEY, '1');
    }

    showStatus('Форма пользователя заполнена', 'ok');
    return true;
  }

  async function readUserClipboardToTextarea() {
    const textarea = qs('#bo-user-data', app);

    try {
      const clipboardText = await navigator.clipboard.readText();

      if (!clipboardText) {
        showStatus('Буфер обмена пустой', 'warn');
        return false;
      }

      textarea.value = clipboardText;
      saveFormValue('bo-user-data', clipboardText);
      showStatus('Данные вставлены из буфера', 'ok');
      return true;
    } catch (err) {
      showStatus('Не удалось прочитать буфер обмена. Вставь данные вручную.', 'error');
      console.warn(err);
      return false;
    }
  }

  async function autoFillUserFromClipboard() {
    const isUserNewPage = currentPath === '/wp-admin/user-new.php';
    const isUserEditPage = currentPath === '/wp-admin/user-edit.php';

    if (!isUserNewPage && !isUserEditPage) return;
    if (alreadyAutoFilledUser) return;

    if (isUserEditPage && sessionStorage.getItem(USER_AUTOFILL_DONE_KEY) === '1') {
      showStatus('Edit user уже был заполнен. Повторный автозапуск остановлен.', 'warn');
      return;
    }

    try {
      const clipboardText = await navigator.clipboard.readText();

      if (!isValidClipboardUserData(clipboardText)) return;

      qs('#bo-user-data', app).value = clipboardText;

      if (fillUserForm(clipboardText)) {
        alreadyAutoFilledUser = true;
      }
    } catch (err) {
      console.warn('Не удалось автоматически прочитать буфер обмена:', err);
    }
  }

  function autoOpenEditUserAfterCreate() {
    const isUserNewPage = currentPath === '/wp-admin/user-new.php';
    if (!isUserNewPage || alreadyRedirectedToEdit) return;

    const editUserLink = qsa('a').find(a => {
      const text = a.textContent.trim().toLowerCase();
      return text.includes('edit user') && a.href && a.href.includes('user-edit.php');
    });

    if (!editUserLink) return;

    alreadyRedirectedToEdit = true;
    showStatus('Найдена ссылка Edit user. Выполняю переход.', 'ok');

    setTimeout(() => {
      window.location.href = editUserLink.href;
    }, 700);
  }

  function initUserTab() {
    const isUserNewPage = currentPath === '/wp-admin/user-new.php';
    const isUserEditPage = currentPath === '/wp-admin/user-edit.php';

    if (isUserNewPage) {
      sessionStorage.removeItem(USER_AUTOFILL_DONE_KEY);
    }

    qs('#bo-user-read-clipboard', app).addEventListener('click', async (e) => {
      const ok = await readUserClipboardToTextarea();
      if (ok) flashButton(e.currentTarget, '✅ Вставлено');
    });

    qs('#bo-user-fill', app).addEventListener('click', (e) => {
      const rawData = qs('#bo-user-data', app).value;
      if (fillUserForm(rawData)) flashButton(e.currentTarget, '✅ Заполнено');
    });

    // Автоматическое чтение буфера и автоподстановка отключены.
    // Заполнение запускается только вручную кнопками во вкладке.

    setTimeout(autoOpenEditUserAfterCreate, 1000);
    setTimeout(autoOpenEditUserAfterCreate, 2500);
    setTimeout(autoOpenEditUserAfterCreate, 4500);
  }

  /************************************************************
   * 9. ВКЛАДКА 2 — РЕДАКТИРОВАНИЕ ОРДЕРА ЧБ
   ************************************************************/
  /**
   * Выбирает метод оплаты картой.
   * Сначала проверяет стандартные поля WooCommerce, затем другие select,
   * связанные с payment method. Подходит для Payment by card, Pay by card
   * и любых других вариантов, содержащих "card".
   */
  function selectCardPaymentMethod() {
    const preferredSelectors = [
      '#_payment_method',
      'select[name="_payment_method"]',
      '#payment_method',
      'select[name="payment_method"]'
    ];

    const paymentSelects = [];
    preferredSelectors.forEach(selector => {
      const select = qs(selector);
      if (select && !paymentSelects.includes(select)) paymentSelects.push(select);
    });

    qsa('select').forEach(select => {
      const fieldKey = `${select.id || ''} ${select.name || ''}`;
      if (/payment.?method/i.test(fieldKey) && !paymentSelects.includes(select)) {
        paymentSelects.push(select);
      }
    });

    let bestMatch = null;

    paymentSelects.forEach(select => {
      Array.from(select.options || []).forEach(option => {
        const text = String(option.textContent || '').trim();
        const value = String(option.value || '').trim();
        const searchable = `${text} ${value}`.toLowerCase();

        if (!searchable.includes('card')) return;

        const normalizedText = text.toLowerCase().replace(/\s+/g, ' ').trim();
        let score = 10;

        if (normalizedText === 'payment by card') score = 100;
        else if (normalizedText === 'pay by card') score = 90;
        else if (/payment\s+by\s+card/i.test(normalizedText)) score = 80;
        else if (/pay\s+by\s+card/i.test(normalizedText)) score = 70;

        if (!bestMatch || score > bestMatch.score) {
          bestMatch = { select, option, score };
        }
      });
    });

    if (!bestMatch) return false;

    const { select, option } = bestMatch;
    Array.from(select.options).forEach(item => {
      item.selected = item === option;
    });
    select.value = option.value;
    select.dispatchEvent(new Event('input', { bubbles: true }));
    select.dispatchEvent(new Event('change', { bubbles: true }));

    if (window.jQuery) {
      window.jQuery(select).trigger('change');
    }

    return true;
  }

  function applyOrderData() {
    const dateInput = qs('#bo-order-date', app);
    const txInput = qs('#bo-order-tx', app);
    const normalizedDate = normalizeDateTime(dateInput.value);

    if (!normalizedDate) {
      showStatus('Формат даты должен быть DD.MM.YYYY HH:MM:SS', 'error');
      return false;
    }

    dateInput.value = normalizedDate;
    saveFormValue('bo-order-date', normalizedDate);

    const match = normalizedDate.match(/^(\d{2})\.(\d{2})\.(\d{4})\s+(\d{2}):(\d{2}):(\d{2})$/);
    const [, d, m, y, h, min, s] = match;
    const formattedDate = `${y}-${m}-${d}`;

    setValue('[name="order_date"]', formattedDate);
    setValue('[name="order_date_hour"]', String(Number(h)));
    setValue('[name="order_date_minute"]', String(Number(min)));
    setValue('[name="order_date_second"]', String(Number(s)));

    if (txInput.value.trim()) {
      setValue('#_transaction_id', txInput.value.trim());
    }

    const cardPaymentSelected = selectCardPaymentMethod();

    const status = qs('#order_status');
    if (status) {
      status.value = 'wc-completed';
      status.dispatchEvent(new Event('change', { bubbles: true }));
    }

    const originalConfirm = window.confirm;
    window.confirm = () => true;
    qs('.billing-same-as-shipping')?.click();

    setTimeout(() => {
      window.confirm = originalConfirm;
    }, 500);

    if (cardPaymentSelected) {
      showStatus('Данные ордера применены. Выбран метод оплаты картой.', 'ok');
    } else {
      showStatus('Данные применены, но метод оплаты с "card" не найден.', 'warn');
    }
    return true;
  }

  function updateOrder() {
    const updateBtn = qs('button[name="save"][value="Update"]');
    if (!updateBtn) {
      showStatus('Кнопка Update не найдена', 'warn');
      return false;
    }

    updateBtn.click();
    showStatus('Нажата кнопка Update', 'ok');
    return true;
  }

  /**
   * Нажимает WooCommerce Create для создания нового ордера.
   * Используется отдельной кнопкой "Создать ордер" во вкладке ордера ЧБ.
   */
  function createOrder() {
    const createBtn = qs('button.save_order[name="save"][value="Create"], button.save_order[value="Create"]');

    if (!createBtn) {
      showStatus('Кнопка Create не найдена', 'warn');
      return false;
    }

    createBtn.click();
    showStatus('Нажата кнопка Create', 'ok');
    return true;
  }

  /**
   * Генерирует случайный 10-значный номер заказа.
   * Первая цифра 1-9, чтобы номер не начинался с нуля.
   */
  function generateTenDigitOrderNumber() {
    return String(Math.floor(1000000000 + Math.random() * 9000000000));
  }

  /**
   * Если в заголовке WooCommerce номер заказа короче 9 цифр,
   * заменяет его на случайный номер из 10 цифр.
   *
   * Пример заголовка:
   * <h2 class="woocommerce-order-data__heading">Order #27335 details</h2>
   */
  function fixShortOrderHeadingNumber() {
    const heading = qs('h2.woocommerce-order-data__heading');

    if (!heading) {
      showStatus('Заголовок номера ордера не найден', 'warn');
      return false;
    }

    const originalText = heading.textContent || '';
    const match = originalText.match(/#\s*(\d+)/);

    if (!match) {
      showStatus('Номер ордера в заголовке не найден', 'warn');
      return false;
    }

    const currentNumber = match[1];

    // Если номер уже 9 цифр или больше — ничего не меняем.
    if (currentNumber.length >= 9) {
      showStatus(`Номер ордера не изменён: ${currentNumber}`, 'info');
      return true;
    }

    const newNumber = generateTenDigitOrderNumber();

    heading.textContent = originalText.replace(/#\s*\d+/, `#${newNumber}`);

    showStatus(`Номер ордера заменён: ${currentNumber} → ${newNumber}`, 'ok');
    return true;
  }

  function buildPaymentTextFromPan() {
    const panInput = qs('#bo-order-tx', app);
    const pan = panInput ? panInput.value.trim() : '';

    if (!pan) {
      showStatus('Сначала укажите значение в поле PAN', 'error');
      if (panInput) panInput.focus();
      return null;
    }

    const normalizedWallet = pan.toLowerCase().replace(/[\s_-]+/g, '');

    if (normalizedWallet === 'applepay') return 'Payment via ApplePay';
    if (normalizedWallet === 'googlepay') return 'Payment via GooglePay';

    const digitsCount = (pan.match(/\d/g) || []).length;
    const isCardPan = /^[\d*\s-]+$/.test(pan) && digitsCount >= 6;

    if (isCardPan) {
      return `Payment via Payment by card (${pan})`;
    }

    showStatus('PAN должен содержать ApplePay, GooglePay или номер/маску карты', 'error');
    if (panInput) panInput.focus();
    return null;
  }

  function cleanAdminPageUrl(pageName) {
    const url = new URL(window.location.href);

    if (url.searchParams.get('page') !== pageName) return false;

    const cleanUrl = `${url.origin}${url.pathname}?page=${encodeURIComponent(pageName)}`;
    window.history.replaceState(window.history.state, document.title, cleanUrl);
    return true;
  }

  function fixChbOrderView() {
    const paymentText = buildPaymentTextFromPan();
    if (!paymentText) return false;

    // 0. Если номер ордера в заголовке короче 9 цифр — заменить на 10-значный
    fixShortOrderHeadingNumber();

    // 1. Удалить скидки
    qsa('.wc-order-item-discount').forEach(e => e.remove());

    // 2. Сформировать надпись оплаты на основании значения из поля PAN.
    qsa('.description').forEach(el => {
      const text = el.textContent.replace(/\s+/g, ' ').trim();

      // В таблице итогов удалить всю служебную строку независимо от формата даты:
      // 16.09.2026 via Payment by card
      // September 22, 2026 via Payment by card
      // May 18, 2026 via Bank card
      const paymentRow = el.closest('table.wc-order-totals');

if (paymentRow) {
  paymentRow.querySelectorAll('tr').forEach(row => {
    const description = row.querySelector('td:first-child span.description');
    const emptyCell = row.querySelector('td[colspan="2"]');

    if (description && emptyCell) {
      row.remove();
    }
  });
}

      if (/Payment\s+via/i.test(text)) {
        el.textContent = text.replace(/Payment\s+via[\s\S]*$/i, paymentText);
      }
    });

    // 3. Очистка мета ордера
    const meta = qs('.woocommerce-order-data__meta.order_number');
    if (meta) {
      let text = meta.textContent;
      text = text.replace(/\.\s*Paid on.*$/i, '');
      text = text.replace(/Customer IP.*$/i, '');
      text = text.replace('Payment with card', 'Payment by card');
      meta.textContent = text.trim();
    }

    // 4. Очистка email/ID клиента в select2
    const clearBtn = qs('.select2-selection__clear');
    if (clearBtn && clearBtn.nextSibling) {
      clearBtn.nextSibling.textContent = clearBtn.nextSibling.textContent.replace(/#\d+\s–\s/, '');
    }

    // 5. На разных сайтах строка оплаты может находиться не в .description.
    // Заменяем известные варианты во всех текстовых узлах страницы.
    const paymentTextPattern = /Payment\s+via\s+(?:[^()\r\n]*\([^()\r\n]*\)|Apple\s*Pay|Google\s*Pay)/gi;
    const textWalker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    const paymentTextNodes = [];

    while (textWalker.nextNode()) {
      if (paymentTextPattern.test(textWalker.currentNode.nodeValue || '')) {
        paymentTextNodes.push(textWalker.currentNode);
      }
      paymentTextPattern.lastIndex = 0;
    }

    paymentTextNodes.forEach(textNode => {
      textNode.nodeValue = textNode.nodeValue.replace(
        paymentTextPattern,
        paymentText
      );
      paymentTextPattern.lastIndex = 0;
    });

    cleanAdminPageUrl('wc-orders');
    showStatus(`ЧБ-очистка выполнена: ${paymentText}`, 'ok');
    return true;
  }


  /**
   * Преобразует цену из Excel в число независимо от разделителя.
   * Примеры: "39,00" -> 39; "39.00" -> 39; "3,25" -> 3.25.
   */
  function normalizeOrderItemPrice(value) {
    if (value === undefined || value === null) return null;

    const cleaned = String(value)
      .trim()
      .replace(/\s+/g, '')
      .replace(/[€$£₽]/g, '')
      .replace(',', '.');

    if (!/^\d+(\.\d{1,2})?$/.test(cleaned)) return null;

    const number = Number(cleaned);
    return Number.isFinite(number) && number >= 0 ? number : null;
  }

  /**
   * Определяет десятичный разделитель текущего сайта WooCommerce.
   * Сначала использует настройку WooCommerce, затем смотрит на существующие
   * значения и отображаемые цены конкретной строки заказа.
   */
  function detectOrderPriceDecimalSeparator(row) {
    const wooSettings = window.woocommerce_admin_meta_boxes;
    const configuredSeparator = wooSettings && (
      wooSettings.currency_format_decimal_sep ||
      wooSettings.decimal_separator ||
      wooSettings.price_decimal_separator
    );

    if (configuredSeparator === ',' || configuredSeparator === '.') {
      return configuredSeparator;
    }

    const candidates = [
      row.querySelector('input.line_total')?.value,
      row.querySelector('input.line_subtotal')?.value,
      row.querySelector('.line_cost .amount')?.textContent,
      row.querySelector('.item_cost .amount')?.textContent
    ].filter(Boolean);

    for (const value of candidates) {
      const text = String(value).replace(/\s+/g, '');
      if (/\d+,\d{1,2}(?:\D|$)/.test(text)) return ',';
      if (/\d+\.\d{1,2}(?:\D|$)/.test(text)) return '.';
    }

    // WooCommerce по умолчанию использует точку.
    return '.';
  }

  function formatOrderItemPrice(value, decimalSeparator) {
    return Number(value).toFixed(2).replace('.', decimalSeparator);
  }

  /**
   * Устанавливает значение в input и обновляет связанные data-атрибуты WooCommerce.
   */
  function setOrderItemInputValue(input, value) {
    if (!input) return false;

    input.focus();
    input.value = value;
    input.setAttribute('value', value);

    if (input.dataset.qty !== undefined) input.dataset.qty = value;
    if (input.dataset.subtotal !== undefined) input.dataset.subtotal = value;
    if (input.dataset.total !== undefined) input.dataset.total = value;

    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
    input.dispatchEvent(new Event('blur', { bubbles: true }));

    return true;
  }

  /**
   * Проверяет, похоже ли значение на цену/число из Excel.
   */
  function isNumericLike(value) {
    const cleaned = String(value || '')
      .trim()
      .replace(/\s+/g, '')
      .replace(/[€$]/g, '')
      .replace(',', '.');

    return /^\d+(\.\d+)?$/.test(cleaned);
  }

  /**
   * Нормализует количество лекций/товаров из Excel.
   * Пример: "35,00" -> "35".
   */
  function normalizeOrderItemQty(value) {
    if (value === undefined || value === null) return null;

    const cleaned = String(value)
      .trim()
      .replace(/\s+/g, '')
      .replace(',', '.');

    if (!/^\d+(\.\d+)?$/.test(cleaned)) return null;

    const num = Number(cleaned);
    if (!Number.isFinite(num) || num < 0) return null;

    // WooCommerce quantity должен быть целым числом.
    return String(Math.round(num));
  }

  /**
   * Парсит данные товаров из textarea.
   * Поддерживает 3 формата:
   * 1) Excel: Полная цена<TAB>Кол-во лекции
   * 2) Ручной: кол-во | сумма
   * 3) Старый: две строки на товар: количество, затем сумма.
   */
  function parseOrderItemsData(rawText) {
    const lines = String(rawText || '')
      .split(/\r?\n/)
      .map(line => line.trim())
      .filter(Boolean);

    if (!lines.length) {
      return { error: 'Вставьте данные товаров.' };
    }

    const items = [];
    const hasInlineSeparator = lines.some(line => /[|;\t]/.test(line));

    if (hasInlineSeparator) {
      let mode = 'manual_qty_total';
      let startIndex = 0;

      const firstParts = lines[0]
        .split(/[|;\t]/)
        .map(part => part.trim())
        .filter(Boolean);

      const firstLineLower = lines[0].toLowerCase();

      // Excel-вставка с заголовком: Полная цена | Кол-во лекции.
      if (
        firstLineLower.includes('полная цена') ||
        firstLineLower.includes('кол-во') ||
        firstLineLower.includes('лекци') ||
        firstLineLower.includes('lessons') ||
        firstLineLower.includes('price')
      ) {
        mode = 'excel_price_qty';
        startIndex = 1;
      }

      // Вставка двух столбцов из Excel всегда разделяется табуляцией:
      // первая колонка — полная цена, вторая — количество.
      if (startIndex === 0 && lines[0].includes('\t')) {
        mode = 'excel_price_qty';
      }

      // Дополнительное распознавание Excel-формата без заголовка.
      if (startIndex === 0 && firstParts.length >= 2) {
        const first = firstParts[0];
        const second = firstParts[1];
        const firstNum = Number(String(first).replace(',', '.'));
        const secondNum = Number(String(second).replace(',', '.'));

        if (
          isNumericLike(first) &&
          isNumericLike(second) &&
          firstNum > secondNum &&
          String(first).includes(',')
        ) {
          mode = 'excel_price_qty';
        }
      }

      for (let i = startIndex; i < lines.length; i++) {
        const parts = lines[i]
          .split(/[|;\t]/)
          .map(part => part.trim())
          .filter(Boolean);

        if (parts.length < 2) {
          return { error: `Ошибка в строке ${i + 1}. Нужно минимум 2 значения.` };
        }

        let qty;
        let total;

        if (mode === 'excel_price_qty') {
          // Excel: Полная цена | Кол-во лекции
          total = normalizeOrderItemPrice(parts[0]);
          qty = normalizeOrderItemQty(parts[1]);
        } else {
          // Ручной формат: Кол-во | Сумма
          qty = normalizeOrderItemQty(parts[0]);
          total = normalizeOrderItemPrice(parts[1]);
        }

        if (!qty) {
          return { error: `Ошибка количества в строке ${i + 1}. Значение: ${mode === 'excel_price_qty' ? parts[1] : parts[0]}` };
        }

        if (!total) {
          return { error: `Ошибка суммы в строке ${i + 1}. Значение: ${mode === 'excel_price_qty' ? parts[0] : parts[1]}` };
        }

        items.push({ qty, total });
      }

      return { items };
    }

    // Старый формат: две строки на товар: количество, сумма.
    if (lines.length % 2 !== 0) {
      return { error: 'Неверный формат. Вставьте данные из Excel или используйте: кол-во | сумма.' };
    }

    for (let i = 0; i < lines.length; i += 2) {
      const qty = normalizeOrderItemQty(lines[i]);
      const total = normalizeOrderItemPrice(lines[i + 1]);

      if (!qty) {
        return { error: `Ошибка количества в строке ${i + 1}: ${lines[i]}` };
      }

      if (!total) {
        return { error: `Ошибка суммы в строке ${i + 2}: ${lines[i + 1]}` };
      }

      items.push({ qty, total });
    }

    return { items };
  }

  /**
   * Массово меняет товары в WooCommerce order items сверху вниз.
   * Меняет Quantity, Before discount и Total.
   */
  function applyOrderItemsFromText(rawText) {
    const parsed = parseOrderItemsData(rawText);

    if (parsed.error) {
      showStatus(parsed.error, 'error');
      return false;
    }

    const rows = qsa('#order_line_items tr.item');

    if (!rows.length) {
      showStatus('Товары в ордере не найдены.', 'error');
      return false;
    }

    const items = parsed.items;

    if (items.length > rows.length) {
      showStatus(`Вставлено ${items.length} строк, а товаров в ордере только ${rows.length}.`, 'error');
      return false;
    }

    let updated = 0;

    items.forEach((item, index) => {
      const row = rows[index];
      const orderItemId = row.dataset.order_item_id;

      const qtyInput = row.querySelector(`input[name="order_item_qty[${orderItemId}]"]`);
      const subtotalInput = row.querySelector(`input[name="line_subtotal[${orderItemId}]"]`);
      const totalInput = row.querySelector(`input[name="line_total[${orderItemId}]"]`);
      const decimalSeparator = detectOrderPriceDecimalSeparator(row);
      const formattedTotal = formatOrderItemPrice(item.total, decimalSeparator);

      const okQty = setOrderItemInputValue(qtyInput, item.qty);
      const okSubtotal = setOrderItemInputValue(subtotalInput, formattedTotal);
      const okTotal = setOrderItemInputValue(totalInput, formattedTotal);

      if (okQty || okSubtotal || okTotal) updated++;
    });

    showStatus(`Товары обновлены: ${updated} из ${items.length}. Запускаю Recalculate...`, 'ok');
    return true;
  }

  /**
   * Нажимает кнопку WooCommerce Recalculate после изменения товаров.
   * Сделано с небольшой задержкой, чтобы WooCommerce успел получить input/change события.
   */
  function clickOrderRecalculate(afterDone) {
    const recalculateBtn = qs('button.calculate-action');

    if (!recalculateBtn) {
      showStatus('Кнопка Recalculate не найдена. Проверьте товары и нажмите Update/Create вручную.', 'warn');
      if (typeof afterDone === 'function') afterDone(false);
      return false;
    }

    showStatus('Запущен Recalculate...', 'info');

    setTimeout(() => {
      recalculateBtn.click();

      let checks = 0;
      const maxChecks = 40;

      const timer = setInterval(() => {
        checks++;

        const loading =
          qs('.blockUI') ||
          qs('.woocommerce-layout__loading') ||
          qs('.spinner.is-active') ||
          recalculateBtn.disabled;

        if (!loading || checks >= maxChecks) {
          clearInterval(timer);
          showStatus('Recalculate выполнен. Теперь можно нажать Update или Создать ордер.', 'ok');
          if (typeof afterDone === 'function') afterDone(true);
        }
      }, 300);
    }, 300);

    return true;
  }

  function initOrderTab() {
    qs('#bo-order-apply', app).addEventListener('click', (e) => {
      if (applyOrderData()) flashButton(e.currentTarget, '✅');
    });

    qs('#bo-order-update', app).addEventListener('click', (e) => {
      if (updateOrder()) flashButton(e.currentTarget, '✅');
    });

    qs('#bo-order-chb-fix', app).addEventListener('click', (e) => {
      if (fixChbOrderView()) flashButton(e.currentTarget, '✅');
    });

    qs('#bo-order-items-apply', app).addEventListener('click', (e) => {
      const btn = e.currentTarget;
      const rawText = qs('#bo-order-items-data', app).value;

      if (applyOrderItemsFromText(rawText)) {
        btn.textContent = 'Recalculate...';
        clickOrderRecalculate(() => {
          flashButton(btn, '✅ Готово', 2000);
        });
      }
    });

    qs('#bo-order-create', app).addEventListener('click', (e) => {
      if (createOrder()) flashButton(e.currentTarget, '✅ Create');
    });
  }

  /************************************************************
   * 10. ВКЛАДКА 3 — РЕДАКТИРОВАНИЕ ЛОГ
   ************************************************************/
  function findLogTableBody() {
    const logTable = qsa('table.wp-list-table').find(table =>
      qs('.column-crtd, .column-scip, .column-event_type, .column-mesg', table)
    );

    return logTable ? qs('tbody', logTable) : qs('table tbody');
  }

  function createLogTemplateRow() {
    const tableBody = findLogTableBody();

    if (!tableBody) {
      showStatus('Таблица ЛОГ не найдена', 'warn');
      return false;
    }

    const userNameInput = qs('#bo-log-template-user-name', app);
    const userName = userNameInput ? userNameInput.value.trim() : '';

    if (!userName) {
      showStatus('Введите имя User для шаблонной записи', 'error');
      if (userNameInput) userNameInput.focus();
      return false;
    }

    const existingRows = qsa('tr', tableBody).length;
    if (existingRows > 0 && !window.confirm(
      `Создать шаблонную запись? Текущие строки таблицы ЛОГ (${existingRows}) будут удалены и заменены одной записью.`
    )) {
      showStatus('Создание шаблонной записи отменено', 'info');
      return false;
    }

    const siteOrigin = window.location.origin;

    // Кнопка всегда пересоздаёт таблицу: удаляет старые строки
    // и оставляет одну новую шаблонную запись.
    tableBody.innerHTML = `
      <tr>
        <th scope="row" class="check-column">
          <label class="screen-reader-text" for="wp_wsal_occurrences_1809">Select id</label>
          <input type="checkbox" name="wp_wsal_occurrences[]" id="wp_wsal_occurrences_1809" value="1809">
        </th>
        <td class="type column-type has-row-actions column-primary hidden" data-colname="ID">
          <span class="log-disable" style="cursor: pointer;">1000 </span>
          <button type="button" class="toggle-row"><span class="screen-reader-text">Show more details</span></button>
        </td>
        <td class="code column-code hidden" data-colname="Severity">
          <a class="tooltip" href="#" data-darktooltip="Low" style="cursor: pointer;">
            <span style="display:none; visibility:hidden">Low</span>
            <span class="log-type log-type-250 log-type-wsal_low"></span>
          </a>
        </td>
        <td class="crtd column-crtd" data-colname="Date">September 7, 2026<br>10:27:07.000&nbsp;am</td>
        <td class="user column-user" data-colname="User">
          <div style="float:left; margin:5px;">
            <img alt="" src="https://secure.gravatar.com/avatar/611048e6d727d4aec614d4ce777950de87159c7b29e934f035c0e3af88242e0e?s=32&amp;d=mm&amp;r=g" srcset="https://secure.gravatar.com/avatar/611048e6d727d4aec614d4ce777950de87159c7b29e934f035c0e3af88242e0e?s=64&amp;d=mm&amp;r=g 2x" class="avatar avatar-32 photo" height="32" width="32" loading="lazy" decoding="async">
          </div>
          <span style="width:60%;float:left;">
            <a class="tooltip" data-darktooltip="&lt;strong&gt;Username: &lt;/strong&gt;id0914527709&lt;/br&gt;&lt;strong&gt;Email: &lt;/strong&gt;elghaziyassine87@gmail.com&lt;/br&gt;&lt;strong&gt;Nickname: &lt;/strong&gt;id0914527709&lt;/br&gt;&lt;/br&gt;" data-user="id0914527709" href="${siteOrigin}/wp-admin/user-edit.php?user_id=26" target="_blank" style="cursor: pointer;">Wassim Elghazi</a><br>Subscriber
          </span>
        </td>
        <td class="scip column-scip" data-colname="IP">
          <a target="_blank" href="https://whatismyipaddress.com/ip/2a03:f680:fe04:5e2d:18ca:a03:c9cf:a1f4?utm_source=plugin&amp;utm_medium=referral&amp;utm_campaign=wsal">2a03:f680:fe04:5e2d:18ca:a03:c9cf:a1f4</a>
        </td>
        <td class="object column-object hidden" data-colname="Object">User</td>
        <td class="event_type column-event_type" data-colname="Event Type">Login</td>
        <td class="mesg column-mesg hidden" data-colname="Message"><div id="Event1809">User logged in.</div></td>
        <td class="data column-data" data-colname="">
          <a class="more-info button button-secondary data-event-inspector-link" data-darktooltip="View all details of this change" data-inspector-active-text="Close inspector." title="Event data inspector" href="${siteOrigin}/wp-admin/admin-ajax.php?action=AjaxInspector&amp;occurrence=1809" style="cursor: pointer;">More details...</a>
        </td>
      </tr>`;

    const templateUserLink = qs('td.user.column-user a.tooltip', tableBody);
    if (templateUserLink) templateUserLink.textContent = userName;

    showStatus(`Шаблонная запись ЛОГ создана для ${userName}`, 'ok');
    return true;
  }

  function timeToSeconds(t) {
    const parts = String(t).split(':').map(Number);
    const h = parts[0] || 0;
    const m = parts[1] || 0;
    const sec = parts[2] || 0;
    return h * 3600 + m * 60 + sec;
  }

  function secondsToTime(s) {
    return [
      Math.floor(s / 3600),
      Math.floor((s % 3600) / 60),
      s % 60
    ].map(v => String(v).padStart(2, '0')).join(':');
  }

  /**
   * Нормализует время в 24-часовой формат HH:MM:SS.
   * Принимает:
   * - 2130       -> 21:30:00
   * - 213058     -> 21:30:58
   * - 21:30      -> 21:30:00
   * - 21:30:58   -> 21:30:58
   * - 02.11.2025 22:03:58 -> 22:03:58
   * - строки с лишними пробелами.
   */
  function normalizeTime24(rawValue) {
    if (!rawValue) return null;

    const value = String(rawValue)
      .trim()
      .replace(/\s+/g, ' ')
      .replace(/[,，]+/g, ' ')
      .trim();

    // Если есть дата + время, берём последнее найденное время.
    const matches = value.match(/(\d{1,2})\s*:\s*(\d{1,2})(?:\s*:\s*(\d{1,2}))?/g);

    let h;
    let m;
    let sec;

    if (matches && matches.length) {
      const time = matches[matches.length - 1].replace(/\s+/g, '');
      const parts = time.split(':').map(Number);
      h = parts[0];
      m = parts[1];
      sec = parts.length > 2 ? parts[2] : 0;
    } else {
      // Короткий ввод без двоеточий: 2130 -> 21:30:00, 213058 -> 21:30:58.
      const digits = value.replace(/\D/g, '');

      if (digits.length === 3) {
        h = Number(digits.slice(0, 1));
        m = Number(digits.slice(1, 3));
        sec = 0;
      } else if (digits.length === 4) {
        h = Number(digits.slice(0, 2));
        m = Number(digits.slice(2, 4));
        sec = 0;
      } else if (digits.length === 5) {
        h = Number(digits.slice(0, 1));
        m = Number(digits.slice(1, 3));
        sec = Number(digits.slice(3, 5));
      } else if (digits.length === 6) {
        h = Number(digits.slice(0, 2));
        m = Number(digits.slice(2, 4));
        sec = Number(digits.slice(4, 6));
      } else {
        return null;
      }
    }

    if (
      Number.isNaN(h) || Number.isNaN(m) || Number.isNaN(sec) ||
      h < 0 || h > 23 ||
      m < 0 || m > 59 ||
      sec < 0 || sec > 59
    ) {
      return null;
    }

    return [h, m, sec].map(v => String(v).padStart(2, '0')).join(':');
  }

  function normalizeLogTimeInput(inputId) {
    const input = qs(`#${inputId}`, app);
    if (!input) return null;

    const normalized = normalizeTime24(input.value);
    if (!normalized) return null;

    input.value = normalized;
    saveFormValue(inputId, normalized);
    return normalized;
  }

  function updateDateCell(val) {
    qsa('td.crtd.column-crtd[data-colname="Date"]').forEach(td => {
      const d = new Date(val);
      if (isNaN(d)) return;

      td.innerHTML =
        d.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' }) + '<br>' +
        d.toLocaleTimeString('en-GB', {
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
          hour12: false
        });
    });
  }

  function updateLogIP(ip) {
    qsa('td.scip.column-scip[data-colname="IP"]').forEach(td => {
      const a = qs('a', td);
      if (!a) return;

      a.textContent = ip;
      a.href = `https://whatismyipaddress.com/ip/${ip}?utm_source=plugin&utm_medium=referral&utm_campaign=wsal`;
    });
  }

  function getDatePartFromDateCell(td) {
    if (!td) return '';
    return (td.innerHTML || '').split('<br>')[0].trim();
  }

  function setLogRowTime(row, timeValue) {
    const dateCell = qs('td.crtd.column-crtd', row);
    if (!dateCell) return false;

    const datePart = getDatePartFromDateCell(dateCell) || new Date().toLocaleDateString('en-US', {
      year: 'numeric',
      month: 'long',
      day: 'numeric'
    });

    dateCell.innerHTML = `${datePart}<br>${timeValue}`;
    return true;
  }

  function setLogRowEvent(row, eventName) {
    const eventCell = qs('.event_type', row);
    if (eventCell) {
      eventCell.textContent = eventName;
      return true;
    }

    const fallback = qsa('td', row).find(td => /Viewed|Modified|Created/i.test(td.textContent || ''));
    if (fallback) {
      fallback.textContent = eventName;
      return true;
    }

    return false;
  }

  function getLogRowTimeSeconds(row) {
    const dateCell = qs('td.crtd.column-crtd', row);
    if (!dateCell) return -1;

    const html = dateCell.innerHTML || '';
    const timePart = html.split('<br>')[1] || dateCell.textContent || '';
    const normalized = normalizeTime24(timePart);
    if (!normalized) return -1;

    return timeToSeconds(normalized);
  }

  function sortLogRowsByTimeDesc(tableBody) {
    const rows = qsa('tr', tableBody);
    rows
      .sort((a, b) => getLogRowTimeSeconds(b) - getLogRowTimeSeconds(a))
      .forEach(row => tableBody.appendChild(row));
  }

  function addCreatedLogRowAtTime(createdTime) {
    if (!createdTime) return true;

    const tableBody = qs('table tbody');
    if (!tableBody) {
      showStatus('Таблица ЛОГ не найдена для Created', 'warn');
      return false;
    }

    const template = qs('tr', tableBody);
    if (!template) {
      showStatus('Нет строки-шаблона для Created', 'warn');
      return false;
    }

    const clone = template.cloneNode(true);
    setLogRowTime(clone, createdTime);
    setLogRowEvent(clone, 'Created');
    tableBody.appendChild(clone);
    sortLogRowsByTimeDesc(tableBody);

    return true;
  }

  function applyIncreasingTimes(minT, maxT, createdT = '') {
    const minTime = normalizeTime24(minT);
    const maxTime = normalizeTime24(maxT);
    const createdTime = createdT ? normalizeTime24(createdT) : '';

    if (!minTime || !maxTime) {
      showStatus('Введите время ОТ и ДО в формате HH:MM или HH:MM:SS', 'error');
      return false;
    }

    const min = timeToSeconds(minTime);
    const max = timeToSeconds(maxTime);

    if (max <= min) {
      showStatus('Время ДО должно быть больше времени ОТ', 'error');
      return false;
    }

    if (createdT && !createdTime) {
      showStatus('Created-время должно быть в формате DD.MM.YYYY HH:MM:SS или HH:MM:SS', 'error');
      return false;
    }

    if (createdTime) {
      const createdSeconds = timeToSeconds(createdTime);
      if (createdSeconds < min || createdSeconds > max) {
        showStatus('Created-время должно попадать в интервал ОТ–ДО', 'error');
        return false;
      }
    }

    const rows = qsa('td.crtd.column-crtd').reverse();
    if (!rows.length) {
      showStatus('Строки даты в таблице ЛОГ не найдены', 'warn');
      return false;
    }

    const step = Math.floor((max - min) / Math.max(rows.length - 1, 1));
    let last = min;

    rows.forEach((td, i) => {
      const [date] = td.innerHTML.split('<br>');
      let candidate = min + step * i + Math.floor(Math.random() * 31);

      if (candidate <= last) candidate = last + 1;
      if (candidate > max) candidate = max;

      last = candidate;
      td.innerHTML = `${date}<br>${secondsToTime(candidate)}`;
    });

    if (createdTime) {
      addCreatedLogRowAtTime(createdTime);
    }

    showStatus(createdTime ? 'Диапазон применён, Created добавлен' : 'Диапазон времени применён', 'ok');
    return true;
  }

  function getRandomEventType() {
    const r = Math.random() * 100;

    // Created больше не участвует в общей автогенерации.
    // Created создаётся только отдельной строкой через поле "Created — время из полной даты".
    return r < 70 ? 'Viewed' : 'Modified';
  }

  function changeLogIP() {
    const ip = qs('#bo-log-ip', app).value.trim();

    if (!/^(\d{1,3}\.){3}\d{1,3}$/.test(ip)) {
      showStatus('Введите корректный IPv4', 'error');
      return false;
    }

    updateLogIP(ip);
    showStatus('IP изменён', 'ok');
    return true;
  }

  function changeLogDate() {
    const dateInput = qs('#bo-log-date', app);
    const normalizedDate = normalizeDateTime(dateInput.value);

    if (!normalizedDate) {
      showStatus('Введите дату в формате DD.MM.YYYY HH:MM:SS', 'error');
      return false;
    }

    dateInput.value = normalizedDate;
    saveFormValue('bo-log-date', normalizedDate);

    const match = normalizedDate.match(/^(\d{2})\.(\d{2})\.(\d{4})\s+(\d{2}):(\d{2}):(\d{2})$/);
    const [, dd, mm, yyyy, hh, min, ss] = match;
    updateDateCell(`${yyyy}-${mm}-${dd}T${hh}:${min}:${ss}`);
    showStatus('Дата в ЛОГ изменена', 'ok');
    return true;
  }

  function duplicateLogRows() {
    const count = parseInt(qs('#bo-log-duplicate-count', app).value, 10);

    if (isNaN(count) || count <= 0) {
      showStatus('Введите корректное количество строк', 'error');
      return false;
    }

    const tableBody = qs('table tbody');
    if (!tableBody) {
      showStatus('Таблица ЛОГ не найдена', 'warn');
      return false;
    }

    const rows = qsa('tr', tableBody);
    if (!rows.length) {
      showStatus('В таблице нет строк для копирования', 'warn');
      return false;
    }

    if (rows.length > 1 && !window.confirm(
      `Очистить таблицу и создать ${count} копий первой строки? Остальные текущие строки (${rows.length}) будут удалены.`
    )) {
      showStatus('Дублирование отменено', 'info');
      return false;
    }

    const template = rows[0];
    tableBody.innerHTML = '';

    for (let i = 0; i < count; i++) {
      const clone = template.cloneNode(true);
      const eventCell = qs('.event_type', clone);
      if (eventCell) eventCell.textContent = getRandomEventType();
      tableBody.appendChild(clone);
    }

    showStatus(`Создано строк: ${count}`, 'ok');
    return true;
  }

  function initLogTab() {
    qs('#bo-log-create-template', app).addEventListener('click', (e) => {
      if (createLogTemplateRow()) flashButton(e.currentTarget, '✅ Создано');
    });

    qs('#bo-log-change-ip', app).addEventListener('click', (e) => {
      if (changeLogIP()) flashButton(e.currentTarget, '✅ Готово');
    });

    qs('#bo-log-change-date', app).addEventListener('click', (e) => {
      if (changeLogDate()) flashButton(e.currentTarget, '✅ Готово');
    });

    qs('#bo-log-duplicate', app).addEventListener('click', (e) => {
      if (duplicateLogRows()) flashButton(e.currentTarget, '✅ Готово');
    });

    qs('#bo-log-time-range', app).addEventListener('click', (e) => {
      const from = normalizeLogTimeInput('bo-log-time-from');
      const to = normalizeLogTimeInput('bo-log-time-to');
      const createdInput = qs('#bo-log-created-datetime', app);
      const created = createdInput && createdInput.value.trim()
        ? normalizeLogTimeInput('bo-log-created-datetime')
        : '';

      if (!from || !to) {
        showStatus('Введите время ОТ и ДО в формате HH:MM:SS', 'error');
        return;
      }

      if (createdInput && createdInput.value.trim() && !created) {
        showStatus('Created-время указано неверно', 'error');
        return;
      }

      if (applyIncreasingTimes(from, to, created)) {
        cleanAdminPageUrl('wsal-auditlog');
        flashButton(e.currentTarget, '✅ Готово');
      }
    });
  }

  /************************************************************
   * 11. ЗАПУСК
   ************************************************************/
  function init() {
    restoreFormValues();

    [
      'bo-user-data',
      'bo-order-date',
      'bo-order-tx',
      'bo-order-items-data',
      'bo-log-ip',
      'bo-log-template-user-name',
      'bo-log-date',
      'bo-log-duplicate-count',
      'bo-log-time-from',
      'bo-log-time-to',
      'bo-log-created-datetime'
    ].forEach(bindPersistentField);

    initUserTab();
    initOrderTab();
    initLogTab();

    // Страница админки может догрузиться позже — обновляем индикаторы.
    refreshAllPageHints();
    setTimeout(refreshAllPageHints, 800);
    setTimeout(refreshAllPageHints, 2500);

    console.log('[WP Admin Tools] Панель запущена:', currentHost, isStandaloneTab ? '(отдельная вкладка)' : '');
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
