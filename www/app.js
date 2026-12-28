(function () {
  'use strict';

  const STORAGE_KEY = 'tixun_assistant_db_v1';
  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

  function esc(v) {
    return String(v == null ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  // 拼音检索（vendor/pinyin-match.js，MIT）：支持全拼、首字母缩写、多音字；保留原有字面包含匹配
  function matchSearchText(text, query) {
    const hay = String(text == null ? '' : text).toLowerCase();
    const q = String(query == null ? '' : query).trim().toLowerCase();
    if (!q) return true;
    const tokens = q.split(/\s+/).filter(Boolean);
    const pm = window.PinyinMatch;
    return tokens.every(tok => {
      if (hay.indexOf(tok) >= 0) return true;
      if (!pm || typeof pm.match !== 'function') return false;
      try { return !!pm.match(hay, tok); } catch (e) { return false; }
    });
  }
  function uid() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }
  function pad2(n) { return n < 10 ? '0' + n : '' + n; }
  function todayStr() {
    const d = new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
  }
  function stampStr() {
    const d = new Date();
    return d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) + '_' + pad2(d.getHours()) + pad2(d.getMinutes());
  }
  function normalizeDate(v) {
    if (!v) return '';
    if (v instanceof Date && !isNaN(v.getTime())) {
      return v.getFullYear() + '-' + pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
    }
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) {
        const dc = XLSX.SSF.parse_date_code(v);
        if (dc) return dc.y + '-' + pad2(dc.m) + '-' + pad2(dc.d);
      }
      return '';
    }
    const s = String(v).trim();
    const m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    if (m) return m[1] + '-' + pad2(Number(m[2])) + '-' + pad2(Number(m[3]));
    return '';
  }
  function fmtNum(v, digits) {
    if (v === null || v === undefined || v === '') return '—';
    const n = Number(v);
    if (!isFinite(n)) return '—';
    if (digits !== undefined) return n.toFixed(digits).replace(/\.?0+$/, '');
    return String(n);
  }

  // ---------- 数据层 ----------
  let db = { version: 1, students: [], scores: [], attendance: {} };
  function loadDB() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.students)) {
          db = {
            version: 1,
            students: parsed.students || [],
            scores: parsed.scores || [],
            attendance: parsed.attendance || {}
          };
        }
      }
    } catch (e) {
      console.error('读取数据失败', e);
    }
  }
  function saveDB() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
      return true;
    } catch (e) {
      toast('保存失败：手机存储空间可能不足');
      return false;
    }
  }

  function getStudent(id) { return db.students.find(s => s.id === id); }
  function groupsList() {
    const set = new Set();
    db.students.forEach(s => { if (s.group) set.add(s.group); });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'zh-CN'));
  }
  function groupOptionsHTML(selected, allLabel) {
    let html = '<option value="__ALL__"' + (selected === '__ALL__' ? ' selected' : '') + '>' + esc(allLabel || '全部班级/组别') + '</option>';
    const groups = groupsList();
    groups.forEach(g => {
      html += '<option value="' + esc(g) + '"' + (selected === g ? ' selected' : '') + '>' + esc(g) + '</option>';
    });
    if (db.students.some(s => !s.group)) {
      html += '<option value="__NONE__"' + (selected === '__NONE__' ? ' selected' : '') + '>未分组</option>';
    }
    return html;
  }
  function filterByGroup(list, g) {
    if (g === '__ALL__' || !g) return list;
    if (g === '__NONE__') return list.filter(s => !s.group);
    return list.filter(s => s.group === g);
  }
  function findScore(studentId, date) {
    return db.scores.find(r => r.studentId === studentId && r.date === date);
  }
  function upsertScore(studentId, date, vals, note) {
    const existing = findScore(studentId, date);
    const s100 = Scoring.toNum(vals.s100);
    const jump = Scoring.toNum(vals.jump);
    const shot = Scoring.toNum(vals.shot);
    const cleanNote = (note || '').trim();
    if (s100 === null && jump === null && shot === null && !cleanNote) {
      if (existing) db.scores = db.scores.filter(r => r.id !== existing.id);
      return null;
    }
    const sc = Scoring.calcAll(s100, jump, shot, (getStudent(studentId) || {}).gender);
    if (existing) {
      Object.assign(existing, { s100, jump, shot, note: cleanNote, updatedAt: Date.now() }, {
        s100Score: sc.s100, jumpScore: sc.jump, shotScore: sc.shot, total: sc.total
      });
      return existing;
    }
    const rec = {
      id: uid(), studentId, date, s100, jump, shot, note: cleanNote,
      s100Score: sc.s100, jumpScore: sc.jump, shotScore: sc.shot, total: sc.total,
      updatedAt: Date.now()
    };
    db.scores.push(rec);
    return rec;
  }

  function studentPB(sid) {
    const recs = db.scores.filter(r => r.studentId === sid);
    let best100 = null, bestJump = null, bestShot = null, bestTotal = null;
    recs.forEach(r => {
      if (r.s100 !== null && (best100 === null || r.s100 < best100)) best100 = r.s100;
      if (r.jump !== null && (bestJump === null || r.jump > bestJump)) bestJump = r.jump;
      if (r.shot !== null && (bestShot === null || r.shot > bestShot)) bestShot = r.shot;
      if (r.total !== null && (bestTotal === null || r.total > bestTotal)) bestTotal = r.total;
    });
    return { best100, bestJump, bestShot, bestTotal, count: recs.length };
  }

  function attStatus(date, sid) {
    const dayMap = db.attendance[date] || {};
    return dayMap[sid] ? dayMap[sid].status : '未点';
  }
  function attNote(date, sid) {
    const dayMap = db.attendance[date] || {};
    return dayMap[sid] ? (dayMap[sid].note || '') : '';
  }
  // 写入考勤状态；再次点击当前相同状态则取消标记，回到「未点」
  function setAttStatus(date, sid, status) {
    if (!db.attendance[date]) db.attendance[date] = {};
    if (status === '未点' || attStatus(date, sid) === status) {
      delete db.attendance[date][sid];
    } else {
      db.attendance[date][sid] = { status, note: (db.attendance[date][sid] || {}).note || '' };
    }
    saveDB();
    return attStatus(date, sid);
  }

  // ---------- 通用 UI ----------
  function toast(msg) {
    const root = $('#toastRoot');
    const el = document.createElement('div');
    el.className = 'toast';
    el.textContent = msg;
    root.innerHTML = '';
    root.appendChild(el);
    setTimeout(() => el.classList.add('leaving'), 2000);
    setTimeout(() => { if (el.parentNode) el.parentNode.removeChild(el); }, 2300);
  }

  function openModal(title, bodyHTML, options) {
    const root = $('#modalRoot');
    const top = topOverlay();
    const reuseHistory = !!(top && top.kind === 'modal' && root.querySelector('.modal-mask'));
    root.innerHTML =
      '<div class="modal-mask">' +
        '<div class="modal-box">' +
          '<div class="modal-title"><span>' + esc(title) + '</span><button class="modal-close" aria-label="关闭"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg></button></div>' +
          '<div class="modal-body">' + bodyHTML + '</div>' +
        '</div>' +
      '</div>';
    $('.modal-close', root).onclick = closeModal;
    if (!options || !options.lockMask) {
      $('.modal-mask', root).addEventListener('click', e => {
        if (e.target.classList.contains('modal-mask')) closeModal();
      });
    }
    enhanceSelects(root);
    enhanceDateInputs(root);
    if (!reuseHistory) registerOverlay('modal');
    return $('.modal-box', root);
  }
  function closeModal() {
    const wasTop = !!(topOverlay() && topOverlay().kind === 'modal');
    const rec = removeTopOverlayOf('modal');
    const root = $('#modalRoot');
    const ae = document.activeElement;
    if (ae && ae.blur && root && root.contains(ae)) { try { ae.blur(); } catch (e) {} }
    root.innerHTML = '';
    popOverlayHistory(rec, wasTop);
    setTimeout(() => { if (!isTextInput(document.activeElement)) document.body.classList.remove('kb-open'); }, 120);
  }

  // ---------- v4.1 自定义下拉选择（DawnUI 风格底部弹窗） ----------
  // 原生 <select> 保留在 DOM 中（显示/隐藏与取值逻辑不变），界面上用同风格按钮 + 底部抽屉替代。
  let selectSheetTrigger = null;

  function selectSheetTitle(select) {
    if (select.dataset.sheetTitle) return select.dataset.sheetTitle;
    let node = select.previousElementSibling;
    while (node && node.tagName !== 'LABEL') node = node.previousElementSibling;
    let text = node ? node.textContent : '';
    if (!text) {
      const map = {
        histSort: '排序方式',
        rosterGroup: '按班级/组别筛选',
        targetSelect: '我的目标院校 / 目标分',
        stuHomeTargetSel: '目标院校',
        impGroupChoice: '这批学生要放进哪个班级'
      };
      text = map[select.id] || select.getAttribute('aria-label') || '请选择';
    }
    return text.replace(/（[^）]*）/g, '').replace(/\s+/g, ' ').trim() || '请选择';
  }

  function updateSelectTrigger(select) {
    const trigger = select._tixunTrigger;
    if (!trigger) return;
    const idx = select.selectedIndex >= 0 ? select.selectedIndex : 0;
    const opt = select.options[idx];
    const text = opt ? opt.textContent : '';
    const labelSpan = trigger.querySelector('.select-label');
    if (labelSpan) labelSpan.textContent = text;
    trigger.disabled = !!select.disabled;
    trigger.setAttribute('aria-label', selectSheetTitle(select) + '：' + text);
  }

  function enhanceSelects(root) {
    const base = root || document;
    $$('select', base).forEach(select => {
      if (select.dataset.customSelect === '1') return;
      if (select.closest('#selectSheetRoot')) return;
      select.dataset.customSelect = '1';
      const trigger = document.createElement('button');
      trigger.type = 'button';
      trigger.className = 'select-trigger';
      trigger.setAttribute('aria-haspopup', 'dialog');
      trigger.setAttribute('aria-expanded', 'false');
      trigger.style.cssText = select.style.cssText;
      trigger.innerHTML = '<span class="select-label"></span><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>';
      select.classList.add('native-select-hidden');
      select.setAttribute('aria-hidden', 'true');
      select.setAttribute('tabindex', '-1');
      select._tixunTrigger = trigger;
      select.parentNode.insertBefore(trigger, select.nextSibling);
      updateSelectTrigger(select);
      select.addEventListener('change', () => updateSelectTrigger(select));
      trigger.addEventListener('click', () => {
        if (select.disabled) return;
        openSelectSheet(select);
      });
    });
  }

  function closeSelectSheet(immediate) {
    const root = $('#selectSheetRoot');
    if (!root) return;
    const wasTop = !!(topOverlay() && topOverlay().kind === 'sheet');
    const rec = removeTopOverlayOf('sheet');
    popOverlayHistory(rec, wasTop);
    if (selectSheetTrigger) { try { selectSheetTrigger.setAttribute('aria-expanded', 'false'); } catch (e) {} }
    selectSheetTrigger = null;
    const mask = root.querySelector('.sheet-mask');
    if (!mask) return;
    if (immediate) { root.innerHTML = ''; return; }
    if (mask.classList.contains('closing')) return;
    mask.classList.add('closing');
    setTimeout(() => { if (mask.parentNode === root) root.removeChild(mask); }, 190);
  }

  function openSelectSheet(select) {
    const root = $('#selectSheetRoot');
    if (!root || !select) return;
    const top = topOverlay();
    const reuseHistory = !!(top && top.kind === 'sheet' && root.querySelector('.sheet-mask'));
    root.innerHTML = '';
    selectSheetTrigger = select._tixunTrigger || null;
    if (selectSheetTrigger) selectSheetTrigger.setAttribute('aria-expanded', 'true');
    const title = selectSheetTitle(select);
    const opts = Array.from(select.options);
    const selectedIndex = select.selectedIndex;
    const needSearch = opts.length > 8;
    const rows = [];
    let lastGroup = null;
    opts.forEach((opt, idx) => {
      const group = opt.parentElement && opt.parentElement.tagName === 'OPTGROUP' ? opt.parentElement.label : null;
      if (group && group !== lastGroup) {
        rows.push('<div class="sheet-group">' + esc(group) + '</div>');
        lastGroup = group;
      }
      rows.push(
        '<button type="button" class="sheet-option' + (idx === selectedIndex ? ' on' : '') + '" role="option" aria-selected="' + (idx === selectedIndex) + '" data-opt-index="' + idx + '">' +
          '<span>' + esc(opt.textContent) + '</span>' +
          '<span class="sheet-check"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12.5l4.5 4.5L19 7"/></svg></span>' +
        '</button>'
      );
    });
    root.innerHTML =
      '<div class="sheet-mask">' +
        '<div class="sheet-box" role="dialog" aria-modal="true" aria-label="' + esc(title) + '">' +
          '<div class="sheet-handle"></div>' +
          '<div class="sheet-head">' +
            '<div class="sheet-title">' + esc(title) + '</div>' +
            '<button type="button" class="sheet-close" aria-label="关闭"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg></button>' +
          '</div>' +
          (needSearch ? '<div class="sheet-search"><input type="text" class="sheet-search-input" placeholder="搜索选项（支持拼音）" autocomplete="off"></div>' : '') +
          '<div class="sheet-list" role="listbox">' + rows.join('') + '</div>' +
        '</div>' +
      '</div>';
    const mask = $('.sheet-mask', root);
    const list = $('.sheet-list', root);
    const choose = idx => {
      const opt = select.options[idx];
      if (!opt) return;
      select.selectedIndex = idx;
      updateSelectTrigger(select);
      closeSelectSheet();
      // 走与原生 select 完全一致的 change 流程，原有筛选/保存逻辑全部复用
      select.dispatchEvent(new Event('change', { bubbles: true }));
    };
    $('.sheet-close', root).onclick = () => closeSelectSheet();
    mask.addEventListener('click', e => { if (e.target === mask) closeSelectSheet(); });
    $$('.sheet-option', root).forEach(btn => { btn.onclick = () => choose(Number(btn.dataset.optIndex)); });
    const search = $('.sheet-search-input', root);
    if (search) {
      search.oninput = () => {
        const q = search.value;
        $$('.sheet-option', root).forEach(btn => {
          const opt = select.options[Number(btn.dataset.optIndex)];
          btn.style.display = matchSearchText(opt ? opt.textContent : '', q) ? '' : 'none';
        });
        $$('.sheet-group', root).forEach(g => { g.style.display = q ? 'none' : ''; });
        let any = false;
        $$('.sheet-option', root).forEach(btn => { if (btn.style.display !== 'none') any = true; });
        let empty = $('.sheet-empty', root);
        if (!any) {
          if (!empty) {
            empty = document.createElement('div');
            empty.className = 'sheet-empty';
            empty.textContent = '没有匹配的选项';
            list.appendChild(empty);
          }
        } else if (empty) {
          empty.remove();
        }
      };
    }
    const on = $('.sheet-option.on', root);
    if (on && on.scrollIntoView) {
      setTimeout(() => { try { on.scrollIntoView({ block: 'center' }); } catch (e) { try { on.scrollIntoView(); } catch (e2) {} } }, 60);
    }
    if (!reuseHistory) registerOverlay('sheet');
  }

  function confirmBox(title, message, confirmText, danger) {
    return new Promise(resolve => {
      const box = openModal(title, '<p style="margin:0;font-size:14px;color:#333333;line-height:1.6">' + esc(message) + '</p>' +
        '<div class="modal-actions"><button class="btn btn-light" id="cfCancel">取消</button>' +
        '<button class="btn ' + (danger ? 'btn-danger-solid' : 'btn-primary') + '" id="cfOk">' + esc(confirmText || '确定') + '</button></div>', { lockMask: true });
      $('#cfCancel', box).onclick = () => { closeModal(); resolve(false); };
      $('#cfOk', box).onclick = () => { closeModal(); resolve(true); };
    });
  }

  function emptyState(title, sub) {
    return '<div class="empty-state"><div class="big">' + esc(title) + '</div><div class="small">' + esc(sub || '') + '</div></div>';
  }

  function genderTag(g) {
    if (g === '男') return '<span class="tag tag-male">男</span>';
    if (g === '女') return '<span class="tag tag-female">女</span>';
    return '<span class="tag tag-warn">未设性别</span>';
  }

  // ---------- 全局状态 ----------
  const ROLE_KEY = 'tixun_role_v1';
  const PROFILE_KEY = 'tixun_student_profile_v1';
  const SELF_SPORTS_KEY = 'tixun_self_sports_v1';
  const SELF_CULT_KEY = 'tixun_self_culture_v1';
  function lsGetJSON(k, def) { try { const v = JSON.parse(localStorage.getItem(k)); return v == null ? def : v; } catch (e) { return def; } }
  function lsSetJSON(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  const ATT_GROUP_KEY = 'tixun_att_group_v1';
  function loadAttGroup() { try { const v = localStorage.getItem(ATT_GROUP_KEY); return v ? v : '__ALL__'; } catch (e) { return '__ALL__'; } }
  function saveAttGroup() { try { localStorage.setItem(ATT_GROUP_KEY, ui.attGroup || '__ALL__'); } catch (e) {} }
  function sanitizeAttGroup(g) {
    const v = g || '__ALL__';
    if (v === '__ALL__') return '__ALL__';
    if (v === '__NONE__') return db.students.some(st => !st.group) ? '__NONE__' : '__ALL__';
    return groupsList().indexOf(v) >= 0 ? v : '__ALL__';
  }
  function loadRole() { try { return localStorage.getItem(ROLE_KEY) === 'student' ? 'student' : 'coach'; } catch (e) { return 'coach'; } }
  function loadProfile() { return Object.assign({ name: '', gender: '男', school: '', className: '', track: '物理类' }, lsGetJSON(PROFILE_KEY, {})); }
  function loadSelfSports() { const a = lsGetJSON(SELF_SPORTS_KEY, []); return Array.isArray(a) ? a : []; }
  function loadSelfCult() { const a = lsGetJSON(SELF_CULT_KEY, []); return Array.isArray(a) ? a : []; }

  const ui = {
    tab: 'scores',
    role: loadRole(),
    meSub: 'main',
    settingsTab: 'roster',
    selfCalMonth: todayStr().slice(0, 7),
    selfSpFormDate: todayStr(),
    scoreMode: 'entry',
    entryDate: todayStr(),
    entryGroup: '__ALL__',
    entrySearch: '',
    entryDraft: {},
    entryDraftDate: '',
    autoSaveTimer: null,
    lastSavedText: '',
    entryDirty: false,
    kbTimers: [],
    histDate: '',
    histGroup: '__ALL__',
    histSort: 'totalDesc',
    histSearch: '',
    attDate: todayStr(),
    attGroup: loadAttGroup(),
    attFilter: '全部',
    attSearch: '',
    rosterGroup: '__ALL__',
    rosterSearch: '',
    showStdTable: false,
    calc: loadCalcState()
  };

  // ---------- 河南体育综合分计算器与目标计划数据层 ----------
  const CALC_STATE_KEY = 'tixun_calc_state_v2';
  const CUSTOM_SCHOOL_KEY = 'tixun_custom_schools_v1';
  const HENAN_CUTOFF = {
    '2026': { '本科': { histC: 368, physC: 356, pro: 108 }, '专科': { histC: 179, physC: 179, pro: 92 } },
    '2025': { '本科': { histC: 370, physC: 368, pro: 106 }, '专科': { histC: 185, physC: 185, pro: 94 } }
  };
  // 河南省教育考试院公布的 5 种本科综合成绩计算办法（专科统一 5:5）
  const ALGO_META = {
    '3:7': { name: '文化3:专业7', short: '3:7', formula: '文化×0.3 + 专业×3.5', wC: 0.3, wP: 3.5, cls: 'm-37', tip: '官方本科办法②：专业 1 分 ≈ 文化 11.7 分，专业占比高，适合专业强的学生' },
    '5:5': { name: '文化5:专业5', short: '5:5', formula: '文化×0.5 + 专业×2.5', wC: 0.5, wP: 2.5, cls: 'm-55', tip: '官方本科办法③（院校未选默认办法，专科批全省统一用它）：专业 1 分 ≈ 文化 5 分' },
    '7:3': { name: '文化7:专业3', short: '7:3', formula: '文化×0.7 + 专业×1.5', wC: 0.7, wP: 1.5, cls: 'm-73', tip: '官方本科办法④：文化 1 分 = 0.7 综合分，文化性价比高，适合文化好的学生' },
    'pro5': { name: '文过专排', short: '专排', formula: '专业×5（文化只需过线）', wC: 0, wP: 5, cls: 'm-pro', tip: '官方本科办法⑤：文化、专业均过本科线后，只按专业分排序投档（专业×5 折算为 750 分制）' },
    'culture1': { name: '专过文排', short: '文排', formula: '文化×1（专业只需过线）', wC: 1, wP: 0, cls: 'm-cul', tip: '官方本科办法①：文化、专业均过本科线后，只按高考文化成绩排序投档' }
  };
  // 2025 年河南体育本科官方投档数据：主要摘自《2024—2025年河南省普通高校招生体育类专业录取情况统计表》（含文化/专业比例列）及高校官方公布
  // tags: sports=体育专业院校；其余 985/211/双一流/公费师范/中外合作 作为角标
  // 院校库：由 www/school-data.js 注入（河南省内本专科官方 2025 首次投档全量 + 外省体育/师范院校）
  const SCHOOL_REF_DATA = (window.SCHOOL_REF_V3 || []).map(r => Object.assign({}, r));

  function loadCustomSchools() {
    try {
      const raw = localStorage.getItem(CUSTOM_SCHOOL_KEY);
      if (raw) {
        const arr = JSON.parse(raw);
        if (Array.isArray(arr)) return arr.filter(x => x && x.school && ALGO_META[x.method]).map(x => Object.assign({}, x, { custom: true, batch: x.batch || '本科', tags: Array.isArray(x.tags) && x.tags.length ? x.tags : ['自定义'] }));
      }
    } catch (e) {}
    return [];
  }
  function saveCustomSchools(list) {
    try { localStorage.setItem(CUSTOM_SCHOOL_KEY, JSON.stringify(list)); } catch (e) {}
  }
  function allSchoolRefs() {
    return SCHOOL_REF_DATA.concat(loadCustomSchools());
  }
  // v4.2 全国普通高等学校名录：仅学校/省份/城市/层次/标签，不含投档线（不编造分数）
  const NATIONWIDE_DIRECTORY = (window.NATIONWIDE_UNIVERSITY_INDEX || []).map(d => Object.assign({
    major: '', track: '通用', method: null, min: null, year: null, plan: null, custom: false, directory: true
  }, d));
  function normSchoolNameForMerge(s) {
    return String(s || '').replace(/[\s()（）·]/g, '');
  }
  function allLibraryEntries() {
    const base = allSchoolRefs();
    // 已有投档线数据（或用户自己补充的分数线）的学校，不再重复显示纯名录条目
    const covered = new Set(base.filter(r => r.method && r.min != null).map(r => normSchoolNameForMerge(r.school)));
    return base.concat(NATIONWIDE_DIRECTORY.filter(d => !covered.has(normSchoolNameForMerge(d.school))));
  }
  function nationwideSchoolMeta() {
    return window.NATIONWIDE_UNIVERSITY_META || {};
  }
  function findSchoolRefById(id) {
    return allSchoolRefs().find(r => r.id === id) || null;
  }

  function loadCalcState() {
    const def = {
      subTab: 'quick',
      algo: '3:7', inputMode: 'items', gender: '男',
      s100: '', jump: '', shot: '', proScore: '', culture: '',
      sid: '', roundPro: true, lineYear: '2026', lineGroup: '物理类', batch: '本科',
      // 全国院校库筛选
      libSearch: '', libAlgo: 'all', libProv: 'all', libTrack: 'self', libTag: 'all', libBatch: 'all', libLimit: 40,
      // 目标院校与计划
      targetKey: '', targetSchool: '', targetBuffer: 5, targetManualScore: '560', targetManualAlgo: '5:5', targetManualName: '我的目标分数', targetManualBatch: '本科',
      targetCult: '', targetS100: '', targetJump: '', targetShot: '', targetGender: '男',
      targetTrack: '物理类', targetLineYear: '2026', targetStrategy: 'balanced', targetWeeks: '8',
      targetBaseComp: '', targetBaseSavedAt: ''
    };
    try {
      const raw = localStorage.getItem(CALC_STATE_KEY);
      if (raw) return Object.assign(def, JSON.parse(raw));
      // 兼容迁移 v2.2 已输入的算分数字
      const oldRaw = localStorage.getItem('tixun_calc_state_v1');
      if (oldRaw) {
        const o = JSON.parse(oldRaw) || {};
        ['algo', 'inputMode', 'gender', 's100', 'jump', 'shot', 'proScore', 'culture', 'sid', 'roundPro', 'lineYear', 'lineGroup', 'batch'].forEach(k => {
          if (o[k] !== undefined) def[k] = o[k];
        });
      }
    } catch (e) {}
    return def;
  }
  function saveCalcState() {
    try { localStorage.setItem(CALC_STATE_KEY, JSON.stringify(ui.calc)); } catch (e) {}
  }
  function calcComposite(culture, pro, algo) {
    const c = Number(culture), p = Number(pro);
    if (!isFinite(c) || !isFinite(p)) return null;
    let v;
    if (algo === '3:7') v = c * 0.3 + p * 3.5;
    else if (algo === '7:3') v = c * 0.7 + p * 1.5;
    else if (algo === 'pro5') v = p * 5;
    else if (algo === 'culture1') v = c;
    else v = c * 0.5 + p * 2.5;
    return Math.round(v * 10) / 10;
  }
  function cutoffFor(year, track, batch) {
    const y = HENAN_CUTOFF[year] || HENAN_CUTOFF['2026'];
    const b = y[batch || '本科'] || y['本科'];
    return { cutC: track === '历史类' ? b.histC : b.physC, cutP: b.pro };
  }
  function methodBadge(method) {
    const m = ALGO_META[method] || ALGO_META['5:5'];
    return '<span class="tag ' + m.cls + '">' + esc(m.name) + '</span>';
  }

  // v4.0：统一为黑白线性运动图标，并为每个图标内置可播放的动效部件
  const NAV_ICONS_V3 = {
    scores: '<svg class="ic-bars" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path class="bar" d="M6 19v-5"/><path class="bar" d="M12 19V5"/><path class="bar" d="M18 19V9"/><path d="M4 21h16" opacity=".85"/></svg>',
    attendance: '<svg class="ic-check" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="8.6"/><path class="tick" pathLength="1" d="M8 12.4l2.7 2.7L16 9.3"/></svg>',
    calc: '<svg class="ic-calc" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5" y="3" width="14" height="18" rx="3"/><path d="M8.5 7.5h7"/><circle class="dot" cx="8.8" cy="12" r=".95" fill="currentColor" stroke="none"/><circle class="dot" cx="12" cy="12" r=".95" fill="currentColor" stroke="none"/><circle class="dot" cx="15.2" cy="12" r=".95" fill="currentColor" stroke="none"/><circle class="dot" cx="8.8" cy="16" r=".95" fill="currentColor" stroke="none"/><path d="M12 16h3.4"/></svg>',
    stuHome: '<svg class="ic-profile" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="3.5" width="16" height="17" rx="3"/><circle cx="12" cy="9.6" r="2.4"/><path d="M7.8 16.6c.8-1.9 2.3-2.8 4.2-2.8s3.4.9 4.2 2.8"/></svg>',
    me: '<svg class="ic-me" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="8" r="3.8"/><path d="M4.8 20c.8-3.8 3.4-5.8 7.2-5.8s6.4 2 7.2 5.8"/></svg>'
  };

  function navItemsForRole() {
    if (ui.role === 'student') {
      return [['stuHome', '我的档案'], ['calc', '算分'], ['me', '我的']];
    }
    return [['scores', '成绩'], ['attendance', '点名'], ['me', '我的']];
  }

  let navLastIndex = -1;
  let navTapFlag = false;

  // DawnUI「Gooey Tab Bar」：活动胶囊头部先到、尾部后跟，拉伸后回弹落位
  function renderBottomNav() {
    const nav = $('#bottomNav');
    if (!nav) return;
    const items = navItemsForRole();
    const activeIndex = items.findIndex(([t]) => t === ui.tab);
    const prevIndex = navLastIndex;
    const switching = prevIndex >= 0 && prevIndex !== activeIndex && prevIndex < items.length;
    nav.innerHTML =
      '<span class="nav-pill" aria-hidden="true"></span>' +
      items.map(([t, label]) =>
        '<button type="button" class="nav-item' + (ui.tab === t ? ' active' : '') + '" data-tab="' + t + '">' +
          '<span class="nav-ico">' + NAV_ICONS_V3[t] + '</span><span>' + label + '</span>' +
        '</button>'
      ).join('');
    nav.classList.toggle('nav-switching', switching || navTapFlag);
    nav.classList.toggle('nav-tapped', navTapFlag);
    navTapFlag = false;
    $$('.nav-item', nav).forEach(b => b.onclick = () => {
      if (b.dataset.tab === ui.tab) {
        navTapFlag = true;
        renderBottomNav();
        return;
      }
      setTab(b.dataset.tab);
    });
    updateNavBadges();

    const pill = $('.nav-pill', nav);
    const buttons = $$('.nav-item', nav);
    const geo = idx => {
      const ico = buttons[idx] && buttons[idx].querySelector('.nav-ico');
      if (!ico) return null;
      const nr = nav.getBoundingClientRect();
      const ir = ico.getBoundingClientRect();
      return { left: ir.left - nr.left, right: nr.width - (ir.right - nr.left), top: ir.top - nr.top, height: ir.height };
    };
    const to = activeIndex >= 0 ? geo(activeIndex) : null;
    if (pill && to) {
      const from = switching ? geo(prevIndex) : null;
      const apply = g => {
        pill.style.left = g.left + 'px';
        pill.style.right = Math.max(0, g.right) + 'px';
        pill.style.top = g.top + 'px';
        pill.style.height = g.height + 'px';
      };
      if (from && from.left !== to.left) {
        pill.style.transition = 'none';
        apply(from);
        void pill.offsetWidth;
        const dir = activeIndex > prevIndex ? 1 : -1;
        const lead = dir > 0 ? 'right' : 'left';
        const trail = dir > 0 ? 'left' : 'right';
        (window.requestAnimationFrame || ((fn) => setTimeout(fn, 0)))(() => {
          pill.style.transition = lead + ' .24s cubic-bezier(.5,0,.2,1), ' + trail + ' .48s cubic-bezier(.34,1.56,.64,1) .07s';
          apply(to);
        });
      } else {
        pill.style.transition = 'none';
        apply(to);
      }
    }
    navLastIndex = activeIndex;
  }

  function updateNavBadges() {
    const nav = $('#bottomNav');
    if (!nav) return;
    // 点名红色提醒角标已按要求移除；只保留成绩页「未保存」的小圆点
    const scBtn = $('[data-tab="scores"]', nav);
    if (scBtn) {
      const oldD = $('.nav-dot-badge', scBtn);
      if (oldD) oldD.remove();
      if (ui.entryDirty) {
        const sp = document.createElement('span');
        sp.className = 'nav-dot-badge';
        scBtn.appendChild(sp);
      }
    }
  }

  // ---------- 设置页返回键 / 浏览历史 ----------
  // 进入设置页时写入一条同页历史记录；按系统返回键时原生层调用 WebView.goBack()，
  // 触发 popstate 后把界面切回「我的」，而不是直接退出应用。
  const SETTINGS_HISTORY = { tixunView: 'settings' };
  function inSettingsPage() {
    return ui.tab === 'me' && ui.meSub === 'settings';
  }
  function isSettingsHistoryEntry() {
    try { return !!(history.state && history.state.tixunView === 'settings'); } catch (e) { return false; }
  }
  function pushSettingsHistory() {
    if (isSettingsHistoryEntry()) return;
    try { history.pushState(SETTINGS_HISTORY, ''); } catch (e) {}
  }
  function discardSettingsHistory() {
    if (isSettingsHistoryEntry()) { try { history.back(); } catch (e) {} }
  }
  function leaveSettings() {
    if (!inSettingsPage()) return;
    ui.meSub = 'main';
    render();
    window.scrollTo(0, 0);
    // 页内返回按钮与系统返回键保持一致，同时清掉设置页历史记录，避免下次返回错位
    discardSettingsHistory();
  }
  // ---------- v4.3 全局弹层返回键：弹窗 / 日历 / 选择弹层都可按返回键关闭 ----------
  // 每个弹层打开时写入一条同页历史记录；原生返回键 -> WebView.goBack() -> popstate，
  // 先把最上层弹层关掉并留在原页面；没有弹层时，设置页返回「我的」，其余主界面才退出应用。
  const OVERLAY_HISTORY_FLAG = 'tixunOverlay';
  const overlayStack = [];
  let overlayIgnoredPopstates = 0;
  let overlayClosingFromBack = 0;
  let overlayPopTimer = null;

  function topOverlay() {
    return overlayStack.length ? overlayStack[overlayStack.length - 1] : null;
  }

  function pushOverlayHistoryEntry() {
    try {
      const st = Object.assign({}, history.state || {});
      st[OVERLAY_HISTORY_FLAG] = true;
      history.pushState(st, '');
      return true;
    } catch (e) {
      return false;
    }
  }

  function registerOverlay(kind) {
    // 如果上一个弹窗刚由 UI 关闭、其历史回退还没执行，新弹窗直接复用这条历史，避免连续弹窗把返回层级弄乱
    if (overlayPopTimer) {
      clearTimeout(overlayPopTimer);
      overlayPopTimer = null;
      const pushed = !!(history.state && history.state[OVERLAY_HISTORY_FLAG]);
      const rec = { kind, pushed };
      overlayStack.push(rec);
      return rec;
    }
    const pushed = pushOverlayHistoryEntry();
    const rec = { kind, pushed };
    overlayStack.push(rec);
    return rec;
  }

  function removeTopOverlayOf(kind) {
    const top = topOverlay();
    if (top && top.kind === kind) return overlayStack.pop();
    for (let i = overlayStack.length - 1; i >= 0; i--) {
      if (overlayStack[i].kind === kind) return overlayStack.splice(i, 1)[0];
    }
    return null;
  }

  function popOverlayHistory(rec, wasTop) {
    if (overlayClosingFromBack > 0 || !rec || !rec.pushed || !wasTop) return;
    if (overlayPopTimer) clearTimeout(overlayPopTimer);
    overlayPopTimer = setTimeout(() => {
      overlayPopTimer = null;
      try {
        if (history.state && history.state[OVERLAY_HISTORY_FLAG]) {
          overlayIgnoredPopstates++;
          history.back();
        }
      } catch (e) {
        if (overlayIgnoredPopstates > 0) overlayIgnoredPopstates--;
      }
    }, 0);
  }

  window.addEventListener('popstate', () => {
    if (overlayIgnoredPopstates > 0) {
      overlayIgnoredPopstates--;
      return;
    }
    const top = topOverlay();
    if (top) {
      overlayClosingFromBack++;
      try {
        if (top.kind === 'date') closeDatePickerModal();
        else if (top.kind === 'sheet') closeSelectSheet();
        else closeModal();
      } finally {
        overlayClosingFromBack--;
      }
      return;
    }
    if (!inSettingsPage()) return;
    ui.meSub = 'main';
    render();
    window.scrollTo(0, 0);
  });

  function setRole(role) {
    if (role !== 'student' && role !== 'coach') return;
    const wasInSettings = inSettingsPage();
    ui.role = role;
    try { localStorage.setItem(ROLE_KEY, role); } catch (e) {}
    ui.meSub = 'main';
    ui.tab = role === 'student' ? 'stuHome' : 'scores';
    render();
    window.scrollTo(0, 0);
    if (wasInSettings) discardSettingsHistory();
    toast(role === 'student' ? '已切换到学生界面' : '已切换到教练界面');
  }

  function openSettings(sub) {
    ui.tab = 'me';
    ui.meSub = 'settings';
    ui.settingsTab = sub || 'roster';
    pushSettingsHistory();
    render();
    window.scrollTo(0, 0);
  }

  function setTab(tab) {
    const ae = document.activeElement;
    if (ae && ae.blur && isTextInput(ae)) { try { ae.blur(); } catch (e) {} }
    document.body.classList.remove('kb-open');
    if (tab === 'calc' && ui.role !== 'student') {
      toast('体育算法算分仅在学生版开放，可在「我的」切换到学生版使用');
      tab = 'scores';
    }
    const wasInSettings = inSettingsPage();
    // 兼容旧跳转：名单与数据统一归到「我的 -> 设置」
    if (tab === 'roster' || tab === 'data') {
      ui.tab = 'me'; ui.meSub = 'settings';
      ui.settingsTab = (tab === 'data') ? 'data' : 'roster';
      pushSettingsHistory();
    } else {
      ui.tab = tab;
      ui.meSub = 'main';
    }
    render();
    window.scrollTo(0, 0);
    if (wasInSettings && !inSettingsPage()) discardSettingsHistory();
  }

  function render() {
    if (ui.role !== 'student' && ui.tab === 'calc') { ui.tab = 'scores'; ui.meSub = 'main'; }
    if (ui.tab === 'roster' || ui.tab === 'data') {
      ui.settingsTab = ui.tab;
      ui.tab = 'me'; ui.meSub = 'settings';
    }
    const ae = document.activeElement;
    if (ae && ae.blur && isTextInput(ae)) { try { ae.blur(); } catch (e) {} }
    document.body.classList.remove('kb-open');
    renderBottomNav();
    const titles = {
      scores: ['三项成绩', '体育统考评分 · 训练记录'],
      attendance: ['体育课点名', '手动点选出勤 · 漏点人数醒目提醒'],
      roster: ['学生名单', '按班级分组 · 本地保存'],
      data: ['数据导入导出', 'Excel 批量导入 · 备份恢复'],
      calc: ['体育算分与目标计划', '河南本专科全量线 + 外省体育/师范 · 提分计划'],
      stuHome: ['我的训练档案', '个人信息 · 三项与文化成绩 · 目标改善建议']
    };
    let meta = titles[ui.tab] || titles.scores;
    if (ui.tab === 'me') {
      meta = ui.meSub === 'settings'
        ? ['设置', '名单管理 · 导入导出 · 版本与收录说明']
        : ['我的', ui.role === 'student' ? '学生个人中心 · 界面切换' : '教练工作台 · 界面切换'];
    }
    $('#pageTitle').textContent = meta[0];
    $('#pageSubtitle').textContent = meta[1];
    const inSettings = (ui.tab === 'me' && ui.meSub === 'settings');
    const hRole = $('#headerRoleBtn');
    if (hRole) {
      hRole.textContent = ui.role === 'student' ? '学生版' : '教练版';
      hRole.setAttribute('aria-label', '当前为' + hRole.textContent);
    }
    const hSet = $('#headerSettingsBtn');
    if (hSet) hSet.style.display = inSettings ? 'none' : '';
    const hBack = $('#headerBackBtn');
    if (hBack) hBack.style.display = inSettings ? '' : 'none';
    const main = $('#appMain');
    main.innerHTML = '';
    if (ui.tab === 'scores') renderScores(main);
    else if (ui.tab === 'attendance') renderAttendance(main);
    else if (ui.tab === 'stuHome') renderStudentHome(main);
    else if (ui.tab === 'me') {
      if (ui.meSub === 'settings') renderSettingsPage(main);
      else renderMyPage(main);
    } else renderCalculator(main);
    const hSave = $('#headerSaveBtn');
    if (hSave) {
      hSave.style.display = (ui.tab === 'scores' && ui.scoreMode === 'entry' && db.students.length > 0) ? '' : 'none';
      hSave.classList.toggle('dirty', !!ui.entryDirty);
    }
    enhanceSelects(main);
    enhanceDateInputs(main);
  }
  // ---------- 成绩模块 ----------
  function ensureEntryDraft() {
    if (ui.entryDraftDate !== ui.entryDate) {
      ui.entryDraftDate = ui.entryDate;
      ui.entryDraft = {};
      db.students.forEach(stu => {
        const r = findScore(stu.id, ui.entryDate);
        ui.entryDraft[stu.id] = r
          ? { s100: r.s100 == null ? '' : String(r.s100), jump: r.jump == null ? '' : String(r.jump), shot: r.shot == null ? '' : String(r.shot), note: r.note || '' }
          : { s100: '', jump: '', shot: '', note: '' };
      });
    }
  }

  function renderScores(main) {
    main.innerHTML =
      '<div class="segmented">' +
        '<button class="' + (ui.scoreMode === 'entry' ? 'active' : '') + '" data-smode="entry">录入成绩</button>' +
        '<button class="' + (ui.scoreMode === 'history' ? 'active' : '') + '" data-smode="history">历史与排行</button>' +
      '</div><div id="scoreSubView"></div>';

    $$('[data-smode]', main).forEach(b => b.onclick = () => { ui.scoreMode = b.dataset.smode; render(); });

    if (ui.scoreMode === 'entry') renderScoreEntry($('#scoreSubView'));
    else renderScoreHistory($('#scoreSubView'));
  }

  function entryFilteredStudents() {
    let list = filterByGroup(db.students, ui.entryGroup);
    const q = ui.entrySearch.trim();
    if (q) list = list.filter(s => matchSearchText((s.name || '') + ' ' + (s.group || '') + ' ' + (s.note || ''), q));
    return list;
  }

  function scoreRangeWarn(field, valStr) {
    const n = Scoring.toNum(valStr);
    if (n === null) return false;
    if (field === 's100') return n < 9 || n > 35;
    if (field === 'jump') return n < 0.8 || n > 3.8;
    if (field === 'shot') return n < 1.5 || n > 25;
    return false;
  }

  function renderScoreEntry(container) {
    if (db.students.length === 0) {
      container.innerHTML = emptyState('还没有学生名单', '可先添加学生，或用 Excel 一键导入名单') +
        '<div class="btn-bar mt12"><button class="btn btn-primary" id="emptyGoRoster">去管理名单</button></div>';
      $('#emptyGoRoster').onclick = () => setTab('roster');
      return;
    }
    ensureEntryDraft();

    container.innerHTML =
      '<div class="card">' +
        '<div style="margin-bottom:9px"><label class="field-label">测试日期</label><div class="row" style="gap:6px;flex-wrap:nowrap">' +
          '<input type="text" id="entryDate" value="' + esc(ui.entryDate) + '" readonly tabindex="-1" aria-label="当前测试日期" style="flex:1;min-width:0">' +
          '<button class="btn btn-light" id="btnEntryCal" type="button" title="按日历查看测试日期" style="flex:none;padding:8px 12px;gap:6px"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3.5" y="5" width="17" height="15.5" rx="3"/><path d="M8 3v4M16 3v4M3.5 10h17"/></svg>日历</button>' +
        '</div></div>' +
        '<div style="margin-bottom:9px"><label class="field-label">班级/组别</label><select id="entryGroup">' + groupOptionsHTML(ui.entryGroup) + '</select></div>' +
        '<div class="row">' +
          '<div class="grow"><input type="text" id="entrySearch" placeholder="搜索姓名 / 拼音 / 班级" value="' + esc(ui.entrySearch) + '"></div>' +
          '<button class="btn btn-light" id="entryClearFilter" style="display:none">清除筛选</button>' +
        '</div>' +
      '</div>' +
      '<div id="saveBannerMount"></div>' +
      '<div class="card" style="padding:10px 12px;margin-bottom:8px" id="entrySummaryCard"></div>' +
      '<div class="entry-save-bar">' +
        '<span class="small grow" id="saveStateText">' + esc(ui.lastSavedText || '输入后自动保存，也可点右上角随时保存') + '</span>' +
        '<button class="btn btn-primary btn-sm" id="btnManualSave" style="min-height:36px;padding:7px 16px">保存成绩</button>' +
      '</div>' +
      '<div id="entryCards" class="score-cards-grid"></div>';

    $('#btnEntryCal').onclick = () => {
      clearTimeout(ui.autoSaveTimer);
      saveEntryDraft(false);
      openTestDateCalendarModal();
    };
    $('#entryGroup').onchange = e => { ui.entryGroup = e.target.value; renderEntryCardsOnly(); };
    $('#entrySearch').oninput = e => { ui.entrySearch = e.target.value; renderEntryCardsOnly(); };
    $('#entryClearFilter').onclick = () => { ui.entryGroup = '__ALL__'; ui.entrySearch = ''; render(); };
    $('#btnManualSave').onclick = () => { clearTimeout(ui.autoSaveTimer); saveEntryDraft(true); };

    renderEntrySummary();
    renderEntryCardsOnly();
  }

  function entrySummaryData() {
    const list = entryFilteredStudents();
    let recorded = 0, genderMissing = 0, totalSum = 0, totalCnt = 0;
    list.forEach(stu => {
      const d = ui.entryDraft[stu.id] || {};
      const vals = [Scoring.toNum(d.s100), Scoring.toNum(d.jump), Scoring.toNum(d.shot)].filter(v => v !== null);
      if (vals.length > 0) {
        recorded++;
        if (stu.gender !== '男' && stu.gender !== '女') genderMissing++;
      }
      const sc = Scoring.calcAll(d.s100, d.jump, d.shot, stu.gender);
      if (sc.total !== null) { totalSum += sc.total; totalCnt++; }
    });
    return { shown: list.length, recorded, genderMissing, avg: totalCnt ? Math.round(totalSum / totalCnt * 10) / 10 : null };
  }

  function renderEntrySummary() {
    const el = $('#entrySummaryCard');
    if (!el) return;
    const s = entrySummaryData();
    el.innerHTML =
      '<div class="row" style="justify-content:space-between;flex-wrap:wrap;gap:6px">' +
        '<div><span class="bold">当前显示 ' + s.shown + ' 人</span><span class="small"> · 已录成绩 ' + s.recorded + ' 人</span></div>' +
        '<div class="small">平均总分：<span class="bold text-primary" style="font-size:15px">' + (s.avg === null ? '—' : Scoring.fmtScore(s.avg)) + '</span></div>' +
      '</div>' +
      (s.genderMissing ? '<div class="small text-amber mt8">有 ' + s.genderMissing + ' 名学生未设置性别，无法自动查表算分，请先在名单里补齐男女。</div>' : '');
    const clearBtn = $('#entryClearFilter');
    if (clearBtn) clearBtn.style.display = (ui.entryGroup !== '__ALL__' || ui.entrySearch) ? '' : 'none';
    updateSaveBanner();
  }

  function updateSaveBanner() {
    const box = $('#saveBannerMount');
    if (!box) return;
    if (ui.entryDirty) {
      box.innerHTML = '<div class="save-banner sb-dirty">' +
        '<span class="d-dot dot-amber pulse"></span>' +
        '<div class="grow"><div class="sb-title">有未保存的成绩修改</div><div class="sb-sub">正在自动保存，也可立即手动存盘</div></div>' +
        '<button type="button" class="btn btn-sm btn-primary" id="bannerSaveBtn">立即保存</button></div>';
      const b = $('#bannerSaveBtn', box);
      if (b) b.onclick = () => { clearTimeout(ui.autoSaveTimer); saveEntryDraft(true); };
    } else {
      box.innerHTML = '<div class="save-banner sb-clean">' +
        '<span class="d-dot"></span><div class="small grow" style="font-weight:700">' + esc(ui.lastSavedText || '成绩自动保存已开启，右上角「保存成绩」可随时手动保存') + '</div></div>';
    }
  }

  function scoreFieldHTML(stu, field, label, unit, val) {
    const warn = scoreRangeWarn(field, val) ? ' warn' : '';
    return '<div class="score-field' + warn + '" data-field-box="' + field + '">' +
      '<div class="unit">' + label + ' <span style="color:#A3A3A3">(' + unit + ')</span></div>' +
      '<input type="text" inputmode="decimal" class="score-val" data-sid="' + stu.id + '" data-field="' + field + '" value="' + esc(val) + '" placeholder="—">' +
      '<div class="pt" data-pt="' + field + '"></div>' +
    '</div>';
  }

  function fillScorePills(card, stu, d) {
    const sc = Scoring.calcAll(d.s100, d.jump, d.shot, stu.gender);
    const map = { s100: sc.s100, jump: sc.jump, shot: sc.shot };
    ['s100', 'jump', 'shot'].forEach(k => {
      const box = $('[data-field-box="' + k + '"]', card);
      if (box) box.classList.toggle('warn', scoreRangeWarn(k, d[k]));
      const pt = $('[data-pt="' + k + '"]', card);
      if (pt) {
        if (d[k] !== '' && (stu.gender !== '男' && stu.gender !== '女')) {
          pt.textContent = '需设性别'; pt.style.color = '#D97706';
        } else {
          pt.textContent = map[k] === null ? '未计分' : ('得分 ' + Scoring.fmtScore(map[k]));
          pt.style.color = '';
        }
      }
    });
    const pill = $('.score-pill', card);
    if (pill) {
      const anyVal = Scoring.toNum(d.s100) !== null || Scoring.toNum(d.jump) !== null || Scoring.toNum(d.shot) !== null;
      pill.className = 'score-pill' + (anyVal ? '' : ' empty');
      pill.textContent = sc.total === null ? (anyVal ? '已录入' : '未录入') : ('总分 ' + Scoring.fmtScore(sc.total));
    }
  }

  function renderEntryCardsOnly() {
    const wrap = $('#entryCards');
    if (!wrap) return;
    const list = entryFilteredStudents();
    if (list.length === 0) {
      wrap.innerHTML = '<div style="grid-column:1/-1">' + emptyState('没有符合条件的学生', '请调整班级筛选或搜索关键词') + '</div>';
      renderEntrySummary();
      return;
    }
    wrap.innerHTML = list.map(stu => {
      const d = ui.entryDraft[stu.id] || { s100: '', jump: '', shot: '', note: '' };
      return '<div class="stu-card" data-card-sid="' + stu.id + '">' +
        '<div class="stu-head">' +
          '<div><span class="stu-name">' + esc(stu.name) + '</span>' + genderTag(stu.gender) +
            '<div class="stu-sub">' + esc(stu.group || '未分组') + (stu.note ? ' · ' + esc(stu.note) : '') + '</div>' +
          '</div>' +
          '<span class="score-pill">—</span>' +
        '</div>' +
        '<div class="score-inputs">' +
          scoreFieldHTML(stu, 's100', '100米', '秒', d.s100) +
          scoreFieldHTML(stu, 'jump', '立定跳远', '米', d.jump) +
          scoreFieldHTML(stu, 'shot', '原地推铅球', '米', d.shot) +
        '</div>' +
        '<div class="score-foot">' +
          '<input type="text" class="score-note" data-sid="' + stu.id + '" placeholder="备注（选填）" value="' + esc(d.note || '') + '">' +
          '<button class="btn btn-sm btn-light entry-detail-btn" data-sid="' + stu.id + '">档案</button>' +
        '</div>' +
      '</div>';
    }).join('');

    list.forEach(stu => {
      const card = $('[data-card-sid="' + stu.id + '"]', wrap);
      if (card) fillScorePills(card, stu, ui.entryDraft[stu.id] || {});
    });

    $$('.score-val', wrap).forEach(inp => {
      inp.addEventListener('input', e => {
        const sid = e.target.dataset.sid;
        const field = e.target.dataset.field;
        if (!ui.entryDraft[sid]) ui.entryDraft[sid] = { s100: '', jump: '', shot: '', note: '' };
        ui.entryDraft[sid][field] = e.target.value.trim();
        const stu = getStudent(sid);
        const card = e.target.closest('.stu-card');
        if (stu && card) fillScorePills(card, stu, ui.entryDraft[sid]);
        renderEntrySummary();
        scheduleAutoSave();
      });
    });
    $$('.score-note', wrap).forEach(inp => {
      inp.addEventListener('input', e => {
        const sid = e.target.dataset.sid;
        if (!ui.entryDraft[sid]) ui.entryDraft[sid] = { s100: '', jump: '', shot: '', note: '' };
        ui.entryDraft[sid].note = e.target.value;
        scheduleAutoSave();
      });
    });
    $$('.entry-detail-btn', wrap).forEach(btn => {
      btn.onclick = () => openStudentDetailModal(btn.dataset.sid);
    });
    renderEntrySummary();
  }

  function scheduleAutoSave() {
    clearTimeout(ui.autoSaveTimer);
    ui.entryDirty = true;
    const hSave = $('#headerSaveBtn');
    if (hSave) hSave.classList.add('dirty');
    const st = $('#saveStateText');
    if (st) st.textContent = '正在自动保存…';
    updateSaveBanner();
    updateNavBadges();
    ui.autoSaveTimer = setTimeout(() => saveEntryDraft(false), 650);
  }

  function saveEntryDraft(manual) {
    if (!ui.entryDraftDate) return;
    const date = ui.entryDraftDate;
    Object.keys(ui.entryDraft).forEach(sid => {
      if (!getStudent(sid)) return;
      const d = ui.entryDraft[sid];
      upsertScore(sid, date, d, d.note);
    });
    // 重算所有涉及该日期的记录得分（兼容性别修改后的重算）
    db.scores.forEach(r => {
      if (r.date === date) {
        const stu = getStudent(r.studentId);
        if (stu) {
          const sc = Scoring.calcAll(r.s100, r.jump, r.shot, stu.gender);
          r.s100Score = sc.s100; r.jumpScore = sc.jump; r.shotScore = sc.shot; r.total = sc.total;
        }
      }
    });
    if (saveDB()) {
      ui.entryDirty = false;
      const hSave = $('#headerSaveBtn');
      if (hSave) hSave.classList.remove('dirty');
      const t = new Date();
      ui.lastSavedText = (manual ? '已保存 ' : '已自动保存 ') + pad2(t.getHours()) + ':' + pad2(t.getMinutes()) + ':' + pad2(t.getSeconds());
      const st = $('#saveStateText');
      if (st) st.textContent = ui.lastSavedText;
      updateSaveBanner();
      updateNavBadges();
      if (manual) toast('成绩已保存到本机');
    }
  }

  function getHistoryFiltered() {
    let list = db.scores.slice();
    if (ui.histDate) list = list.filter(r => r.date === ui.histDate);
    if (ui.histGroup !== '__ALL__') {
      const allowed = new Set(filterByGroup(db.students, ui.histGroup).map(s => s.id));
      list = list.filter(r => allowed.has(r.studentId));
    }
    const q = ui.histSearch.trim().toLowerCase();
    if (q) {
      list = list.filter(r => {
        const stu = getStudent(r.studentId);
        return stu && matchSearchText((stu.name || '') + ' ' + (stu.group || ''), q);
      });
    }
    list.sort((a, b) => {
      if (ui.histSort === 'dateDesc') return b.date.localeCompare(a.date) || (b.total || 0) - (a.total || 0);
      if (ui.histSort === 'roster') {
        const ia = db.students.findIndex(s => s.id === a.studentId);
        const ib = db.students.findIndex(s => s.id === b.studentId);
        return ia - ib || b.date.localeCompare(a.date);
      }
      return (b.total == null ? -1 : b.total) - (a.total == null ? -1 : a.total) || b.date.localeCompare(a.date);
    });
    return list;
  }

  function renderScoreHistory(container) {
    container.innerHTML =
      '<div class="card">' +
        '<div style="margin-bottom:8px"><label class="field-label">按日期筛选（留空看全部）</label><input type="date" id="histDate" value="' + esc(ui.histDate) + '"></div>' +
        '<div style="margin-bottom:8px"><label class="field-label">班级/组别</label><select id="histGroup">' + groupOptionsHTML(ui.histGroup) + '</select></div>' +
        '<div class="row" style="margin-bottom:8px">' +
          '<div class="grow"><input type="text" id="histSearch" placeholder="搜索姓名或班级（支持拼音）" value="' + esc(ui.histSearch) + '"></div>' +
          '<button class="btn btn-sm btn-light" id="histAllDate">' + (ui.histDate ? '看全部日期' : '全部日期') + '</button>' +
        '</div>' +
        '<div class="row">' +
          '<div class="grow"><select id="histSort">' +
            '<option value="totalDesc"' + (ui.histSort === 'totalDesc' ? ' selected' : '') + '>按总分从高到低</option>' +
            '<option value="dateDesc"' + (ui.histSort === 'dateDesc' ? ' selected' : '') + '>按日期从新到旧</option>' +
            '<option value="roster"' + (ui.histSort === 'roster' ? ' selected' : '') + '>按名单顺序</option>' +
          '</select></div>' +
          '<button class="btn btn-outline" id="histExportBtn">导出结果</button>' +
        '</div>' +
      '</div>' +
      '<div class="small" id="histMetaLine" style="margin:0 4px 10px"></div>' +
      '<div id="histList"></div>';

    $('#histDate').onchange = e => { ui.histDate = e.target.value; $('#histAllDate').textContent = ui.histDate ? '看全部日期' : '全部日期'; renderHistoryListOnly(); };
    $('#histGroup').onchange = e => { ui.histGroup = e.target.value; renderHistoryListOnly(); };
    $('#histSearch').oninput = e => { ui.histSearch = e.target.value; renderHistoryListOnly(); };
    $('#histAllDate').onclick = () => { ui.histDate = ''; $('#histDate').value = ''; $('#histAllDate').textContent = '全部日期'; renderHistoryListOnly(); };
    $('#histSort').onchange = e => { ui.histSort = e.target.value; renderHistoryListOnly(); };
    $('#histExportBtn').onclick = () => exportScoresExcel(getHistoryFiltered(), '成绩记录_筛选');
    renderHistoryListOnly();
  }

  function renderHistoryListOnly() {
    const list = getHistoryFiltered();
    $('#histMetaLine').textContent = '共 ' + list.length + ' 条记录 · 点击卡片可修改';
    const container = $('#histList');
    container.innerHTML = list.length === 0 ? emptyState('暂无成绩记录', '在「录入成绩」里录入后会显示在这里') : list.map(r => {
      const stu = getStudent(r.studentId) || { name: '已删除学生', group: '', gender: '' };
      return '<div class="list-item hist-card" data-rid="' + r.id + '" style="cursor:pointer">' +
        '<div class="item-top">' +
          '<div><span class="bold" style="font-size:15px">' + esc(stu.name) + '</span>' + genderTag(stu.gender) +
            '<div class="small mt8" style="margin-top:2px">' + esc(r.date) + (stu.group ? ' · ' + esc(stu.group) : '') + '</div></div>' +
          '<div style="display:flex;gap:6px;align-items:center">' +
            '<span class="score-pill' + (r.total === null ? ' empty' : '') + '">' + (r.total === null ? '未算分' : '总分 ' + Scoring.fmtScore(r.total)) + '</span>' +
            '<button class="btn btn-sm btn-danger hist-del" data-rid="' + r.id + '">删</button>' +
          '</div>' +
        '</div>' +
        '<div class="item-values">' +
          '<div><div class="v">' + (r.s100 == null ? '—' : fmtNum(r.s100)) + '</div><div class="k">100米 ' + (r.s100Score != null ? '(' + Scoring.fmtScore(r.s100Score) + '分)' : '') + '</div></div>' +
          '<div><div class="v">' + (r.jump == null ? '—' : fmtNum(r.jump)) + '</div><div class="k">跳远 ' + (r.jumpScore != null ? '(' + Scoring.fmtScore(r.jumpScore) + '分)' : '') + '</div></div>' +
          '<div><div class="v">' + (r.shot == null ? '—' : fmtNum(r.shot)) + '</div><div class="k">铅球 ' + (r.shotScore != null ? '(' + Scoring.fmtScore(r.shotScore) + '分)' : '') + '</div></div>' +
          '<div><div class="v text-primary">' + (r.total == null ? '—' : Scoring.fmtScore(r.total)) + '</div><div class="k">三项总分</div></div>' +
        '</div>' +
        (r.note ? '<div class="small mt8">备注：' + esc(r.note) + '</div>' : '') +
      '</div>';
    }).join('');

    $$('.hist-card', container).forEach(card => {
      card.addEventListener('click', e => {
        if (e.target.classList.contains('hist-del')) return;
        openScoreEditModal(card.dataset.rid);
      });
    });
    $$('.hist-del', container).forEach(btn => {
      btn.onclick = async e => {
        e.stopPropagation();
        const ok = await confirmBox('删除这条成绩？', '删除后不可恢复，确定删除该次测试记录吗？', '删除', true);
        if (ok) {
          db.scores = db.scores.filter(r => r.id !== btn.dataset.rid);
          saveDB(); toast('已删除'); renderHistoryListOnly();
        }
      };
    });
  }

  function openScoreEditModal(rid) {
    const r = db.scores.find(x => x.id === rid);
    if (!r) return;
    const stu = getStudent(r.studentId) || { name: '学生', gender: '' };
    const box = openModal('修改成绩 · ' + stu.name,
      '<label class="field-label">测试日期</label><input type="date" id="editRDate" value="' + esc(r.date) + '" class="mt8" style="margin-bottom:10px">' +
      '<div class="col-3">' +
        '<div><label class="field-label">100米（秒）</label><input type="text" inputmode="decimal" id="editRS100" value="' + (r.s100 == null ? '' : esc(r.s100)) + '"></div>' +
        '<div><label class="field-label">立定跳远（米）</label><input type="text" inputmode="decimal" id="editRJump" value="' + (r.jump == null ? '' : esc(r.jump)) + '"></div>' +
        '<div><label class="field-label">铅球（米）</label><input type="text" inputmode="decimal" id="editRShot" value="' + (r.shot == null ? '' : esc(r.shot)) + '"></div>' +
      '</div>' +
      '<label class="field-label mt12">备注</label><input type="text" id="editRNote" value="' + esc(r.note || '') + '">' +
      '<p class="small" id="editRPreview"></p>' +
      '<div class="modal-actions"><button class="btn btn-light" id="editRCancel">取消</button><button class="btn btn-primary" id="editROK">保存</button></div>');

    function preview() {
      const stu2 = getStudent(r.studentId) || {};
      const sc = Scoring.calcAll($('#editRS100', box).value, $('#editRJump', box).value, $('#editRShot', box).value, stu2.gender);
      $('#editRPreview', box).textContent = '得分预览：100米 ' + Scoring.fmtScore(sc.s100) + ' · 跳远 ' + Scoring.fmtScore(sc.jump) + ' · 铅球 ' + Scoring.fmtScore(sc.shot) + ' · 总分 ' + (sc.total == null ? '—' : Scoring.fmtScore(sc.total));
    }
    ['#editRS100', '#editRJump', '#editRShot'].forEach(sel => $(sel, box).addEventListener('input', preview));
    preview();
    $('#editRCancel', box).onclick = closeModal;
    $('#editROK', box).onclick = () => {
      const date = $('#editRDate', box).value || r.date;
      const target = $('#editRS100', box).value.trim() || $('#editRJump', box).value.trim() || $('#editRShot', box).value.trim() || $('#editRNote', box).value.trim();
      if (date !== r.date && findScore(r.studentId, date)) {
        toast('该学生当天已有成绩记录，请直接编辑那条'); return;
      }
      db.scores = db.scores.filter(x => x.id !== r.id);
      if (target) upsertScore(r.studentId, date, { s100: $('#editRS100', box).value, jump: $('#editRJump', box).value, shot: $('#editRShot', box).value }, $('#editRNote', box).value);
      saveDB(); closeModal(); toast('已更新'); render();
    };
  }

  // ---------- 成绩日历（月历） ----------
  let calSeq = 0;
  function shiftYM(ym, delta) {
    const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
    const d = new Date(y, m - 1 + delta, 1);
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1);
  }
  function monthCalendarCells(ym) {
    const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
    const first = new Date(y, m - 1, 1);
    const startOffset = (first.getDay() + 6) % 7; // 周一为第一天
    const daysInMonth = new Date(y, m, 0).getDate();
    const daysPrev = new Date(y, m - 1, 0).getDate();
    const cells = [];
    for (let i = 0; i < 42; i++) {
      const idx = i - startOffset;
      if (idx < 0) {
        const num = daysPrev + idx + 1, pym = shiftYM(ym, -1);
        cells.push({ date: pym + '-' + pad2(num), day: num, inMonth: false });
      } else if (idx >= daysInMonth) {
        const num = idx - daysInMonth + 1, nym = shiftYM(ym, 1);
        cells.push({ date: nym + '-' + pad2(num), day: num, inMonth: false });
      } else {
        cells.push({ date: ym + '-' + pad2(idx + 1), day: idx + 1, inMonth: true });
      }
    }
    return cells;
  }
  function ymLabel(ym) { return Number(ym.slice(0, 4)) + '年' + Number(ym.slice(5, 7)) + '月'; }
  function weekdayHeaderHTML() {
    return '<div class="sc-cal-grid cal-weekdays"><span>一</span><span>二</span><span>三</span><span>四</span><span>五</span><span>六</span><span>日</span></div>';
  }

  // ---------- v4.2 日期控件统一：只读显示 + 应用内月历弹窗（与测试日期效果一致） ----------
  function dateInputTitle(input) {
    if (input.dataset.dateTitle) return input.dataset.dateTitle;
    let node = input.previousElementSibling;
    while (node && node.tagName !== 'LABEL') node = node.previousElementSibling;
    let text = node ? node.textContent : '';
    if (!text) {
      if (input.classList.contains('day-date-input')) text = '测试日期';
      else if (input.id === 'histDate') text = '按日期筛选';
      else text = '选择日期';
    }
    return text.replace(/（[^）]*）/g, '').replace(/\s+/g, ' ').trim() || '选择日期';
  }

  function closeDatePickerModal() {
    const root = $('#datePickerRoot');
    const wasTop = !!(topOverlay() && topOverlay().kind === 'date');
    const rec = removeTopOverlayOf('date');
    if (root) root.innerHTML = '';
    popOverlayHistory(rec, wasTop);
    setTimeout(() => { if (!isTextInput(document.activeElement)) document.body.classList.remove('kb-open'); }, 120);
  }

  function openDatePickerModal(opts) {
    opts = opts || {};
    const root = $('#datePickerRoot');
    if (!root) return;
    const top = topOverlay();
    const reuseHistory = !!(top && top.kind === 'date' && root.querySelector('.modal-mask'));
    const value = opts.value || '';
    let ym = /^\d{4}-\d{2}/.test(value) ? value.slice(0, 7) : todayStr().slice(0, 7);
    const title = opts.title || '选择日期';
    const allowClear = !!opts.allowClear;
    root.innerHTML =
      '<div class="modal-mask">' +
        '<div class="modal-box" role="dialog" aria-modal="true" aria-label="' + esc(title) + '">' +
          '<div class="modal-title"><span>' + esc(title) + '</span><button type="button" class="modal-close" id="dpClose" aria-label="关闭"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg></button></div>' +
          '<div class="modal-body">' +
            '<p class="hint" style="margin:0 0 10px">点选日期即可应用；带黑底的日期是当前日期。</p>' +
            '<div class="sc-cal-head"><button class="cal-nav" id="dpPrev" type="button">‹ 上月</button><span class="ym-title" id="dpTitle"></span><button class="cal-nav" id="dpNext" type="button">下月 ›</button></div>' +
            weekdayHeaderHTML() +
            '<div class="sc-cal-grid" id="dpCells" style="margin-top:4px"></div>' +
            '<div class="modal-actions">' +
              (allowClear ? '<button class="btn btn-light" id="dpClear" type="button">清空日期</button>' : '') +
              '<button class="btn btn-light" id="dpToday" type="button">回到今天</button>' +
              '<button class="btn btn-light" id="dpCancel" type="button">取消</button>' +
            '</div>' +
          '</div>' +
        '</div>' +
      '</div>';
    const box = $('.modal-box', root);
    const finish = val => {
      closeDatePickerModal();
      if (opts.onPick) opts.onPick(val);
    };
    function renderCells() {
      $('#dpTitle', box).textContent = ymLabel(ym);
      const today = todayStr();
      $('#dpCells', box).innerHTML = monthCalendarCells(ym).map(c => {
        const cls = 'cal-cell' + (c.inMonth ? '' : ' out-month') + (c.date === value ? ' selected' : '') + (c.date === today ? ' is-today' : '');
        return '<button type="button" class="' + cls + '" data-dpdate="' + c.date + '"><span class="dnum">' + c.day + '</span></button>';
      }).join('');
      $$('[data-dpdate]', box).forEach(b => b.onclick = () => finish(b.dataset.dpdate));
    }
    const mask = $('.modal-mask', root);
    mask.addEventListener('click', e => { if (e.target === mask) closeDatePickerModal(); });
    $('#dpClose', box).onclick = closeDatePickerModal;
    $('#dpPrev', box).onclick = () => { ym = shiftYM(ym, -1); renderCells(); };
    $('#dpNext', box).onclick = () => { ym = shiftYM(ym, 1); renderCells(); };
    $('#dpToday', box).onclick = () => finish(todayStr());
    $('#dpCancel', box).onclick = closeDatePickerModal;
    const clearBtn = $('#dpClear', box);
    if (clearBtn) clearBtn.onclick = () => finish('');
    renderCells();
    if (!reuseHistory) registerOverlay('date');
  }

  function enhanceDateInputs(root) {
    const base = root || document;
    $$('input[type="date"]', base).forEach(input => {
      if (input.dataset.customDate === '1') return;
      if (input.closest('#selectSheetRoot')) return;
      input.dataset.customDate = '1';
      const title = dateInputTitle(input);
      const wrap = document.createElement('div');
      wrap.className = 'date-field-wrap';
      if (input.classList.contains('mt8')) wrap.classList.add('mt8');
      if (input.getAttribute('style')) wrap.setAttribute('style', input.getAttribute('style'));
      const display = document.createElement('input');
      display.type = 'text';
      display.className = 'date-display';
      display.readOnly = true;
      display.tabIndex = -1;
      display.setAttribute('aria-label', '当前' + title);
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn btn-light date-cal-btn';
      btn.title = '打开日历选择' + title;
      btn.setAttribute('aria-label', '打开日历选择' + title);
      btn.innerHTML = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3.5" y="5" width="17" height="15.5" rx="3"/><path d="M8 3v4M16 3v4M3.5 10h17"/></svg>日历';
      wrap.appendChild(display);
      wrap.appendChild(btn);
      input.classList.add('native-date-hidden');
      input.setAttribute('aria-hidden', 'true');
      input.setAttribute('tabindex', '-1');
      input.removeAttribute('style');
      input.parentNode.insertBefore(wrap, input.nextSibling);
      const sync = () => {
        display.value = input.value || '';
        display.placeholder = (input.id === 'histDate') ? '全部日期' : '请选择日期';
      };
      input.addEventListener('change', sync);
      input.addEventListener('input', sync);
      sync();
      btn.addEventListener('click', () => {
        if (input.disabled) return;
        openDatePickerModal({
          title,
          value: input.value,
          allowClear: input.id === 'histDate' || input.dataset.dateClearable === '1',
          onPick: val => {
            input.value = val;
            sync();
            input.dispatchEvent(new Event('change', { bubbles: true }));
          }
        });
      });
    });
  }

  // 成绩页顶部的“日历”：浏览哪些日期录过成绩，点击日期直接跳到当天录入页
  function openTestDateCalendarModal() {
    let ym = (ui.entryDate || todayStr()).slice(0, 7);
    const box = openModal('按日历查看测试日期',
      '<p class="hint" style="margin:0 0 10px">蓝底日期已录过成绩（下方数字为当天已录人数），点任意日期即可切换查看或录入。</p>' +
      '<div class="sc-cal-head"><button class="cal-nav" id="tcPrev" type="button">‹ 上月</button><span class="ym-title" id="tcTitle"></span><button class="cal-nav" id="tcNext" type="button">下月 ›</button></div>' +
      weekdayHeaderHTML() +
      '<div class="sc-cal-grid" id="tcCells" style="margin-top:4px"></div>' +
      '<div class="modal-actions"><button class="btn btn-light" id="tcToday" type="button">回到今天</button><button class="btn btn-outline" id="tcHist" type="button">历史与排行</button></div>');

    function pickDate(d) {
      clearTimeout(ui.autoSaveTimer);
      saveEntryDraft(false);
      ui.entryDate = d;
      closeModal();
      render();
      toast('已切换到 ' + d + ' 的成绩');
    }

    function renderCells() {
      $('#tcTitle', box).textContent = ymLabel(ym);
      const today = todayStr();
      const countMap = {};
      db.scores.forEach(r => { countMap[r.date] = (countMap[r.date] || 0) + 1; });
      $('#tcCells', box).innerHTML = monthCalendarCells(ym).map(c => {
        const cnt = countMap[c.date] || 0;
        const cls = 'cal-cell' + (c.inMonth ? '' : ' out-month') + (cnt ? ' has-score' : '') + (c.date === ui.entryDate ? ' selected' : '') + (c.date === today ? ' is-today' : '');
        return '<button type="button" class="' + cls + '" data-pickdate="' + c.date + '">' +
          '<span class="dnum">' + c.day + '</span>' + (cnt ? '<span class="dtotal">' + cnt + '人</span>' : '') + '</button>';
      }).join('');
      $$('[data-pickdate]', box).forEach(b => b.onclick = () => pickDate(b.dataset.pickdate));
    }
    $('#tcPrev', box).onclick = () => { ym = shiftYM(ym, -1); renderCells(); };
    $('#tcNext', box).onclick = () => { ym = shiftYM(ym, 1); renderCells(); };
    $('#tcToday', box).onclick = () => pickDate(todayStr());
    $('#tcHist', box).onclick = () => { ui.scoreMode = 'history'; ui.histDate = ''; closeModal(); render(); };
    renderCells();
  }

  // 学生个人成绩日历：点日期即可查看/补录/修改该生当天成绩（直接保存到本机）
  function mountStudentScoreCalendar(container, sid, opts) {
    if (!container) return { selectDate: function () {} };
    const p = 'sc' + (++calSeq) + '_';
    const stu0 = getStudent(sid) || {};
    const stuRecs = db.scores.filter(r => r.studentId === sid).map(r => r.date).sort();
    let selDate = stuRecs.length ? stuRecs[stuRecs.length - 1] : todayStr();
    let ym = selDate.slice(0, 7);
    let delTimer = null;

    container.innerHTML =
      '<div class="sc-cal-head"><button class="cal-nav" id="' + p + 'prev" type="button">‹</button><span class="ym-title" id="' + p + 'title"></span><button class="cal-nav" id="' + p + 'next" type="button">›</button></div>' +
      weekdayHeaderHTML() +
      '<div class="sc-cal-grid" id="' + p + 'cells" style="margin-top:4px"></div>' +
      '<div class="small" style="margin-top:6px">蓝底为该生已有成绩的日期（下方为总分），点日期即可查看或修改</div>' +
      '<div class="day-editor" id="' + p + 'editor"></div>';

    function currentGender() {
      if (opts && opts.getGender) return opts.getGender();
      const st = getStudent(sid);
      return st ? st.gender : stu0.gender;
    }

    function renderCells() {
      $('#' + p + 'title', container).textContent = ymLabel(ym);
      const today = todayStr();
      $('#' + p + 'cells', container).innerHTML = monthCalendarCells(ym).map(c => {
        const r = findScore(sid, c.date);
        const cls = 'cal-cell' + (c.inMonth ? '' : ' out-month') + (r ? ' has-score' : '') + (c.date === selDate ? ' selected' : '') + (c.date === today ? ' is-today' : '');
        const sub = r ? '<span class="dtotal">' + (r.total != null ? Scoring.fmtScore(r.total) : '·') + '</span>' : '';
        return '<button type="button" class="' + cls + '" data-day="' + c.date + '"><span class="dnum">' + c.day + '</span>' + sub + '</button>';
      }).join('');
      $$('[data-day]', container).forEach(b => b.onclick = () => selectDate(b.dataset.day));
    }

    function renderEditor() {
      clearTimeout(delTimer);
      const r = findScore(sid, selDate);
      const ed = $('#' + p + 'editor', container);
      ed.innerHTML =
        '<div class="day-top">' +
          '<input type="date" class="day-date-input" id="' + p + 'date" value="' + esc(selDate) + '">' +
          '<span class="tag ' + (r ? 'tag-male' : '') + '" id="' + p + 'badge">' + (r ? '已录成绩' : '可补录') + '</span>' +
        '</div>' +
        '<div class="col-3">' +
          '<div><label class="field-label">100米(秒)</label><input type="text" inputmode="decimal" class="de-val" data-k="s100" value="' + (r && r.s100 != null ? esc(r.s100) : '') + '" placeholder="—"></div>' +
          '<div><label class="field-label">跳远(米)</label><input type="text" inputmode="decimal" class="de-val" data-k="jump" value="' + (r && r.jump != null ? esc(r.jump) : '') + '" placeholder="—"></div>' +
          '<div><label class="field-label">铅球(米)</label><input type="text" inputmode="decimal" class="de-val" data-k="shot" value="' + (r && r.shot != null ? esc(r.shot) : '') + '" placeholder="—"></div>' +
        '</div>' +
        '<input type="text" class="de-note mt8" id="' + p + 'note" placeholder="备注（选填）" value="' + esc(r ? (r.note || '') : '') + '">' +
        '<div class="small" id="' + p + 'prev" style="margin:7px 0;color:var(--primary);font-weight:600"></div>' +
        '<div class="row" style="gap:8px">' +
          '<button type="button" class="btn btn-primary btn-sm" id="' + p + 'save" style="flex:1">保存该日成绩</button>' +
          '<button type="button" class="btn btn-danger btn-sm" id="' + p + 'del" style="' + (r ? '' : 'display:none;') + '">删除</button>' +
        '</div>';

      const readVals = () => {
        const out = {};
        $$('.de-val', ed).forEach(inp => { out[inp.dataset.k] = inp.value.trim(); });
        return out;
      };
      function updatePreview() {
        const v = readVals();
        const sc = Scoring.calcAll(v.s100, v.jump, v.shot, currentGender());
        $('#' + p + 'prev', ed).textContent = '得分预览：100米 ' + Scoring.fmtScore(sc.s100) + ' · 跳远 ' + Scoring.fmtScore(sc.jump) + ' · 铅球 ' + Scoring.fmtScore(sc.shot) + ' · 总分 ' + (sc.total == null ? '—' : Scoring.fmtScore(sc.total));
      }
      $$('.de-val', ed).forEach(inp => inp.addEventListener('input', updatePreview));
      updatePreview();

      $('#' + p + 'date', ed).onchange = e => {
        const nd = e.target.value || selDate;
        selectDate(nd);
      };

      $('#' + p + 'save', ed).onclick = () => {
        const d = $('#' + p + 'date', ed).value || selDate;
        const v = readVals();
        const note = $('#' + p + 'note', ed).value.trim();
        if (Scoring.toNum(v.s100) === null && Scoring.toNum(v.jump) === null && Scoring.toNum(v.shot) === null && !note) {
          toast('三项成绩为空，如需清除请点「删除」'); return;
        }
        const other = findScore(sid, d);
        if (other && other !== r) {
          toast(d + ' 已有成绩记录，已打开当天记录，可直接修改');
          selectDate(d);
          return;
        }
        upsertScore(sid, d, v, note);
        saveDB();
        // 若该日期正是成绩录入页当前打开的日期，同步刷新录入页草稿与卡片
        if (ui.entryDraftDate === d) {
          const nr = findScore(sid, d);
          ui.entryDraft[sid] = nr
            ? { s100: nr.s100 == null ? '' : String(nr.s100), jump: nr.jump == null ? '' : String(nr.jump), shot: nr.shot == null ? '' : String(nr.shot), note: nr.note || '' }
            : { s100: '', jump: '', shot: '', note: '' };
          if (ui.tab === 'scores' && ui.scoreMode === 'entry' && $('#entryCards')) renderEntryCardsOnly();
        }
        selDate = d; ym = d.slice(0, 7);
        renderCells(); renderEditor();
        if (opts && opts.onSaved) opts.onSaved();
        toast('已保存 ' + d + ' 的成绩');
      };

      $('#' + p + 'del', ed).onclick = () => {
        const btn = $('#' + p + 'del', ed);
        if (btn.dataset.armed !== '1') {
          btn.dataset.armed = '1';
          btn.textContent = '再点一次确认删除';
          btn.classList.add('btn-danger-solid');
          delTimer = setTimeout(() => {
            if (btn.isConnected) { btn.dataset.armed = ''; btn.textContent = '删除'; btn.classList.remove('btn-danger-solid'); }
          }, 3000);
          return;
        }
        clearTimeout(delTimer);
        db.scores = db.scores.filter(x => !(x.studentId === sid && x.date === selDate));
        saveDB();
        if (ui.entryDraftDate === selDate && ui.entryDraft[sid]) {
          ui.entryDraft[sid] = { s100: '', jump: '', shot: '', note: '' };
          if (ui.tab === 'scores' && ui.scoreMode === 'entry' && $('#entryCards')) renderEntryCardsOnly();
        }
        renderCells(); renderEditor();
        if (opts && opts.onSaved) opts.onSaved();
        toast('已删除当天成绩');
      };
      enhanceDateInputs(ed);
    }

    function renderAll() { renderCells(); renderEditor(); }
    function selectDate(d) {
      selDate = d;
      if (d.slice(0, 7) !== ym) ym = d.slice(0, 7);
      renderAll();
    }

    $('#' + p + 'prev', container).onclick = () => { ym = shiftYM(ym, -1); renderCells(); };
    $('#' + p + 'next', container).onclick = () => { ym = shiftYM(ym, 1); renderCells(); };
    renderAll();

    return { selectDate: d => selectDate(d) };
  }

  function studentStatsHTML(sid) {
    const pb = studentPB(sid);
    let attP = 0, attA = 0, attL = 0;
    Object.keys(db.attendance).forEach(d => {
      const rec = db.attendance[d] ? db.attendance[d][sid] : null;
      if (!rec) return;
      if (rec.status === '出勤') attP++; else if (rec.status === '缺勤') attA++; else if (rec.status === '请假') attL++;
    });
    return '<div class="card-title mt12">历史最好成绩（PB）</div>' +
      '<div class="col-3">' +
        '<div class="stat-box"><div class="num text-primary">' + (pb.best100 == null ? '—' : fmtNum(pb.best100)) + '</div><div class="lbl">100米最快(秒)</div></div>' +
        '<div class="stat-box"><div class="num text-primary">' + (pb.bestJump == null ? '—' : fmtNum(pb.bestJump)) + '</div><div class="lbl">跳远最远(米)</div></div>' +
        '<div class="stat-box"><div class="num text-primary">' + (pb.bestShot == null ? '—' : fmtNum(pb.bestShot)) + '</div><div class="lbl">铅球最远(米)</div></div>' +
      '</div>' +
      '<div class="small mt8">共测试 ' + pb.count + ' 次 · 最高总分 ' + (pb.bestTotal == null ? '—' : Scoring.fmtScore(pb.bestTotal)) + ' 分</div>' +
      '<div class="card-title mt12">点名出勤概况（已点名 ' + (attP + attA + attL) + ' 次）</div>' +
      '<div class="row small"><span class="text-green bold">出勤 ' + attP + '</span><span class="text-red bold">缺勤 ' + attA + '</span><span class="text-amber bold">请假 ' + attL + '</span></div>';
  }

  function openStudentDetailModal(sid) {
    const stu = getStudent(sid);
    if (!stu) return;

    const box = openModal(stu.name + ' · 成绩档案',
      '<div class="small">' + genderTag(stu.gender) + ' <span class="tag">' + esc(stu.group || '未分组') + '</span>' + (stu.note ? ' <span class="small">' + esc(stu.note) + '</span>' : '') + '</div>' +
      '<div id="detailStatsWrap">' + studentStatsHTML(sid) + '</div>' +
      '<div class="card-title mt12">成绩日历（点日期查看 / 修改）</div>' +
      '<div id="detailCalMount"></div>' +
      '<div class="modal-actions"><button class="btn btn-light" id="detailClose">关闭</button><button class="btn btn-outline" id="detailEditStu">编辑学生信息</button></div>');

    const refreshStats = () => { $('#detailStatsWrap', box).innerHTML = studentStatsHTML(sid); };
    mountStudentScoreCalendar($('#detailCalMount', box), sid, { onSaved: refreshStats });
    $('#detailClose', box).onclick = closeModal;
    $('#detailEditStu', box).onclick = () => openStudentEditModal(sid);
  }

  // ---------- 点名模块 ----------
  function renderAttendance(main) {
    ui.attGroup = sanitizeAttGroup(ui.attGroup);
    saveAttGroup();
    main.innerHTML =
      '<div class="card">' +
        '<div style="margin-bottom:10px"><label class="field-label">上课日期</label><input type="date" id="attDate" value="' + esc(ui.attDate) + '"></div>' +
        '<div style="margin-bottom:10px"><label class="field-label">班级/组别</label><select id="attGroup">' + groupOptionsHTML(ui.attGroup) + '</select></div>' +
        '<div id="attSummaryWrap"></div>' +
        '<div class="btn-bar" style="margin-bottom:8px">' +
          '<button class="btn btn-light" id="attAllPresent">全部出勤</button>' +
          '<button class="btn btn-light" id="attResetUnmarked">重置未点</button>' +
          '<button class="btn btn-outline" id="attExportDay">导出当天</button>' +
        '</div>' +
        '<p class="hint" style="margin-top:0">点「出勤」按钮才会变绿；点错后再点一次该按钮即可取消，回到「未点」。</p>' +
      '</div>' +
      '<div class="filter-chips" id="attChips"></div>' +
      '<input type="text" id="attSearch" placeholder="搜索学生姓名（支持拼音）" value="' + esc(ui.attSearch) + '" style="margin-bottom:10px">' +
      '<div id="attRows"></div>';

    $('#attDate').onchange = e => { ui.attDate = e.target.value || todayStr(); render(); };
    $('#attGroup').onchange = e => { ui.attGroup = sanitizeAttGroup(e.target.value); saveAttGroup(); render(); };
    $('#attSearch').oninput = e => { ui.attSearch = e.target.value; renderAttRowsOnly(); };
    $('#attAllPresent').onclick = async () => {
      const list = filterByGroup(db.students, ui.attGroup);
      if (list.length === 0) return;
      const ok = await confirmBox('全部设为出勤？', '将把当前班级/筛选范围内的 ' + list.length + ' 名学生手动标记为出勤（含未点学生），确定吗？', '确定');
      if (ok) {
        if (!db.attendance[ui.attDate]) db.attendance[ui.attDate] = {};
        list.forEach(s => { db.attendance[ui.attDate][s.id] = { status: '出勤', note: (db.attendance[ui.attDate][s.id] || {}).note || '' }; });
        saveDB(); render(); toast('已全部设为出勤');
      }
    };
    $('#attResetUnmarked').onclick = async () => {
      const list = filterByGroup(db.students, ui.attGroup);
      if (list.length === 0) return;
      const ok = await confirmBox('重置为未点名？', '将清除当前范围内学生今天的考勤标记，全部恢复为「未点」，确定吗？', '重置', true);
      if (ok) {
        if (db.attendance[ui.attDate]) {
          list.forEach(s => { delete db.attendance[ui.attDate][s.id]; });
        }
        saveDB(); render(); toast('已重置为未点');
      }
    };
    $('#attExportDay').onclick = () => {
      const list = filterByGroup(db.students, ui.attGroup);
      const recs = list.map(s => ({ date: ui.attDate, student: s, status: attStatus(ui.attDate, s.id), note: attNote(ui.attDate, s.id) }));
      exportAttendanceDetailExcel(recs, '点名记录_' + ui.attDate + (ui.attGroup !== '__ALL__' ? '_' + ui.attGroup.replace(/[\\/:*?"<>|]/g, '') : ''));
    };

    renderAttSummaryOnly();
    renderAttRowsOnly();
  }

  function renderAttSummaryOnly() {
    const groupList = filterByGroup(db.students, ui.attGroup);
    let cU = 0, cP = 0, cA = 0, cL = 0;
    groupList.forEach(s => {
      const st = attStatus(ui.attDate, s.id);
      if (st === '出勤') cP++; else if (st === '缺勤') cA++; else if (st === '请假') cL++; else cU++;
    });
    const tip = groupList.length === 0 ? '' :
      (cU > 0
        ? '<div class="d-callout d-warn" style="margin:9px 0 10px;align-items:center"><div class="d-ico">!</div><div class="grow"><div class="d-title">还有 ' + cU + ' 人未点名 <span class="d-dot dot-amber pulse"></span></div><div class="d-body">学生不会默认出勤，点一下右侧【出勤】按钮变绿才算点到。</div></div><button type="button" class="btn btn-sm btn-light" id="attBannerOnlyUn" style="flex:none">只看未点</button></div>'
        : '<div class="d-callout d-success" style="margin:9px 0 10px;align-items:center"><div class="d-ico">✓</div><div class="grow"><div class="d-title">本范围已全部点名完毕</div><div class="d-body">出勤 ' + cP + ' 人 · 缺勤 ' + cA + ' 人 · 请假 ' + cL + ' 人</div></div></div>');
    $('#attSummaryWrap').innerHTML =
      '<div class="stat-grid-5">' +
        '<div class="stat-box"><div class="num">' + groupList.length + '</div><div class="lbl">应到</div></div>' +
        '<div class="stat-box" style="border-color:' + (cU > 0 ? '#F2B84B' : 'var(--border)') + '"><div class="num" style="color:' + (cU > 0 ? '#D97706' : '#8A8A8A') + '">' + cU + '</div><div class="lbl">未点</div></div>' +
        '<div class="stat-box"><div class="num text-green">' + cP + '</div><div class="lbl">出勤</div></div>' +
        '<div class="stat-box"><div class="num text-red">' + cA + '</div><div class="lbl">缺勤</div></div>' +
        '<div class="stat-box"><div class="num text-amber">' + cL + '</div><div class="lbl">请假</div></div>' +
      '</div>' +
      tip;
    const aob = $('#attBannerOnlyUn');
    if (aob) aob.onclick = () => { ui.attFilter = '未点'; renderAttSummaryOnly(); renderAttRowsOnly(); };
    updateNavBadges();
    const chipWrap = $('#attChips');
    chipWrap.innerHTML = ['全部', '未点', '缺勤', '请假', '出勤'].map(f =>
      '<button class="chip ' + (f === '未点' ? 'chip-slate' : f === '缺勤' ? 'chip-red' : f === '请假' ? 'chip-amber' : f === '出勤' ? 'chip-green' : '') + (ui.attFilter === f ? ' active' : '') + '" data-af="' + f + '">' +
      f + (f === '全部' ? '' : ' ' + (f === '未点' ? cU : f === '缺勤' ? cA : f === '请假' ? cL : cP)) + '</button>'
    ).join('');
    $$('#attChips .chip').forEach(ch => ch.onclick = () => { ui.attFilter = ch.dataset.af; renderAttSummaryOnly(); renderAttRowsOnly(); });
  }

  function renderAttRowsOnly() {
    let groupList = filterByGroup(db.students, ui.attGroup);
    const q = ui.attSearch.trim().toLowerCase();
    const searchList = q ? groupList.filter(s => matchSearchText(s.name, q)) : groupList;
    const shown = searchList.filter(s => ui.attFilter === '全部' || attStatus(ui.attDate, s.id) === ui.attFilter);

    const wrap = $('#attRows');
    wrap.innerHTML =
      (db.students.length === 0 ? emptyState('名单为空', '请先在「设置 → 名单管理」添加或导入学生') : '') +
      (db.students.length > 0 && shown.length === 0 ? emptyState('该分类下没有学生', '当前筛选：' + ui.attFilter) : '') +
      shown.map(s => attItemHTML(s, attStatus(ui.attDate, s.id))).join('');

    wrap.onclick = e => {
      const btn = e.target.closest('.att-btn');
      if (!btn) return;
      const item = btn.closest('.att-item');
      const sid = item.dataset.sid;
      const targetSt = btn.dataset.setst;
      const resultSt = setAttStatus(ui.attDate, sid, targetSt);
      renderAttSummaryOnly();
      if (ui.attFilter !== '全部' && ui.attFilter !== resultSt) {
        renderAttRowsOnly();
      } else {
        const stu = getStudent(sid);
        if (stu) {
          const temp = document.createElement('div');
          temp.innerHTML = attItemHTML(stu, resultSt);
          item.replaceWith(temp.firstElementChild);
        }
      }
    };

    let noteTimer = null;
    wrap.oninput = e => {
      if (!e.target.classList.contains('att-note')) return;
      const sid = e.target.dataset.sid;
      const curSt = attStatus(ui.attDate, sid);
      if (curSt !== '缺勤' && curSt !== '请假') return;
      if (!db.attendance[ui.attDate]) db.attendance[ui.attDate] = {};
      db.attendance[ui.attDate][sid].note = e.target.value;
      clearTimeout(noteTimer);
      noteTimer = setTimeout(saveDB, 400);
    };
  }

  function attItemHTML(s, st) {
    const hasNote = st === '缺勤' || st === '请假';
    return '<div class="att-item" data-sid="' + s.id + '" style="margin-bottom:8px">' +
      '<div class="att-row" style="margin-bottom:0;' + (st === '未点' ? 'border-color:#F2B84B;background:#FFFCF5;' : '') + 'border-bottom-left-radius:' + (hasNote ? '0' : '12px') + ';border-bottom-right-radius:' + (hasNote ? '0' : '12px') + '">' +
        '<div class="grow"><div class="bold" style="font-size:15px">' + esc(s.name) + '</div><div class="small">' + esc(s.group || '未分组') + (st === '未点' ? ' · 待点名' : '') + '</div></div>' +
        '<div class="att-btns">' +
          '<button class="att-btn ' + (st === '出勤' ? 'on-green' : '') + '" data-setst="出勤">出勤</button>' +
          '<button class="att-btn ' + (st === '缺勤' ? 'on-red' : '') + '" data-setst="缺勤">缺勤</button>' +
          '<button class="att-btn ' + (st === '请假' ? 'on-amber' : '') + '" data-setst="请假">请假</button>' +
        '</div>' +
      '</div>' +
      '<div class="att-note-wrap" style="display:' + (hasNote ? 'block' : 'none') + ';background:#fff;padding:8px 10px;border:1px solid var(--border);border-top:none;border-bottom-left-radius:12px;border-bottom-right-radius:12px">' +
        '<input type="text" class="att-note" data-sid="' + s.id + '" placeholder="备注原因（选填），自动保存" value="' + esc(attNote(ui.attDate, s.id)) + '">' +
      '</div>' +
    '</div>';
  }

  // ---------- 学生名单模块 ----------
  function renderRoster(main) {
    main.innerHTML =
      '<div class="card">' +
        '<div class="row" style="margin-bottom:10px">' +
          '<div class="grow"><input type="text" id="rosterSearch" placeholder="搜索姓名或班级（支持拼音）" value="' + esc(ui.rosterSearch) + '"></div>' +
          '<select id="rosterGroup" style="width:42%">' + groupOptionsHTML(ui.rosterGroup) + '</select>' +
        '</div>' +
        '<div class="btn-bar" style="margin-bottom:0">' +
          '<button class="btn btn-primary" id="btnAddStu">+ 添加学生</button>' +
          '<button class="btn btn-outline" id="btnImportStuExcel">导入名单</button>' +
          '<button class="btn btn-light" id="btnGroupRename">班级重命名</button>' +
        '</div>' +
      '</div>' +
      '<div class="small" id="rosterCountText" style="margin:0 4px 10px"></div>' +
      '<div id="rosterListWrap"></div>';

    $('#rosterSearch').oninput = e => { ui.rosterSearch = e.target.value; renderRosterListOnly(); };
    $('#rosterGroup').onchange = e => { ui.rosterGroup = e.target.value; renderRosterListOnly(); };
    $('#btnAddStu').onclick = () => openStudentEditModal(null);
    $('#btnImportStuExcel').onclick = () => pickFile('.xlsx,.xls,.csv', 'roster');
    $('#btnGroupRename').onclick = openGroupRenameModal;
    renderRosterListOnly();
  }

  function renderRosterListOnly() {
    let list = filterByGroup(db.students, ui.rosterGroup);
    const q = ui.rosterSearch.trim().toLowerCase();
    if (q) list = list.filter(s => matchSearchText((s.name || '') + ' ' + (s.group || ''), q));
    $('#rosterCountText').textContent = '共 ' + list.length + ' 人' + (ui.rosterGroup !== '__ALL__' ? '（已筛选班级）' : '');
    const main = $('#rosterListWrap');
    main.innerHTML = list.length === 0 ? emptyState(db.students.length === 0 ? '名单为空' : '没有匹配的学生', '可点上方「添加学生」或导入原成绩表里的「学生名单」') :
      list.map(s => {
        const pb = studentPB(s.id);
        return '<div class="list-item">' +
          '<div class="item-top">' +
            '<div><span class="bold" style="font-size:15px">' + esc(s.name) + '</span>' + genderTag(s.gender) + ' <span class="tag">' + esc(s.group || '未分组') + '</span>' +
              (s.note ? '<div class="small mt8">' + esc(s.note) + '</div>' : '') + '</div>' +
            '<div class="row" style="gap:5px">' +
              '<button class="btn btn-sm btn-light stu-edit" data-sid="' + s.id + '">编辑</button>' +
              '<button class="btn btn-sm btn-danger stu-del" data-sid="' + s.id + '">删</button>' +
            '</div>' +
          '</div>' +
          '<div class="row mt8" style="justify-content:space-between">' +
            '<span class="small">PB：100米 ' + (pb.best100 == null ? '—' : fmtNum(pb.best100)) + 's · 跳远 ' + (pb.bestJump == null ? '—' : fmtNum(pb.bestJump)) + 'm · 铅球 ' + (pb.bestShot == null ? '—' : fmtNum(pb.bestShot)) + 'm</span>' +
            '<button class="btn btn-sm btn-outline stu-profile" data-sid="' + s.id + '">档案</button>' +
          '</div>' +
        '</div>';
      }).join('');

    $$('.stu-edit', main).forEach(b => b.onclick = () => openStudentEditModal(b.dataset.sid));
    $$('.stu-profile', main).forEach(b => b.onclick = () => openStudentDetailModal(b.dataset.sid));
    $$('.stu-del', main).forEach(b => b.onclick = async () => {
      const stu = getStudent(b.dataset.sid);
      if (!stu) return;
      const ok = await confirmBox('删除学生「' + stu.name + '」？', '将同时删除该生的历史成绩和点名标记记录。', '删除', true);
      if (ok) {
        db.students = db.students.filter(s => s.id !== stu.id);
        db.scores = db.scores.filter(r => r.studentId !== stu.id);
        Object.keys(db.attendance).forEach(d => { delete db.attendance[d][stu.id]; });
        saveDB(); toast('已删除'); renderRosterListOnly();
      }
    });
  }

  function openStudentEditModal(sid) {
    const stu = sid ? getStudent(sid) : { name: '', gender: '男', group: '', note: '' };
    const box = openModal(sid ? '编辑学生' : '添加学生',
      '<label class="field-label">姓名 *</label><input type="text" id="stuFName" value="' + esc(stu.name) + '" placeholder="输入学生姓名">' +
      '<div class="col-2 mt12">' +
        '<div><label class="field-label">性别（用于查表算分）</label><select id="stuFGender">' +
          '<option value="男"' + (stu.gender === '男' ? ' selected' : '') + '>男</option>' +
          '<option value="女"' + (stu.gender === '女' ? ' selected' : '') + '>女</option>' +
          '<option value=""' + (!stu.gender ? ' selected' : '') + '>暂不设置</option>' +
        '</select></div>' +
        '<div><label class="field-label">班级 / 训练组</label><input type="text" id="stuFGroup" value="' + esc(stu.group || '') + '" placeholder="如：高三(2)班" list="groupDatalist"></div>' +
      '</div>' +
      '<datalist id="groupDatalist">' + groupsList().map(g => '<option value="' + esc(g) + '"></option>').join('') + '</datalist>' +
      '<label class="field-label mt12">备注</label><input type="text" id="stuFNote" value="' + esc(stu.note || '') + '" placeholder="选填">' +
      (sid ? '<div class="card-title mt12">成绩日历（修改成绩直接点日历里的保存）</div><p class="hint" style="margin:0 0 8px">上方姓名、性别、班级点底部「保存」生效；日历里改成绩请点「保存该日成绩」单独保存。</p><div id="editStuCalMount"></div>' : '') +
      '<div class="modal-actions"><button class="btn btn-light" id="stuFCancel">取消</button><button class="btn btn-primary" id="stuFOk">保存</button></div>');
    if (sid) {
      mountStudentScoreCalendar($('#editStuCalMount', box), sid, {
        getGender: () => $('#stuFGender', box).value,
        onSaved: () => { if ($('#rosterCountText')) renderRosterListOnly(); }
      });
    }
    $('#stuFCancel', box).onclick = closeModal;
    $('#stuFOk', box).onclick = () => {
      const name = $('#stuFName', box).value.trim();
      if (!name) { toast('请填写学生姓名'); return; }
      const gender = $('#stuFGender', box).value;
      const group = $('#stuFGroup', box).value.trim();
      const note = $('#stuFNote', box).value.trim();
      const dup = db.students.find(s => s.name === name && s.group === group && s.id !== sid);
      if (dup) { toast('同班级已有同名学生「' + name + '」'); return; }
      if (sid) {
        Object.assign(stu, { name, gender, group, note });
        // 性别改变后重算该生历史成绩得分
        db.scores.forEach(r => {
          if (r.studentId === sid) {
            const sc = Scoring.calcAll(r.s100, r.jump, r.shot, gender);
            r.s100Score = sc.s100; r.jumpScore = sc.jump; r.shotScore = sc.shot; r.total = sc.total;
          }
        });
      } else {
        db.students.push({ id: uid(), name, gender, group, note, createdAt: Date.now() });
      }
      saveDB(); closeModal(); toast('已保存学生'); render();
    };
  }

  function openGroupRenameModal(preselect) {
    const groups = groupsList();
    if (groups.length === 0) { toast('当前还没有班级名称，请先给学生填写班级'); return; }
    const selGroup = (preselect && groups.includes(preselect)) ? preselect : groups[0];
    const box = openModal('重命名班级 / 组别',
      '<p class="hint" style="margin-top:0">修改后该班级下所有学生的班级名称会一起更新；历史成绩、最好成绩和点名记录全部保留。</p>' +
      '<label class="field-label mt12">选择要重命名的班级</label>' +
      '<select id="rnOld">' + groups.map(g => {
        const cnt = db.students.filter(s => s.group === g).length;
        return '<option value="' + esc(g) + '"' + (g === selGroup ? ' selected' : '') + '>' + esc(g) + '（当前 ' + cnt + ' 人）</option>';
      }).join('') + '</select>' +
      '<label class="field-label mt12">新的班级名称</label>' +
      '<input type="text" id="rnNew" value="' + esc(selGroup) + '" placeholder="输入新班级名称">' +
      '<p class="small">如果填入另一个已存在的班级名称，会把两个班级合并到一起。</p>' +
      '<div class="modal-actions"><button class="btn btn-light" id="rnCancel">取消</button><button class="btn btn-primary" id="rnOk">保存名称</button></div>');

    $('#rnOld', box).onchange = e => { $('#rnNew', box).value = e.target.value; };
    $('#rnCancel', box).onclick = closeModal;
    $('#rnOk', box).onclick = async () => {
      const oldName = $('#rnOld', box).value;
      const newName = $('#rnNew', box).value.trim();
      if (!newName) { toast('新班级名称不能为空'); return; }
      if (oldName === newName) { closeModal(); toast('班级名称没有变化'); return; }

      const applyRename = () => {
        let cnt = 0;
        db.students.forEach(s => { if (s.group === oldName) { s.group = newName; cnt++; } });
        ['rosterGroup', 'entryGroup', 'attGroup', 'histGroup'].forEach(k => { if (ui[k] === oldName) ui[k] = newName; });
        saveAttGroup();
        saveDB(); closeModal(); toast('已将「' + oldName + '」改名为「' + newName + '」（' + cnt + '人）'); render();
      };

      if (groups.includes(newName)) {
        const ok = await confirmBox('合并到已存在的班级？', '「' + newName + '」已经存在，继续会把「' + oldName + '」的学生合并进该班级。', '确认合并');
        if (ok) applyRename();
        else openGroupRenameModal(oldName);
      } else {
        applyRename();
      }
    };
  }

  // ---------- 体育综合分计算器与目标提分模块 ----------
  function renderCalculator(main) {
    if (ui.role !== 'student') { ui.tab = 'scores'; ui.meSub = 'main'; render(); return; }
    const c = ui.calc;
    if (!['quick', 'library', 'target'].includes(c.subTab)) c.subTab = 'quick';
    main.innerHTML =
      '<div class="segmented calc-subnav">' +
        '<button type="button" data-csub="quick" class="' + (c.subTab === 'quick' ? 'active' : '') + '">快速算分</button>' +
        '<button type="button" data-csub="library" class="' + (c.subTab === 'library' ? 'active' : '') + '">全国院校库</button>' +
        '<button type="button" data-csub="target" class="' + (c.subTab === 'target' ? 'active' : '') + '">目标与提分</button>' +
      '</div>' +
      '<div id="calcSubBody"></div>';
    $$('[data-csub]', main).forEach(b => b.onclick = () => {
      c.subTab = b.dataset.csub; saveCalcState(); render();
    });
    const body = $('#calcSubBody', main);
    if (c.subTab === 'quick') renderCalcQuick(body);
    else if (c.subTab === 'library') renderCalcLibrary(body);
    else renderCalcTarget(body);
  }

  function fmtItemRaw(kind, v) {
    if (v === null || v === undefined || !isFinite(Number(v))) return '—';
    return kind === 's100' ? Number(v).toFixed(2) + '秒' : Number(v).toFixed(2) + '米';
  }
  function fmtImproveRaw(kind, cur, target) {
    const d = kind === 's100' ? (cur - target) : (target - cur);
    if (Math.abs(d) < 0.0005) return '保持现有成绩';
    if (kind === 's100') return (d > 0 ? '快 ' : '慢 ') + Math.abs(d).toFixed(2) + ' 秒';
    return (d > 0 ? '远 ' : '近 ') + Math.round(Math.abs(d) * 100) + ' 厘米';
  }

  function renderCalcQuick(body) {
    const c = ui.calc;
    const m = ALGO_META[c.algo] || ALGO_META['3:7'];
    const batchNote = c.batch === '专科' ? ' · 注意：专科批官方统一只用 5:5 算法' : '';
    body.innerHTML =
      '<div class="algo-grid" style="margin-bottom:8px">' +
        '<button type="button" class="algo-opt' + (c.algo === '3:7' ? ' active' : '') + '" data-calalgo="3:7">' +
          '<div class="algo-ratio">文化 3 : 专业 7</div><div class="algo-formula">文化×0.3 + 专业×3.5</div><div class="algo-sub">本科办法②</div>' +
        '</button>' +
        '<button type="button" class="algo-opt' + (c.algo === '5:5' ? ' active' : '') + '" data-calalgo="5:5">' +
          '<div class="algo-ratio">文化 5 : 专业 5</div><div class="algo-formula">文化×0.5 + 专业×2.5</div><div class="algo-sub">本科默认 / 专科统一</div>' +
        '</button>' +
      '</div>' +
      '<div class="algo-chip-row">' +
        '<button type="button" class="algo-chip' + (c.algo === '7:3' ? ' active' : '') + '" data-calalgo="7:3">文化7:专业3</button>' +
        '<button type="button" class="algo-chip' + (c.algo === 'pro5' ? ' active' : '') + '" data-calalgo="pro5">文过专排（拼专业）</button>' +
        '<button type="button" class="algo-chip' + (c.algo === 'culture1' ? ' active' : '') + '" data-calalgo="culture1">专过文排（拼文化）</button>' +
      '</div>' +
      '<div class="d-callout d-info"><div class="d-ico">ƒ</div><div class="grow"><div class="d-title">' + esc(m.name) + ' · <span style="color:var(--accent-strong)">' + esc(m.formula) + '</span></div><div class="d-body">' + esc(m.tip) + '</div></div></div>' +
      (ui.role === 'student' ? '<div class="btn-bar" style="margin:0 0 10px"><button type="button" class="btn btn-sm btn-primary" id="calcFillSelfBtn">带入「我的档案」最新三项与文化成绩</button></div>' : '') +

      '<div class="card">' +
        '<div class="segmented" style="margin-bottom:10px">' +
          '<button type="button" class="' + (c.inputMode === 'items' ? 'active' : '') + '" data-cmode="items">三项成绩算专业分</button>' +
          '<button type="button" class="' + (c.inputMode === 'score' ? 'active' : '') + '" data-cmode="score">直接输入专业分</button>' +
        '</div>' +
        (c.inputMode === 'items'
          ? '<div class="row" style="margin-bottom:8px">' +
              '<div style="width:38%"><label class="field-label">评分性别</label><select id="calcGender"><option value="男"' + (c.gender === '男' ? ' selected' : '') + '>男</option><option value="女"' + (c.gender === '女' ? ' selected' : '') + '>女</option></select></div>' +
              '<div class="grow"><label class="field-label">从名单带入学生最新成绩</label><select id="calcStuSelect">' +
                '<option value="">选择学生自动带入…</option>' +
                db.students.map(s => '<option value="' + esc(s.id) + '"' + (c.sid === s.id ? ' selected' : '') + '>' + esc(s.name) + (s.group ? '（' + esc(s.group) + '）' : '') + '</option>').join('') +
              '</select></div>' +
            '</div>' +
            '<div class="col-3">' +
              '<div><label class="field-label">100米(秒)</label><input type="text" inputmode="decimal" id="calcS100" value="' + esc(c.s100) + '" placeholder="如 12.1"></div>' +
              '<div><label class="field-label">跳远(米)</label><input type="text" inputmode="decimal" id="calcJump" value="' + esc(c.jump) + '" placeholder="如 2.65"></div>' +
              '<div><label class="field-label">铅球(米)</label><input type="text" inputmode="decimal" id="calcShot" value="' + esc(c.shot) + '" placeholder="如 10.2"></div>' +
            '</div>'
          : '<label class="field-label">体育专业统考成绩（满分 150 分）</label><input type="text" inputmode="decimal" id="calcProScore" value="' + esc(c.proScore) + '" placeholder="直接输入专业总分，如 125">' +
            '<button type="button" class="btn btn-sm btn-light" id="calcPickFromItems" style="margin-top:8px">改用三项成绩自动算专业分</button>') +
        '<label class="field-label mt12">' + (c.algo === 'pro5' ? '高考文化总成绩（文过专排：文化过本科线即可）' : c.algo === 'culture1' ? '高考文化总成绩（专过文排：主要靠文化分排序）' : '高考文化总成绩（满分 750 分）') + '</label>' +
        '<input type="text" inputmode="decimal" id="calcCulture" value="' + esc(c.culture) + '" placeholder="输入文化总分，如 450">' +
        '<label class="checkbox-row mt8" style="align-items:flex-start">' +
          '<input type="checkbox" id="calcRoundPro"' + (c.roundPro ? ' checked' : '') + '>' +
          '<span>按省考试院规则取整：专业总分合成后四舍五入取整<br><span class="small">（官方统考通知的专业分为整数；日常估分也可关掉看精确小数）</span></span>' +
        '</label>' +
      '</div>' +

      '<div class="card" style="padding:12px">' +
        '<div class="row" style="margin-bottom:6px">' +
          '<div class="grow"><label class="field-label">省控线年份</label><select id="calcLineYear"><option value="2026"' + (c.lineYear === '2026' ? ' selected' : '') + '>2026 年</option><option value="2025"' + (c.lineYear === '2025' ? ' selected' : '') + '>2025 年</option></select></div>' +
          '<div class="grow"><label class="field-label">首选科目</label><select id="calcLineGroup"><option value="物理类"' + (c.lineGroup === '物理类' ? ' selected' : '') + '>物理类</option><option value="历史类"' + (c.lineGroup === '历史类' ? ' selected' : '') + '>历史类</option></select></div>' +
          '<div style="width:31%"><label class="field-label">批次</label><select id="calcBatch"><option value="本科"' + (c.batch === '本科' ? ' selected' : '') + '>本科</option><option value="专科"' + (c.batch === '专科' ? ' selected' : '') + '>专科</option></select></div>' +
        '</div>' +
        '<div class="small">' + esc(c.lineYear) + ' 年体育' + esc(c.batch) + '省控线（' + esc(c.lineGroup) + '）' + batchNote + '</div>' +
      '</div>' +

      '<div id="calcResultWrap"></div>' +

      '<div class="card">' +
        '<div class="card-title">参考院校 <span style="font-size:12px;font-weight:400;color:#737373">（全国库持续收录中）</span></div>' +
        '<div class="btn-bar" style="margin-bottom:10px">' +
          '<button type="button" class="btn btn-sm btn-primary" id="calcGoLibrary">进全国院校库（设目标/搜索）</button>' +
          '<button type="button" class="btn btn-sm btn-light" id="calcToggleRef">' + (c.refShowAll ? '只看当前算法' : '显示所有算法') + '</button>' +
        '</div>' +
        '<div id="calcRefList"></div>' +
      '</div>';

    $$('[data-calalgo]', body).forEach(b => b.onclick = () => { c.algo = b.dataset.calalgo; saveCalcState(); render(); });
    $$('[data-cmode]', body).forEach(b => b.onclick = () => { c.inputMode = b.dataset.cmode; saveCalcState(); render(); });

    const bindText = (id, key) => {
      const el = $('#' + id, body);
      if (!el) return;
      el.addEventListener('input', e => { c[key] = e.target.value; saveCalcState(); updateCalcResults(); });
    };
    bindText('calcS100', 's100');
    bindText('calcJump', 'jump');
    bindText('calcShot', 'shot');
    bindText('calcProScore', 'proScore');
    bindText('calcCulture', 'culture');

    const cg = $('#calcGender');
    if (cg) cg.onchange = e => { c.gender = e.target.value; saveCalcState(); updateCalcResults(); };
    const crp = $('#calcRoundPro');
    if (crp) crp.onchange = e => { c.roundPro = e.target.checked; saveCalcState(); updateCalcResults(); };
    const stuSel = $('#calcStuSelect');
    if (stuSel) stuSel.onchange = e => {
      const sid = e.target.value;
      c.sid = sid;
      if (sid) {
        const stu = getStudent(sid);
        const recs = db.scores.filter(r => r.studentId === sid).sort((a, b) => b.date.localeCompare(a.date));
        if (stu && (stu.gender === '男' || stu.gender === '女')) c.gender = stu.gender;
        if (recs.length) {
          const r = recs[0];
          c.s100 = r.s100 == null ? '' : String(r.s100);
          c.jump = r.jump == null ? '' : String(r.jump);
          c.shot = r.shot == null ? '' : String(r.shot);
          c.inputMode = 'items';
          saveCalcState(); render();
          toast('已带入 ' + stu.name + ' ' + r.date + ' 的成绩');
          return;
        } else {
          toast((stu ? stu.name : '该生') + ' 还没有成绩记录');
        }
      }
      saveCalcState();
    };
    const cFillSelf = $('#calcFillSelfBtn');
    if (cFillSelf) cFillSelf.onclick = () => {
      const ok = syncSelfToCalc(true);
      if (!ok) { toast('请先在「我的档案」录入三项和文化成绩'); return; }
      c.inputMode = 'items';
      saveCalcState(); render();
      toast('已带入我的最新成绩');
    };
    const cp = $('#calcPickFromItems');
    if (cp) cp.onclick = () => { c.inputMode = 'items'; saveCalcState(); render(); };

    $('#calcLineYear').onchange = e => { c.lineYear = e.target.value; saveCalcState(); render(); };
    $('#calcLineGroup').onchange = e => { c.lineGroup = e.target.value; saveCalcState(); render(); };
    $('#calcBatch').onchange = e => { c.batch = e.target.value; saveCalcState(); render(); };
    $('#calcToggleRef').onclick = () => { c.refShowAll = !c.refShowAll; saveCalcState(); render(); };
    $('#calcGoLibrary').onclick = () => { c.subTab = 'library'; saveCalcState(); render(); };

    updateCalcResults();
  }

  function calcCurrentNumbers() {
    const c = ui.calc;
    const cult = Scoring.toNum(c.culture);
    let proRaw = null, detailText = '', warnText = '';
    if (c.inputMode === 'items') {
      const s100n = Scoring.toNum(c.s100), jumpn = Scoring.toNum(c.jump), shotn = Scoring.toNum(c.shot);
      if (s100n !== null || jumpn !== null || shotn !== null) {
        const gender = c.gender === '女' ? '女' : '男';
        const sc = Scoring.calcAll(s100n, jumpn, shotn, gender);
        const parts = [];
        const vals = [['100米', s100n, sc.s100], ['跳远', jumpn, sc.jump], ['铅球', shotn, sc.shot]];
        let sum = 0, missing = 0;
        vals.forEach(v => {
          if (v[1] !== null) {
            parts.push(v[0] + ' ' + (v[2] === null ? 0 : Scoring.fmtScore(v[2])));
            sum += (v[2] || 0);
          } else missing++;
        });
        proRaw = Math.round(sum * 10) / 10;
        detailText = parts.join(' + ') + ' = ' + Scoring.fmtScore(proRaw) + ' 分';
        if (missing > 0) warnText = '提示：还有 ' + missing + ' 个项目未填，上面只是已填项目的得分相加（低于最低标准记 0 分）。';
      }
    } else {
      proRaw = Scoring.toNum(c.proScore);
    }
    const proUsed = proRaw === null ? null : (c.roundPro ? Math.round(proRaw) : Math.round(proRaw * 10) / 10);
    return { cult, proRaw, proUsed, detailText, warnText };
  }

  function updateCalcResults() {
    const wrap = $('#calcResultWrap');
    if (!wrap) return;
    const c = ui.calc;
    const { cult, proRaw, proUsed, detailText, warnText } = calcCurrentNumbers();
    const cValid = cult !== null && cult >= 0 && cult <= 750;
    const pValid = proUsed !== null && proUsed >= 0 && proUsed <= 150;
    const hasInputs = cult !== null || proRaw !== null;
    const m = ALGO_META[c.algo] || ALGO_META['3:7'];
    const { cutC, cutP } = cutoffFor(c.lineYear, c.lineGroup, c.batch);

    let html = '<div class="card calc-hero-card">';
    if (detailText) html += '<div class="small" style="margin-bottom:6px">专业单项得分：' + esc(detailText) + '</div>';
    if (proUsed !== null) {
      html += '<div class="small">计入投档的专业分：<b class="text-primary" style="font-size:16px">' + Scoring.fmtScore(proUsed) + ' 分</b>' + (c.roundPro && proRaw !== proUsed ? '（原始 ' + Scoring.fmtScore(proRaw) + ' 取整）' : '') + '</div>';
    }
    if (cult !== null && !cValid) html += '<div class="small text-amber mt8">文化成绩应在 0~750 分之间</div>';
    if (proUsed !== null && !pValid) html += '<div class="small text-amber mt8">专业成绩应在 0~150 分之间</div>';
    if (warnText) html += '<div class="small text-amber mt8">' + esc(warnText) + '</div>';

    if (cValid && pValid) {
      const mainScore = calcComposite(cult, proUsed, c.algo);
      let calcText = '';
      if (c.algo === '3:7') calcText = cult + '×0.3 + ' + Scoring.fmtScore(proUsed) + '×3.5';
      else if (c.algo === '5:5') calcText = cult + '×0.5 + ' + Scoring.fmtScore(proUsed) + '×2.5';
      else if (c.algo === '7:3') calcText = cult + '×0.7 + ' + Scoring.fmtScore(proUsed) + '×1.5';
      else if (c.algo === 'pro5') calcText = Scoring.fmtScore(proUsed) + '（专业分）× 5';
      else calcText = cult + '（文化分）× 1';
      html +=
        '<div class="calc-hero-label">' + esc(m.name) + ' 投档综合分（满分750）</div>' +
        '<div class="calc-hero-score" id="calcMainScore">' + mainScore.toFixed(1) + '</div>' +
        '<div class="small">计算过程：' + esc(calcText) + ' = ' + mainScore.toFixed(1) + ' 分</div>';

      // 5 种算法一览对比
      html += '<div class="algo-table mt12"><div class="algo-table-h"><span>5种官方算法对比</span><span>按你的成绩折算</span></div>';
      Object.keys(ALGO_META).forEach(k => {
        const am = ALGO_META[k];
        const val = calcComposite(cult, proUsed, k);
        const gateFail = (k === 'pro5' && cult < cutC) || (k === 'culture1' && proUsed < cutP);
        html += '<div class="algo-table-r' + (k === c.algo ? ' active' : '') + '">' +
          '<span>' + esc(am.name) + (k === c.algo ? '<span class="cur-dot">当前</span>' : '') + '</span>' +
          '<span class="' + (gateFail ? 'text-red bold' : 'bold') + '">' + (gateFail ? '未过另一科省线' : val.toFixed(1)) + '</span>' +
        '</div>';
      });
      html += '</div>';
    } else {
      html += '<div class="calc-hero-label">' + (hasInputs ? '继续补全文化成绩（或专业成绩）' : '输入成绩后自动计算综合分') + '</div>' +
        '<div class="calc-hero-score" style="color:#D4D4D4;font-size:38px">— —</div>' +
        '<p class="hint" style="margin-top:2px">文化满分 750、专业满分 150；文过专排/专过文排也要求另一门先过省控线。</p>';
    }

    html += '<div class="cutoff-box">' +
      '<div class="bold" style="font-size:13px;margin-bottom:5px">' + c.lineYear + ' 体育' + esc(c.batch) + '省控线（' + esc(c.lineGroup) + '）：文化 ≥ ' + cutC + ' · 专业 ≥ ' + cutP + '</div>';
    if (cValid && pValid) {
      const cOK = cult >= cutC, pOK = proUsed >= cutP;
      if (cOK && pOK) html += '<span class="cut-badge ok">文化、专业均已过' + esc(c.batch) + '线</span>';
      else {
        if (!cOK) html += '<span class="cut-badge bad">文化差 ' + Scoring.fmtScore(Math.round((cutC - cult) * 10) / 10) + ' 分未过线</span>';
        if (!pOK) html += '<span class="cut-badge bad">专业差 ' + Scoring.fmtScore(Math.round((cutP - proUsed) * 10) / 10) + ' 分未过线</span>';
      }
      if (c.algo === 'pro5' || c.algo === 'culture1') {
        html += '<div class="small" style="margin-top:5px">' + (c.algo === 'pro5' ? '文过专排：文化超过本科线的部分不再加分，但文化没过线一票否决！' : '专过文排：专业超过本科线的部分不再加分，但专业没过线不投档！') + '</div>';
      }
    } else {
      html += '<span class="small">填入文化和专业成绩后自动判断是否双过线</span>';
    }
    html += '</div></div>';

    wrap.innerHTML = html;

    const refWrap = $('#calcRefList');
    if (refWrap) {
      const pool = c.refShowAll ? SCHOOL_REF_DATA : SCHOOL_REF_DATA.filter(r => r.method === c.algo);
      const list = pool.slice(0, 12);
      refWrap.innerHTML = list.map(r => renderQuickRefItem(r, cValid && pValid ? { cult, proUsed, cutC, cutP } : null)).join('') +
        (pool.length > 12 ? '<p class="hint text-center">还有 ' + (pool.length - 12) + ' 条同算法院校线，点上方「进全国院校库」搜索查看全部。</p>' : '');
      $$('[data-settarget]', refWrap).forEach(b => b.onclick = () => setTargetFromSchool(b.dataset.settarget));
    }
  }

  function renderQuickRefItem(r, stu) {
    const m = ALGO_META[r.method];
    let cmpHtml = '';
    if (stu) {
      const my = calcComposite(stu.cult, stu.proUsed, r.method);
      const diff = Math.round((my - r.min) * 10) / 10;
      const passGate = stu.cult >= stu.cutC && stu.proUsed >= stu.cutP;
      if (!passGate) cmpHtml = '<div class="ref-cmp below">按该校算法你考 ' + my.toFixed(1) + ' 分，但你尚未双过省控线，需先过线再谈录取</div>';
      else cmpHtml = '<div class="ref-cmp ' + (diff >= 0 ? 'pass' : 'below') + '">按该校算法你考 <b>' + my.toFixed(1) + '</b> 分，比参考线 ' + (diff >= 0 ? '高 ' : '低 ') + '<b>' + Scoring.fmtScore(Math.abs(diff)) + '</b> 分</div>';
    }
    let extra = r.avg != null ? '平均分 ' + r.avg + (r.max != null ? ' · 最高 ' + r.max : '') : (r.plan ? '2025计划 ' + r.plan + ' 人' : '');
    if (r.method === 'pro5') extra = '文过专排：折合约专业 ' + (Math.round(r.min / 5 * 10) / 10) + ' 分，文化过本科线即可';
    if (r.method === 'culture1') extra = '专过文排：此分数为高考文化分，体育专业过线即可';
    return '<div class="ref-item">' +
      '<div class="row" style="justify-content:space-between;align-items:flex-start">' +
        '<div><div class="bold" style="font-size:14px">' + esc(r.school) + '</div>' +
          '<div class="small" style="margin-top:4px">' + methodBadge(r.method) + '<span class="tag ' + (r.track === '历史类' ? 'tag-female' : 'tag-male') + '">' + esc(r.track) + '</span></div>' +
          '<div class="small" style="margin-top:3px">' + esc(r.major) + ' · ' + (r.year || 2025) + '年</div></div>' +
        '<div class="text-right"><div class="bold text-primary" style="font-size:20px">' + r.min + '</div><div class="small">最低分</div></div>' +
      '</div>' +
      (extra ? '<div class="small" style="margin-top:4px">' + esc(extra) + '</div>' : '') +
      cmpHtml +
      '<div class="btn-bar" style="margin:8px 0 0"><button type="button" class="btn btn-sm btn-outline" data-settarget="' + esc(r.id) + '">设为目标院校并定计划</button></div>' +
    '</div>';
  }

  // ---------- 全国院校库子页 ----------
  function renderCalcLibrary(body) {
    const c = ui.calc;
    const meta = nationwideSchoolMeta();
    const provs = Array.from(new Set(allLibraryEntries().map(r => r.prov || '自选'))).sort((a, b) => a === '河南' ? -1 : b === '河南' ? 1 : a.localeCompare(b, 'zh'));
    body.innerHTML =
      '<div class="card">' +
        '<div class="btn-bar" style="margin-top:0">' +
          '<button type="button" class="btn btn-sm btn-primary" id="btnAddCustomSchool">＋添加全国任意大学分数线</button>' +
          '<button type="button" class="btn btn-sm btn-light" id="libResetFilter">清空筛选</button>' +
        '</div>' +
        '<label class="field-label mt8">搜索学校、专业或省份（支持拼音 / 首字母）</label>' +
        '<input type="text" id="libSearch" value="' + esc(c.libSearch) + '" placeholder="如：上海体育、shty、河南大学、hndx、体育教育">' +
        '<div class="row mt8" style="margin-bottom:8px">' +
          '<div style="width:29%"><label class="field-label">批次</label><select id="libBatch"><option value="all"' + (c.libBatch !== '本科' && c.libBatch !== '专科' ? ' selected' : '') + '>全部</option><option value="本科"' + (c.libBatch === '本科' ? ' selected' : '') + '>本科批</option><option value="专科"' + (c.libBatch === '专科' ? ' selected' : '') + '>专科批</option></select></div>' +
          '<div class="grow"><label class="field-label">省份</label><select id="libProv"><option value="all">全部省份</option>' + provs.map(p => '<option value="' + esc(p) + '"' + (c.libProv === p ? ' selected' : '') + '>' + esc(p) + '</option>').join('') + '</select></div>' +
          '<div class="grow"><label class="field-label">算法</label><select id="libAlgo"><option value="all">全部算法</option>' + Object.keys(ALGO_META).map(k => '<option value="' + k + '"' + (c.libAlgo === k ? ' selected' : '') + '>' + esc(ALGO_META[k].name) + '</option>').join('') + '</select></div>' +
        '</div>' +
        '<div style="margin-bottom:8px"><label class="field-label">首选科目</label><select id="libTrack">' +
            '<option value="self"' + (c.libTrack === 'self' ? ' selected' : '') + '>跟随我的科类(' + esc(c.lineGroup) + ')</option>' +
            '<option value="all"' + (c.libTrack === 'all' ? ' selected' : '') + '>全部科类</option>' +
            '<option value="历史类"' + (c.libTrack === '历史类' ? ' selected' : '') + '>历史类</option>' +
            '<option value="物理类"' + (c.libTrack === '物理类' ? ' selected' : '') + '>物理类</option>' +
          '</select></div>' +
        '<div class="chip-scroll">' +
          [['all', '全部'], ['line', '有投档线'], ['dir', '仅院校名录'], ['hn', '河南高校'], ['sports', '体育专业院校'], ['teacher', '师范/公费师范'], ['top', '985/211/双一流'], ['custom', '我添加的']].map(pair =>
            '<button type="button" class="chip-btn' + (c.libTag === pair[0] ? ' active' : '') + '" data-ltag="' + pair[0] + '">' + pair[1] + '</button>').join('') +
        '</div>' +
      '</div>' +
      '<div id="libListWrap"></div>' +
      '<div class="d-callout d-info" style="margin-top:4px"><div class="d-ico">i</div><div class="d-body"><b>全国院校库</b>：覆盖全国 31 个省级行政区、' + esc(meta.totalOrdinary || 2952) + ' 所普通高校名录（本科 / 专科）；其中 <b>' + SCHOOL_REF_DATA.length + ' 条</b>为 2025 年河南体育类官方首次投档 / 参考线（河南省内本科 32 所、专科 45 所，以及体育 / 师范等外省招生院校）。其余院校仅提供<b>院校名录</b>（学校、省份、城市、层次、985/211/双一流等标签），<b>不编造投档分</b>，可点卡片「补充该校分数线」自行录入。名录来源：' + esc(meta.source || '教育部全国高等学校名单') + '（' + esc(meta.via || 'cn-universities') + '）。投档线同校不同专业算法可能不同，报志愿请以当年章程复核。</div></div>';

    $('#btnAddCustomSchool', body).onclick = () => openCustomSchoolModal();
    $('#libResetFilter', body).onclick = () => {
      Object.assign(c, { libSearch: '', libAlgo: 'all', libProv: 'all', libTrack: 'self', libTag: 'all', libBatch: 'all', libLimit: 40 });
      saveCalcState(); render();
    };
    $('#libSearch', body).addEventListener('input', e => { c.libSearch = e.target.value; c.libLimit = 40; saveCalcState(); renderLibListOnly(); });
    $('#libProv', body).onchange = e => { c.libProv = e.target.value; c.libLimit = 40; saveCalcState(); renderLibListOnly(); };
    $('#libAlgo', body).onchange = e => { c.libAlgo = e.target.value; c.libLimit = 40; saveCalcState(); renderLibListOnly(); };
    $('#libTrack', body).onchange = e => { c.libTrack = e.target.value; c.libLimit = 40; saveCalcState(); renderLibListOnly(); };
    $('#libBatch', body).onchange = e => { c.libBatch = e.target.value; c.libLimit = 40; saveCalcState(); renderLibListOnly(); };
    $$('[data-ltag]', body).forEach(b => b.onclick = () => { c.libTag = b.dataset.ltag; c.libLimit = 40; saveCalcState(); render(); });

    renderLibListOnly();
  }

  function getFilteredSchools() {
    const c = ui.calc;
    const kw = (c.libSearch || '').trim().toLowerCase();
    const myTrack = c.libTrack === 'self' ? c.lineGroup : c.libTrack;
    return allLibraryEntries().filter(r => {
      if (kw) {
        const hay = (r.school || '') + ' ' + (r.major || '') + ' ' + (r.prov || '') + ' ' + (r.city || '') + ' ' + (r.tags || []).join(' ');
        if (!matchSearchText(hay, kw)) return false;
      }
      if (c.libBatch && c.libBatch !== 'all' && (r.batch || '本科') !== c.libBatch) return false;
      if (c.libProv !== 'all' && (r.prov || '') !== c.libProv) return false;
      if (c.libAlgo !== 'all' && r.method !== c.libAlgo) return false;
      if (myTrack && myTrack !== 'all' && r.track !== myTrack && r.track !== '通用') return false;
      if (c.libTag === 'line' && r.directory) return false;
      if (c.libTag === 'dir' && !r.directory) return false;
      if (c.libTag === 'hn' && r.prov !== '河南') return false;
      if (c.libTag === 'sports' && !(r.tags || []).some(t => t === '体育院校' || t === '体育专业院校') && r.school.indexOf('体育学院') < 0 && r.school.indexOf('体育大学') < 0 && r.school.indexOf('体育职业学院') < 0) return false;
      if (c.libTag === 'top' && !(r.tags || []).some(t => ['985', '211', '双一流'].includes(t))) return false;
      if (c.libTag === 'teacher' && !(r.tags || []).some(t => ['公费师范', '师范类'].includes(t)) && r.school.indexOf('师范') < 0) return false;
      if (c.libTag === 'custom' && !r.custom) return false;
      return true;
    });
  }

  function directorySchoolCardHTML(r) {
    const bBatch = r.batch || '本科';
    const tagsHtml = (r.tags || []).slice(0, 5).map(t => '<span class="mini-badge">' + esc(t) + '</span>').join('');
    const batchTagHtml = '<span class="d-badge ' + (bBatch === '专科' ? 'b-purple' : 'b-blue') + ' halo lib-batch-tag">' + bBatch + '批</span>';
    return '<div class="school-item lib-card-flag directory-card' + (bBatch === '专科' ? ' is-zk' : '') + '">' +
      '<div class="row" style="justify-content:space-between;align-items:flex-start">' +
        '<div class="grow"><div class="bold" style="font-size:15px;margin-bottom:6px">' + esc(r.school) + '</div>' +
          '<div class="small" style="display:flex;flex-wrap:wrap;gap:5px;align-items:center">' + batchTagHtml + '<span class="tag" style="background:#EDEDED;color:#444">院校名录</span></div>' +
        '</div>' +
        '<div class="text-right"><div class="small bold" style="color:#8A8A8A">暂无投档线</div><div class="small">可自助补充</div></div>' +
      '</div>' +
      '<div class="small" style="margin-top:5px">' + esc(r.prov || '') + (r.city ? ' · ' + esc(r.city) : '') + '</div>' +
      (tagsHtml ? '<div style="margin-top:5px">' + tagsHtml + '</div>' : '') +
      '<div class="small" style="margin-top:5px;color:#737373">教育部全国普通高等学校名单收录院校；暂无该校在河南体育类的专业与投档分数据，不编造分数。</div>' +
      '<div class="btn-bar" style="margin:9px 0 0">' +
        '<button type="button" class="btn btn-sm btn-light" data-libaddline="' + esc(r.id) + '">补充该校分数线</button>' +
      '</div>' +
    '</div>';
  }

  function renderLibListOnly() {
    const wrap = $('#libListWrap');
    if (!wrap) return;
    const c = ui.calc;
    const list = getFilteredSchools();
    const { cult, proUsed } = calcCurrentNumbers();
    const stu = (cult !== null && proUsed !== null && cult >= 0 && cult <= 750 && proUsed >= 0 && proUsed <= 150) ? { cult, proUsed } : null;

    if (!list.length) {
      wrap.innerHTML = '<div class="card">' + emptyState('没有找到匹配的院校', '换个关键词或筛选条件；全国普通高校名录已覆盖 31 个省级行政区，缺少投档线的学校可点上方「添加全国任意大学分数线」自行录入') + '</div>';
      return;
    }
    const lineCount = list.filter(r => !r.directory).length;
    const dirCount = list.length - lineCount;
    const limit = Math.max(40, Number(c.libLimit) || 40);
    const shown = list.slice(0, limit);
    wrap.innerHTML = '<div class="small" style="margin:0 2px 8px;color:#555555">共找到 <b>' + list.length + '</b> 条（有投档线数据 <b>' + lineCount + '</b> 条 · 全国院校名录 <b>' + dirCount + '</b> 所），已展示 ' + shown.length + ' 条' + (list.length > shown.length ? '，可继续加载或搜索缩小范围' : '') + '</div>' +
      shown.map(r => {
        if (r.directory) return directorySchoolCardHTML(r);
        const m = ALGO_META[r.method];
        const bBatch = r.batch || '本科';
        const tagsHtml = (r.tags || []).slice(0, 4).map(t => '<span class="mini-badge">' + esc(t) + '</span>').join('');
        let extra = '';
        if (r.method === 'pro5') extra = '文过专排：最低线 ≈ 专业 <b>' + (Math.round(r.min / 5 * 10) / 10) + ' 分</b>，文化过' + bBatch + '线即可';
        else if (r.method === 'culture1') extra = '专过文排：最低线就是<b>文化分</b>，体育专业过' + bBatch + '线即可';
        else if (r.avg != null) extra = '平均分 ' + r.avg + (r.max != null ? ' · 最高 ' + r.max : '');
        else if (r.plan) extra = '2025 年河南计划招生 ' + r.plan + ' 人' + (r.max != null ? ' · 最高 ' + r.max : '');
        else if (r.max != null) extra = '2025 最高分 ' + r.max;

        const batchTagHtml = '<span class="d-badge ' + (bBatch === '专科' ? 'b-purple' : 'b-blue') + ' halo lib-batch-tag">' + bBatch + '批</span>';
        return '<div class="school-item lib-card-flag' + (bBatch === '专科' ? ' is-zk' : '') + '">' +
          '<div class="row" style="justify-content:space-between;align-items:flex-start">' +
            '<div class="grow"><div class="bold" style="font-size:15px;margin-bottom:6px">' + esc(r.school) + '</div>' +
              '<div class="small" style="display:flex;flex-wrap:wrap;gap:5px;align-items:center">' + batchTagHtml + methodBadge(r.method) + '<span class="tag ' + (r.track === '历史类' ? 'tag-female' : 'tag-male') + '">' + esc(r.track) + '</span></div>' +
            '</div>' +
            '<div class="text-right"><div class="bold text-primary" style="font-size:22px;font-variant-numeric:tabular-nums">' + r.min + '</div><div class="small">' + esc(r.year || 2025) + '首次投档</div></div>' +
          '</div>' +
          '<div class="small" style="margin-top:4px">' + esc(r.prov || '自选') + ' · ' + esc(r.major) + (tagsHtml ? '<div style="margin-top:5px">' + tagsHtml + '</div>' : '') + '</div>' +
          (extra ? '<div class="small" style="margin-top:5px;color:#333333">' + extra + '</div>' : '') +
          '<div class="small" style="margin-top:3px;color:#737373">算法：' + esc(m.formula) + '</div>' +
          (stu ? (function () {
            const my = calcComposite(stu.cult, stu.proUsed, r.method);
            const diff = Math.round((my - r.min) * 10) / 10;
            const ct = cutoffFor(c.lineYear, r.track === '历史类' ? '历史类' : '物理类', bBatch);
            const gateOK = stu.cult >= ct.cutC && stu.proUsed >= ct.cutP;
            return !gateOK
              ? '<div class="ref-cmp below">按你的成绩（' + my.toFixed(1) + '）算，但你还没双过' + bBatch + '省控线（文化≥' + ct.cutC + ' / 专业≥' + ct.cutP + '），先确保文化、专业过线</div>'
              : '<div class="ref-cmp ' + (diff >= 0 ? 'pass' : 'below') + '">按该校算法你考 ' + my.toFixed(1) + ' 分，比这条线 ' + (diff >= 0 ? '高 ' : '低 ') + Scoring.fmtScore(Math.abs(diff)) + ' 分</div>';
          })() : '') +
          '<div class="btn-bar" style="margin:9px 0 0">' +
            '<button type="button" class="btn btn-sm btn-primary" data-libtarget="' + esc(r.id) + '">设为目标院校</button>' +
            '<button type="button" class="btn btn-sm btn-light" data-libquick="' + esc(r.id) + '">按此校算法算分</button>' +
            (r.custom ? '<button type="button" class="btn btn-sm btn-light text-red" data-libdel="' + esc(r.id) + '">删除</button>' : '') +
          '</div>' +
        '</div>';
      }).join('') +
      (list.length > shown.length ? '<div class="btn-bar" style="margin:10px 0 6px"><button type="button" class="btn btn-light btn-block" id="libLoadMore">加载更多（剩余 ' + (list.length - shown.length) + ' 条）</button></div>' : '');

    const moreBtn = $('#libLoadMore', wrap);
    if (moreBtn) moreBtn.onclick = () => { c.libLimit = limit + 40; saveCalcState(); renderLibListOnly(); };
    $$('[data-libtarget]', wrap).forEach(b => b.onclick = () => setTargetFromSchool(b.dataset.libtarget));
    $$('[data-libquick]', wrap).forEach(b => b.onclick = () => {
      const r = findSchoolRefById(b.dataset.libquick);
      if (!r) return;
      c.algo = r.method;
      if (r.track === '历史类' || r.track === '物理类') c.lineGroup = r.track;
      c.subTab = 'quick'; saveCalcState(); render();
      toast('已切换为「' + r.school + '」使用的 ' + ALGO_META[r.method].name + ' 算法');
    });
    $$('[data-libaddline]', wrap).forEach(b => b.onclick = () => {
      const r = allLibraryEntries().find(x => x.id === b.dataset.libaddline);
      if (!r) return;
      openCustomSchoolModal({ school: r.school, prov: r.prov, batch: r.batch || '本科' });
    });
    $$('[data-libdel]', wrap).forEach(b => b.onclick = () => {
      const r = findSchoolRefById(b.dataset.libdel);
      if (!r) return;
      confirmBox('删除自定义院校', '确定删除「' + r.school + '（' + r.track + '）」这条分数线吗？', '删除', true).then(ok => {
        if (!ok) return;
        saveCustomSchools(loadCustomSchools().filter(x => x.id !== r.id));
        if (c.targetKey === r.id) c.targetKey = '';
        saveCalcState(); renderLibListOnly();
        toast('已删除');
      });
    });
  }

  function openCustomSchoolModal(prefill) {
    prefill = prefill || {};
    const preBatch = prefill.batch === '专科' ? '专科' : '本科';
    const bodyHtml =
      '<label class="field-label">学校名称（全国任意大学均可）</label><input type="text" id="csSchool" placeholder="如：北京体育大学 / 浙江师范大学" value="' + esc(prefill.school || '') + '">' +
      '<div class="row mt8"><div class="grow"><label class="field-label">招生专业</label><input type="text" id="csMajor" value="体育教育"></div>' +
        '<div style="width:36%"><label class="field-label">省份</label><input type="text" id="csProv" placeholder="如：北京" value="' + esc(prefill.prov || '') + '"></div></div>' +
      '<div class="row mt8">' +
        '<div class="grow"><label class="field-label">批次</label><select id="csBatch"><option value="本科"' + (preBatch === '本科' ? ' selected' : '') + '>本科批</option><option value="专科"' + (preBatch === '专科' ? ' selected' : '') + '>专科批</option></select></div>' +
        '<div class="grow"><label class="field-label">首选科目</label><select id="csTrack"><option value="物理类">物理类</option><option value="历史类">历史类</option><option value="通用">不分历史/物理</option></select></div>' +
        '<div class="grow"><label class="field-label">录取算法</label><select id="csMethod">' + Object.keys(ALGO_META).map(k => '<option value="' + k + '">' + ALGO_META[k].name + '（' + ALGO_META[k].formula.split('（')[0] + '）</option>').join('') + '</select></div>' +
      '</div>' +
      '<label class="field-label mt8" id="csMinLabel">最低参考分 / 目标分</label>' +
      '<input type="text" inputmode="decimal" id="csMin" placeholder="输入分数">' +
      '<div id="csMinHelp" class="hint" style="margin-top:6px"></div>' +
      '<div class="row mt8" id="csProHelperRow" style="display:none;align-items:flex-end">' +
        '<div class="grow"><label class="field-label">快捷换算：填目标专业分自动×5</label><input type="text" inputmode="decimal" id="csProVal" placeholder="如专业 138 分"></div>' +
        '<button type="button" class="btn btn-sm btn-light" id="csProCalc" style="margin-bottom:2px">填入</button>' +
      '</div>' +
      '<div class="modal-actions"><button class="btn btn-light" id="csCancel">取消</button><button class="btn btn-primary" id="csSave">保存到院校库</button></div>';

    const box = openModal('添加全国大学分数线', bodyHtml, { lockMask: true });
    const mSel = $('#csMethod', box), minIn = $('#csMin', box);
    const refreshHelp = () => {
      const m = mSel.value;
      const lbl = $('#csMinLabel', box), help = $('#csMinHelp', box);
      if (m === 'pro5') { lbl.textContent = '参考/目标投档分（= 专业分 × 5，满分 750）'; minIn.placeholder = '如 650（也可下方直接输专业分换算）'; $('#csProHelperRow', box).style.display = 'flex'; }
      else if (m === 'culture1') { lbl.textContent = '参考/目标文化分（满分 750）'; minIn.placeholder = '如 520'; $('#csProHelperRow', box).style.display = 'none'; help.textContent = '专过文排：此分数就是文化分，专业达到省控线即可。'; return; }
      else { lbl.textContent = '参考/目标综合分（满分 750）'; minIn.placeholder = '如 560'; $('#csProHelperRow', box).style.display = 'none'; }
      help.textContent = '当前算法：' + ALGO_META[m].formula + '。查不到精确分也可以填你的理想目标分。';
    };
    mSel.onchange = refreshHelp; refreshHelp();
    $('#csProCalc', box).onclick = () => {
      const p = Scoring.toNum($('#csProVal', box).value);
      if (p === null || p < 0 || p > 150) { toast('专业分应在 0~150 之间'); return; }
      minIn.value = String(Math.round(p * 5 * 10) / 10);
      toast('已填入综合分 ' + minIn.value);
    };
    $('#csCancel', box).onclick = closeModal;
    $('#csSave', box).onclick = () => {
      const school = ($('#csSchool', box).value || '').trim();
      const major = ($('#csMajor', box).value || '').trim() || '体育教育';
      const prov = ($('#csProv', box).value || '').trim() || '自选';
      const track = $('#csTrack', box).value;
      const method = mSel.value;
      const batch = $('#csBatch', box).value || '本科';
      const min = Scoring.toNum(minIn.value);
      if (!school) { toast('请填写学校名称'); $('#csSchool', box).focus(); return; }
      if (min === null || min <= 0) { toast('请填写有效的分数线分数'); minIn.focus(); return; }
      if (method !== 'culture1' && min > 750) { toast('综合分按 750 满分折算，不能超过 750；若填的是专业分请用下方换算'); return; }
      if (method === 'pro5' && min > 750) { toast('分数超出上限'); return; }
      const list = loadCustomSchools();
      const item = { id: 'c_' + uid(), school, major, prov, track, method, min: Math.round(min * 10) / 10, year: 2025, batch, custom: true, tags: ['自定义'] };
      list.unshift(item);
      saveCustomSchools(list);
      Object.assign(ui.calc, { libSearch: school, libAlgo: 'all', libProv: 'all', libTrack: 'all', libTag: 'all', libBatch: 'all', subTab: 'library' });
      saveCalcState();
      closeModal();
      render();
      toast('已添加「' + school + '」，点击卡片即可设为目标');
    };
  }

  function setTargetFromSchool(id) {
    const r = findSchoolRefById(id);
    if (!r) return;
    ui.calc.targetKey = r.id;
    ui.calc.targetSchool = r.school;
    if (r.track === '历史类' || r.track === '物理类') ui.calc.targetTrack = r.track;
    ui.calc.subTab = 'target';
    saveCalcState();
    render();
    window.scrollTo(0, 0);
    toast('已设为目标：' + r.school + '，提分方案已生成');
  }

  // ---------- 目标院校与科学提分计划子页 ----------
  function resolveTargetRef() {
    const c = ui.calc;
    if (c.targetKey === '__manual__') return null;
    let r = findSchoolRefById(c.targetKey);
    if (!r && c.targetSchool) {
      r = allSchoolRefs().find(x => x.school === c.targetSchool && x.track === c.targetTrack) ||
          allSchoolRefs().find(x => x.school === c.targetSchool) || null;
      if (r) c.targetKey = r.id;
    }
    if (!r) {
      r = allSchoolRefs().find(x => x.track === c.targetTrack && x.school === '郑州大学') ||
          allSchoolRefs().find(x => x.track === c.targetTrack) || allSchoolRefs()[0] || null;
      c.targetKey = r ? r.id : '__manual__';
    }
    return r;
  }

  function renderCalcTarget(body) {
    const c = ui.calc;
    const ref = resolveTargetRef();
    const isManual = !ref;
    const allRefs = allSchoolRefs();

    // 按类型分组的 option，原生选择器更好找
    const groups = [
      { label: '河南省内本科高校（32 所）', filter: r => !r.custom && r.prov === '河南' && (r.batch || '本科') === '本科' },
      { label: '河南省内专科院校（统一 5:5）', filter: r => !r.custom && r.prov === '河南' && r.batch === '专科' },
      { label: '体育专业院校（外省本科）', filter: r => !r.custom && r.prov !== '河南' && (r.tags || []).includes('体育院校') },
      { label: '师范类院校（外省本科/公费师范）', filter: r => !r.custom && r.prov !== '河南' && !(r.tags || []).includes('体育院校') },
      { label: '我添加的大学分数线', filter: r => !!r.custom }
    ];
    let optHtml = '';
    groups.forEach(g => {
      const list = allRefs.filter(g.filter);
      if (!list.length) return;
      optHtml += '<optgroup label="' + esc(g.label) + '">' + list.map(r =>
        '<option value="' + esc(r.id) + '"' + (c.targetKey === r.id ? ' selected' : '') + '>' +
        ((r.batch || '本科') === '专科' ? '【专科批】' : '') + esc(r.school) + '｜' + esc(r.major) + '｜' + esc(r.track) + '｜' + ALGO_META[r.method].short + ' ' + r.min +
        '</option>').join('') + '</optgroup>';
    });
    optHtml += '<option value="__manual__"' + (isManual ? ' selected' : '') + '>手动设定目标分数（不限定学校）</option>';

    body.innerHTML =
      '<div class="card">' +
        '<div class="card-title">我的目标院校 / 目标分</div>' +
        '<select id="targetSelect">' + optHtml + '</select>' +
        (isManual
          ? '<div class="row mt8">' +
              '<div class="grow"><label class="field-label">目标名称备注</label><input type="text" id="tManualName" value="' + esc(c.targetManualName) + '" placeholder="如：省属重点师范"></div>' +
              '<div class="grow"><label class="field-label">算法</label><select id="tManualAlgo">' + Object.keys(ALGO_META).map(k => '<option value="' + k + '"' + (c.targetManualAlgo === k ? ' selected' : '') + '>' + ALGO_META[k].name + '</option>').join('') + '</select></div>' +
              '<div style="width:28%"><label class="field-label">目标综合分</label><input type="text" inputmode="decimal" id="tManualScore" value="' + esc(c.targetManualScore) + '" placeholder="如 560"></div>' +
            '</div>' +
            '<div class="row" style="margin-top:8px"><div style="width:45%"><label class="field-label">参照批次省控线</label><select id="tManualBatch"><option value="本科"' + (c.targetManualBatch !== '专科' ? ' selected' : '') + '>本科线</option><option value="专科"' + (c.targetManualBatch === '专科' ? ' selected' : '') + '>专科线</option></select></div></div>'
          : '') +
        '<div id="targetBannerWrap"></div>' +
        (isManual ? '' :
          '<label class="field-label">安全余量（在去年最低投档分基础上多定几分，更保险）</label>' +
          '<div class="chip-row-wrap" style="margin-top:2px">' +
            [[0, '压线(0)'], [5, '稳一点 +5'], [10, '有把握 +10'], [15, '冲更高 +15']].map(pair =>
              '<button type="button" class="chip-btn' + (Number(c.targetBuffer) === pair[0] ? ' active' : '') + '" data-tbuf="' + pair[0] + '">' + pair[1] + '</button>').join('') +
            '<div style="display:flex;align-items:center;gap:4px"><input type="text" inputmode="decimal" id="tBufInput" style="width:62px;padding:5px 6px" value="' + esc(c.targetBuffer) + '"><span class="small">分</span></div>' +
          '</div>') +
      '</div>' +

      '<div class="card">' +
        '<div class="card-title">我现在的成绩（改数字自动重算计划）</div>' +
        '<div class="row" style="margin-bottom:8px">' +
          '<div style="width:34%"><label class="field-label">性别</label><select id="tGender"><option value="男"' + (c.targetGender === '男' ? ' selected' : '') + '>男</option><option value="女"' + (c.targetGender === '女' ? ' selected' : '') + '>女</option></select></div>' +
          '<div class="grow"><label class="field-label">从学生名单带入最新成绩</label><select id="tStuSelect">' +
            '<option value="">选择学生自动带入…</option>' +
            db.students.map(s => '<option value="' + esc(s.id) + '">' + esc(s.name) + (s.group ? '（' + esc(s.group) + '）' : '') + '</option>').join('') +
          '</select></div>' +
        '</div>' +
        '<div class="col-3">' +
          '<div><label class="field-label">100米(秒)</label><input type="text" inputmode="decimal" id="tS100" value="' + esc(c.targetS100) + '" placeholder="如 12.1"></div>' +
          '<div><label class="field-label">跳远(米)</label><input type="text" inputmode="decimal" id="tJump" value="' + esc(c.targetJump) + '" placeholder="如 2.65"></div>' +
          '<div><label class="field-label">铅球(米)</label><input type="text" inputmode="decimal" id="tShot" value="' + esc(c.targetShot) + '" placeholder="如 10.2"></div>' +
        '</div>' +
        '<div class="row mt8">' +
          '<div class="grow"><label class="field-label">当前高考/模考文化分</label><input type="text" inputmode="decimal" id="tCult" value="' + esc(c.targetCult) + '" placeholder="如 420"></div>' +
          '<div style="width:32%"><label class="field-label">我的科类</label><select id="tTrack"><option value="物理类"' + (c.targetTrack === '物理类' ? ' selected' : '') + '>物理类</option><option value="历史类"' + (c.targetTrack === '历史类' ? ' selected' : '') + '>历史类</option></select></div>' +
          '<div style="width:26%"><label class="field-label">省控线</label><select id="tLineYear"><option value="2026"' + (c.targetLineYear === '2026' ? ' selected' : '') + '>2026</option><option value="2025"' + (c.targetLineYear === '2025' ? ' selected' : '') + '>2025</option></select></div>' +
        '</div>' +
        '<div class="btn-bar" style="margin:8px 0 0"><button type="button" class="btn btn-sm btn-light" id="tSyncQuick">同步「快速算分」已输入的成绩</button></div>' +
      '</div>' +

      '<div id="targetDynamicWrap"></div>';

    $('#targetSelect', body).onchange = e => {
      c.targetKey = e.target.value;
      const rr0 = c.targetKey === '__manual__' ? null : findSchoolRefById(c.targetKey);
      if (rr0) c.targetSchool = rr0.school;
      const r = resolveTargetRef();
      if (r && (r.track === '历史类' || r.track === '物理类')) c.targetTrack = r.track;
      saveCalcState(); render();
    };
    if (isManual) {
      $('#tManualName', body).addEventListener('input', e => { c.targetManualName = e.target.value; saveCalcState(); updateTargetDynamic(); });
      $('#tManualAlgo', body).onchange = e => { c.targetManualAlgo = e.target.value; saveCalcState(); render(); };
      $('#tManualBatch', body).onchange = e => { c.targetManualBatch = e.target.value; saveCalcState(); updateTargetDynamic(); };
      $('#tManualScore', body).addEventListener('input', e => { c.targetManualScore = e.target.value; saveCalcState(); updateTargetDynamic(); });
    }
    $$('[data-tbuf]', body).forEach(b => b.onclick = () => { c.targetBuffer = Number(b.dataset.tbuf); saveCalcState(); render(); });
    const bufIn = $('#tBufInput', body);
    if (bufIn) bufIn.addEventListener('input', e => { const n = Scoring.toNum(e.target.value); c.targetBuffer = n === null ? 0 : n; saveCalcState(); updateTargetDynamic(); });

    const bindT = (id, key) => {
      $('#' + id, body).addEventListener('input', e => { c[key] = e.target.value; saveCalcState(); updateTargetDynamic(); });
    };
    bindT('tS100', 'targetS100'); bindT('tJump', 'targetJump'); bindT('tShot', 'targetShot'); bindT('tCult', 'targetCult');
    $('#tGender', body).onchange = e => { c.targetGender = e.target.value; saveCalcState(); updateTargetDynamic(); };
    $('#tTrack', body).onchange = e => { c.targetTrack = e.target.value; saveCalcState(); updateTargetDynamic(); };
    $('#tLineYear', body).onchange = e => { c.targetLineYear = e.target.value; saveCalcState(); updateTargetDynamic(); };

    $('#tStuSelect', body).onchange = e => {
      const sid = e.target.value;
      if (!sid) return;
      const stu = getStudent(sid);
      const recs = db.scores.filter(r => r.studentId === sid).sort((a, b) => b.date.localeCompare(a.date));
      if (stu && (stu.gender === '男' || stu.gender === '女')) c.targetGender = stu.gender;
      if (recs.length) {
        const r = recs[0];
        c.targetS100 = r.s100 == null ? '' : String(r.s100);
        c.targetJump = r.jump == null ? '' : String(r.jump);
        c.targetShot = r.shot == null ? '' : String(r.shot);
        saveCalcState(); render();
        toast('已带入 ' + stu.name + ' ' + r.date + ' 的三项成绩');
      } else toast((stu ? stu.name : '该生') + ' 还没有成绩记录');
    };
    $('#tSyncQuick', body).onclick = () => {
      c.targetS100 = c.s100; c.targetJump = c.jump; c.targetShot = c.shot;
      c.targetCult = c.culture; c.targetGender = c.gender;
      saveCalcState(); render();
      toast('已同步快速算分页的成绩');
    };

    updateTargetDynamic();
  }

  // 根据评分表建立各项目“分数档 -> 临界成绩”查找表
  let THRESH_CACHE = null;
  function getThreshMap() {
    if (THRESH_CACHE) return THRESH_CACHE;
    const col = { 's100_男': 1, 's100_女': 2, 'shot_男': 3, 'shot_女': 4, 'jump_男': 5, 'jump_女': 6 };
    THRESH_CACHE = {};
    Object.keys(col).forEach(k => {
      THRESH_CACHE[k] = { span: 1, byScore: {} };
      (window.SCORING_DATA || []).forEach(row => {
        const s = Number(row[0]);
        THRESH_CACHE[k].byScore[s] = Number(row[col[k]]);
      });
      const t1 = THRESH_CACHE[k].byScore[1], t50 = THRESH_CACHE[k].byScore[50];
      THRESH_CACHE[k].span = Math.abs(t50 - t1) || 1;
    });
    return THRESH_CACHE;
  }

  // 科学拆解：把需要增加的专业单项分总和，按边际提分性价比分配到三项，输出具体秒/米目标
  function allocateThreeItems(r1, r2, r3, gender, targetProInt) {
    const g = gender === '女' ? '女' : '男';
    const T = getThreshMap();
    const defs = [
      { key: 's100', kind: 's100', name: '100米' },
      { key: 'jump', kind: 'jump', name: '立定跳远' },
      { key: 'shot', kind: 'shot', name: '原地推铅球' }
    ];
    const raws = [r1, r2, r3];
    const items = defs.map((d, i) => {
      const raw = raws[i];
      const curS = Scoring.itemScore(d.kind, raw, g) || 0;
      const map = T[d.kind + '_' + g];
      return Object.assign({}, d, { raw, curS, allocS: curS, simRaw: raw, targetRaw: raw, span: map.span, thresh: map.byScore, gain: 0 });
    });
    const sumCur = items.reduce((a, b) => a + b.curS, 0);
    const needSum = Math.max(sumCur, Number(targetProInt) || 0);
    const costOfNext = (it) => {
      if (it.allocS >= 50) return Infinity;
      const nextS = it.allocS < 1 ? 1 : Math.round((it.allocS + 0.5) * 10) / 10;
      const nextRaw = it.thresh[nextS];
      const stepDelta = it.kind === 's100' ? (it.simRaw - nextRaw) : (nextRaw - it.simRaw);
      const safeDelta = Math.max(0.0005, stepDelta);
      // 归一化步幅成本 × 接近满分难度加成 × 略优先补短板倾向
      return (safeDelta / it.span) * (1 + Math.max(0, it.allocS - 38) * 0.08) * (0.88 + (it.allocS / 50) * 0.24);
    };
    let guard = 0, sumAlloc = sumCur;
    while (sumAlloc < needSum - 1e-6 && guard++ < 400) {
      let best = null, bestCost = Infinity;
      items.forEach(it => {
        const cst = costOfNext(it);
        if (cst < bestCost) { bestCost = cst; best = it; }
      });
      if (!best || !isFinite(bestCost)) break; // 三项都已满分
      const nextS = best.allocS < 1 ? 1 : Math.round((best.allocS + 0.5) * 10) / 10;
      best.allocS = nextS;
      best.targetRaw = best.thresh[nextS];
      best.simRaw = best.targetRaw;
      sumAlloc = items.reduce((a, b) => a + b.allocS, 0);
    }

    const gains = items.map(it => it.allocS - it.curS);
    const maxGain = Math.max.apply(null, gains);
    items.forEach((it, i) => {
      it.gain = gains[i];
      // 目标原始成绩不超过现有水平（保持项不强迫退步）
      it.displayRaw = it.gain > 0 ? it.targetRaw : it.raw;
      it.realScore = Scoring.itemScore(it.kind, it.displayRaw, g) || 0;
      if (it.gain <= 0.001) {
        it.role = '保持项';
        it.roleCls = 'role-keep';
        it.reason = '当前 ' + Scoring.fmtScore(it.curS) + ' 分再往上提的性价比相对较低，本阶段保持不掉分即可，把时间省给重点提分项。';
      } else {
        it.reason = '距 50 分满分还有 ' + Scoring.fmtScore(50 - it.curS) + ' 分空间，本计划承担 +' + Scoring.fmtScore(it.gain) + ' 分（成绩' + fmtImproveRaw(it.kind, it.raw, it.displayRaw).replace('保持现有成绩', '不变') + '）。';
      }
    });
    const ranked = items.slice().sort((a, b) => b.gain - a.gain);
    const minorThreshold = Math.max(2, maxGain * 0.4);
    items.forEach(it => {
      if (it.gain <= 0.001) return; // 已是保持项
      if (it === ranked[0]) {
        it.role = maxGain >= 3 ? '主攻提分项' : '重点提分项'; it.roleCls = 'role-main';
      } else if (it.gain >= minorThreshold) {
        it.role = '协同提分项'; it.roleCls = 'role-sub';
        it.reason = '与主攻项配合分担缺口压力：' + it.reason;
      } else {
        it.role = '少量微调'; it.roleCls = 'role-keep';
        it.reason = '主攻项之外只需少量补一点分担总缺口：' + it.reason;
      }
    });
    const finalSum = Math.round(items.reduce((a, b) => a + b.realScore, 0) * 10) / 10;
    const finalProInt = Math.round(finalSum);
    return { items, curSum: sumCur, targetProInt, finalSum, finalProInt, reachedFloor: finalProInt >= targetProInt - 1e-6 };
  }

  function computeTargetAnalysis() {
    const c = ui.calc;
    const ref = c.targetKey === '__manual__' ? null : resolveTargetRef();
    const method = ref ? ref.method : c.targetManualAlgo;
    const am = ALGO_META[method] || ALGO_META['5:5'];
    const buffer = ref ? (Scoring.toNum(c.targetBuffer) || 0) : 0;
    const baseRefMin = ref ? ref.min : Scoring.toNum(c.targetManualScore);
    const targetScore = baseRefMin === null ? null : Math.round((baseRefMin + buffer) * 10) / 10;
    const track = (c.targetTrack === '历史类') ? '历史类' : '物理类';
    const batch = ref ? (ref.batch || '本科') : (c.targetManualBatch || '本科');
    const { cutC, cutP } = cutoffFor(c.targetLineYear, track, batch);

    const cult = Scoring.toNum(c.targetCult);
    const r1 = Scoring.toNum(c.targetS100), r2 = Scoring.toNum(c.targetJump), r3 = Scoring.toNum(c.targetShot);
    const ready = cult !== null && cult >= 0 && cult <= 750 && r1 !== null && r1 > 0 && r2 !== null && r2 > 0 && r3 !== null && r3 > 0 && targetScore !== null;

    const out = {
      ready, ref, method, algoMeta: am, targetScore, baseRefMin, buffer, track, batch, cutC, cutP, cult, raws: [r1, r2, r3]
    };
    if (!ready) return out;

    const sc = Scoring.calcAll(r1, r2, r3, c.targetGender);
    const curProRaw = sc.total || 0;
    const curProInt = Math.round(curProRaw);
    const curComp = calcComposite(cult, curProInt, method);
    out.curProRaw = curProRaw; out.curProInt = curProInt; out.curComp = curComp;
    out.cGateShort = Math.max(0, Math.ceil(cutC - cult));
    out.pGateShort = Math.max(0, cutP - curProInt);

    // 精确整数求解目标 (C_target, P_target)：使文化、专业均过线，且 calcComposite >= targetScore
    const needCForLine = Math.ceil(cutC) - cult;
    const minCStart = Math.max(Math.ceil(cutC), Math.ceil(cult));
    const minPStart = Math.max(cutP, curProInt);
    const alreadyGateOK = cult >= cutC && curProInt >= cutP;
    const reached = alreadyGateOK && curComp >= targetScore;
    out.reached = reached;

    let C_target = minCStart, P_target = minPStart, overCapWarn = '';
    if (method === 'pro5') {
      C_target = reached ? Math.round(cult) : minCStart;
      P_target = reached ? Math.max(cutP, curProInt) : solveMinP(C_target, minPStart, targetScore, method);
    } else if (method === 'culture1') {
      const pFloor = Math.max(cutP, curProInt);
      P_target = reached ? curProInt : pFloor;
      if (reached) C_target = Math.max(cutC, Math.round(cult));
      else C_target = solveMinC(P_target, minCStart, targetScore, method);
    } else {
      const gap = targetScore - curComp;
      const sharesBal = { '3:7': 0.30, '5:5': 0.40, '7:3': 0.65 };
      const cShare = c.targetStrategy === 'culture' ? 0.70 : c.targetStrategy === 'pro' ? 0.15 : (sharesBal[method] || 0.4);
      out.cShare = cShare;
      if (reached) {
        C_target = Math.max(cutC, Math.round(cult));
        P_target = Math.max(cutP, curProInt);
      } else {
        const cDelta = Math.max(needCForLine, Math.round(gap * cShare / am.wC), 0);
        C_target = Math.min(750, Math.ceil(cult) + cDelta);
        P_target = solveMinP(C_target, minPStart, targetScore, method);
        if (P_target > 150) {
          P_target = 150;
          C_target = solveMinC(150, C_target, targetScore, method);
          if (C_target <= 750) overCapWarn = '按当前分配比例专业分已需顶到满分 150 仍不够，已自动把剩余缺口转给文化课补齐（若文化压力太大，可降低安全余量或选略低一档的学校做保底）。';
          else overCapWarn = '当前目标分（' + targetScore + '）非常高，即使文化接近满分 + 专业满分也难以达到，建议降低安全余量或分阶段先冲保底院校。';
        }
      }
    }
    if (method === 'culture1' && C_target > 750) {
      overCapWarn = '专过文排下按目标分推算文化需超过 750 满分，请检查目标分是否填错（应填文化分如 520，不是综合加权分）。';
    }
    if (C_target > 750) C_target = 750;
    out.C_target = C_target; out.P_target = P_target; out.overCapWarn = overCapWarn;
    out.dC = Math.max(0, Math.round((C_target - cult) * 10) / 10);
    out.dP = Math.max(0, P_target - curProInt);
    // 计算三项实际分配到后的最终综合分（用取整后专业分 P）
    out.predComp = calcComposite(C_target, P_target, method);
    out.alloc = allocateThreeItems(r1, r2, r3, c.targetGender, out.P_target);
    return out;
  }

  function solveMinP(cC, pStart, target, method) {
    for (let p = pStart; p <= 150; p++) {
      if (calcComposite(cC, p, method) >= target - 1e-9) return p;
    }
    return 151;
  }
  function solveMinC(cP, cStart, target, method) {
    for (let c = Math.max(0, Math.ceil(cStart)); c <= 750; c++) {
      if (calcComposite(c, cP, method) >= target - 1e-9) return c;
    }
    return 751;
  }

  const EVENT_TRAIN_TIPS = {
    s100: [
      '每周 2~3 次速度课（间隔 48 小时以上恢复）：30m 起跑加速 ×6（听口令/发令枪反应）、60m 行进间加速跑 ×4（前 20m 低重心加速）、120~150m 速度耐力 ×2。',
      '专项力量每周 2 次：半蹲跳/负重弓步走 4×8、俯卧快速摆臂 3×20 秒、高抬腿冲刺 30m×4，提升步频与蹬地力量。'
    ],
    jump: [
      '每周 3 次跳跃课：立定跳远完整技术测试练习 10~12 次（每次都测距记录，录像看摆臂与蹬伸同步）、收腹举腿跳 4×10、跨步跳+单足跳组合各 3×30m。',
      '落地细节纠偏：强调脚跟先着地后迅速屈膝前送髋部，避免屁股后坐丢成绩（这一细节常常能白捡 3~5 厘米）。'
    ],
    shot: [
      '每周 2~3 次投掷课：原地推铅球完整练习 15~20 次（用轻球找“蹬转推拨”加速感与标准球交替），出手角度瞄准 38°~42°，严禁屈腕用手指蛮推或低于水平线出手。',
      '爆发力力量每周 2 次：杠铃卧推或坐姿推肩 4×8、俯卧撑击掌 4×8、负重俄罗斯转体 3×20（练蹬地转髋传递到上肢的“鞭打”力量链）。'
    ]
  };

  function buildPhasePlan(A) {
    const c = ui.calc;
    const weeks = Number(c.targetWeeks) === 12 ? 12 : 8;
    const blocks = weeks === 8
      ? [
          { range: '第 1~2 周', name: '动作定型与基础储备', frac: 0.28 },
          { range: '第 3~4 周', name: '短板专项强化期', frac: 0.58 },
          { range: '第 5~6 周', name: '强度冲刺与模拟测试', frac: 0.84 },
          { range: '第 7~8 周', name: '全真模考与考前调整', frac: 1 }
        ]
      : [
          { range: '第 1~3 周', name: '动作定型与基础储备', frac: 0.28 },
          { range: '第 4~6 周', name: '短板专项强化期', frac: 0.58 },
          { range: '第 7~9 周', name: '强度冲刺与模拟测试', frac: 0.84 },
          { range: '第 10~12 周', name: '全真模考与考前调整', frac: 1 }
        ];

    const mains = A.alloc.items.filter(it => it.gain > 0).sort((a, b) => b.gain - a.gain);
    const focusNames = mains.length ? mains.slice(0, 2).map(it => it.name).join(' + ') : '三项保持';

    const phases = blocks.map((b, bi) => {
      const milestones = A.alloc.items.map(it => {
        const v = it.kind === 's100' ? (it.raw - (it.raw - it.displayRaw) * b.frac) : (it.raw + (it.displayRaw - it.raw) * b.frac);
        const rv = Math.round(v * 100) / 100;
        const ms = Scoring.itemScore(it.kind, rv, c.targetGender) || 0;
        return { name: it.name, rawText: fmtItemRaw(it.kind, rv), score: ms, role: it.role };
      });
      const mCult = Math.round(A.cult + (A.C_target - A.cult) * b.frac);
      const mDC = Math.max(0, mCult - Math.round(A.cult));
      let proAdvice = '';
      if (bi === 0) proAdvice = '以技术动作质量为第一优先，不盲目上大强度。建立三项训练记录本（每次最好成绩与平均成绩都记下），把上面的目标原始成绩贴在床头。重点打磨：' + focusNames + ' 的基本技术定型。';
      else if (bi === 1) proAdvice = '集中 60%~70% 的专业训练时间攻击「' + focusNames + '」短板项，其余项目维持性训练（每周 1~2 次防退化）。每个训练周期结束按模拟测试检验是否达到阶段验收线。';
      else if (bi === 2) proAdvice = '完全按省统考考试规则限时测试（按正式考试次数测：如 100 米只跑 1 次听枪、立定跳远和铅球按统考规定次数取最好），练稳定性、临场节奏与抗干扰能力。';
      else proAdvice = '训练总量下调约 25%~30%，保持强度、避免受伤生病（考前受伤是最大风险！）。安排 2 次完全模拟统考流程的全真测试，心态放松迎接考试。';

      let cultAdvice = '';
      if (bi === 0) cultAdvice = '跟紧学校一轮复习进度，不脱节！把课本公式、古诗文、英语高频词过完第一遍，建立错题本，每天挤出 60~90 分钟给文化课基础题。';
      else if (bi === 1) cultAdvice = '开始分专题突破（如数学三角函数/数列/立体几何基础大题、英语阅读理解细节题、语文文言实词），每周做 1 套限时小综合卷并对照答案复盘错题。';
      else if (bi === 2) cultAdvice = '每周至少 1 次严格按高考时间做文化套卷（或半套主科限时训练），训练做题顺序和时间分配，确保会做的题一分不丢，偏难题果断放弃。';
      else cultAdvice = '回归高考真题与错题本，不再做偏难怪新题。调整生物钟适应高考考试时段兴奋点，保证睡眠。';

      return { range: b.range, name: b.name, milestones, mCult, mDC, proAdvice, cultAdvice };
    });

    // 文化科目拆解（按 dC 整数分摊）
    const dcInt = Math.max(0, Math.round(A.C_target - Math.ceil(A.cult)));
    const firstSubj = A.track === '历史类' ? '历史' : '物理';
    const weights = [
      { subj: '语文', w: 0.18, tip: '古诗文默写必拿满分、文言文实词积累、作文准备 3~4 个体育/拼搏/青春类素材并练熟清晰的开头结尾结构。' },
      { subj: '数学', w: 0.22, tip: '体育生提分性价比之王：死磕选择填空前 12 题、大题前 3 题（数列/三角/立几）第一问基础分，每周重做错题。' },
      { subj: '外语', w: 0.22, tip: '每天早读/睡前 20 分钟背高频词、隔天 1 篇限时阅读；2027 年起河南高考外语听力正式计入总分，务必每天听 10~15 分钟听力保持耳感。' },
      { subj: firstSubj, w: 0.20, tip: '抓主干知识清单与基础中档题型（如物理受力分析/运动学、历史时间轴与材料概括），跟紧老师一轮二轮节奏。' },
      { subj: '再选两科合计', w: 0.18, tip: '化学/生物/政治/地理等再选科目采用等级赋分，关键是把排名往前挤！回归教材基础概念，减少低级失误即可大幅提排名。' }
    ];
    const rawVals = weights.map(w => dcInt * w.w);
    const ints = rawVals.map(v => Math.floor(v));
    let rem = dcInt - ints.reduce((a, b) => a + b, 0);
    const orderByRem = rawVals.map((v, i) => ({ i, r: v - Math.floor(v) })).sort((a, b) => b.r - a.r);
    for (let k = 0; k < rem; k++) ints[orderByRem[k % orderByRem.length].i] += 1;
    weights.forEach((w, i) => w.target = dcInt > 0 ? ints[i] : 0);

    // 重点项处方
    const prescriptions = mains.length ? mains.map(it => ({ name: it.name, tips: EVENT_TRAIN_TIPS[it.kind] })) : [];

    return { weeks, phases, weights, dcInt, prescriptions, focusNames };
  }

  function updateTargetDynamic() {
    const wrap = $('#targetDynamicWrap');
    if (!wrap) return;
    const A = computeTargetAnalysis();
    const c = ui.calc;

    // 顶部目标横幅
    const banner = $('#targetBannerWrap');
    if (banner) {
      const titleTxt = A.ref ? (A.ref.school + ' · ' + A.ref.major) : (c.targetManualName || '自定义目标');
      banner.innerHTML = '<div class="target-banner mt8">' +
        '<div class="bold" style="font-size:15px;color:#0A0A0A">' + esc(titleTxt) + '</div>' +
        '<div class="small" style="margin-top:5px;display:flex;flex-wrap:wrap;gap:5px;align-items:center"><span class="d-badge ' + (A.batch === '专科' ? 'b-purple' : 'b-blue') + ' halo">' + A.batch + '批</span>' + methodBadge(A.method) + '<span class="tag tag-male">' + esc(A.track) + '</span> <span style="margin-left:4px">' + esc(A.algoMeta.formula) + '</span></div>' +
        '<div class="target-score-line">' +
          (A.ref ? '<span class="small">' + esc(A.ref.year || 2025) + '最低线 ' + A.baseRefMin + ' + 安全余量 ' + A.buffer + ' = </span>' : '') +
          '<span class="bold text-primary" style="font-size:26px">目标 ' + (A.targetScore === null ? '—' : Scoring.fmtScore(A.targetScore)) + ' 分</span>' +
        '</div>' +
        (A.ref && A.ref.track !== '通用' && A.ref.track !== A.track ? '<div class="small text-amber" style="margin-top:4px">提示：这条参考线原为' + esc(A.ref.track) + '数据，与你当前选的「' + esc(A.track) + '」省控线科类不同。</div>' : '') +
      '</div>';
    }

    let html = '';
    if (!A.ready) {
      html += '<div class="card">' + emptyState('还差一点点信息', '把上方 100米、跳远、铅球和当前文化分填完整，马上为你生成三项提分目标与专属训练/文化计划') + '</div>';
      wrap.innerHTML = html;
      bindTargetDynamicEvents();
      return;
    }

    // 进度追踪（与上次保存起点比较）
    const baseComp = Scoring.toNum(c.targetBaseComp);
    const goalGapFromBase = baseComp !== null ? (A.targetScore - baseComp) : null;
    let progPct = 0;
    if (goalGapFromBase !== null && goalGapFromBase > 0) {
      progPct = Math.max(0, Math.min(100, (A.curComp - baseComp) / goalGapFromBase * 100));
    } else if (A.curComp >= A.targetScore) progPct = 100;

    html += '<div class="card">' +
      '<div class="card-title">目标差距与提升进度</div>' +
      '<div class="stat-3-row">' +
        '<div><div class="small">当前综合分</div><div class="bold" style="font-size:22px">' + A.curComp.toFixed(1) + '</div></div>' +
        '<div><div class="small">目标分</div><div class="bold text-primary" style="font-size:22px">' + A.targetScore.toFixed(1) + '</div></div>' +
        '<div><div class="small">综合分缺口</div><div class="bold" style="font-size:22px;color:' + (A.targetScore - A.curComp > 0 ? '#D97706' : 'var(--green)') + '">' + (A.targetScore - A.curComp > 0 ? '差 ' + (Math.round((A.targetScore - A.curComp) * 10) / 10) : '已超 ' + (Math.round((A.curComp - A.targetScore) * 10) / 10)) + '</div></div>' +
      '</div>';

    // 省控线双门槛提醒（文过专排/专过文排尤其重要）
    if (A.cGateShort > 0 || A.pGateShort > 0) {
      html += '<div class="d-callout d-danger" style="margin-top:10px"><div class="d-ico">!</div><div class="grow"><div class="d-title">未过' + A.batch + '省控线硬门槛</div><div class="d-body">' +
        (A.cGateShort > 0 ? '<div>文化未过' + A.track + A.batch + '线（需 ≥ ' + A.cutC + '），至少还要补 <b>' + A.cGateShort + ' 分</b>文化！' + (A.method === 'pro5' ? '文过专排没过文化线，专业再高也投不了档！' : '') + '</div>' : '') +
        (A.pGateShort > 0 ? '<div style="margin-top:4px">专业未过' + A.batch + '线（需 ≥ ' + A.cutP + '），至少还要补 <b>' + A.pGateShort + ' 分</b>专业！' + (A.method === 'culture1' ? '专过文排专业没过线也不投档！' : '') + '</div>' : '') +
      '</div></div></div>';
    }

    html +=
      '<div class="prog-wrap mt8">' +
        '<div class="row" style="justify-content:space-between"><span class="small">' + (baseComp !== null ? '起点 ' + baseComp.toFixed(1) + '（' + esc(c.targetBaseSavedAt || '') + ' 设定）' : '当前专业总分 ' + A.curProInt + ' 分（文化 ' + A.cult + '）') + '</span><span class="small bold">' + (baseComp !== null ? Math.round(progPct) + '%' : '') + '</span></div>' +
        '<div class="prog-track"><div class="prog-fill" style="width:' + (baseComp !== null ? progPct : (A.reached ? 100 : 0)) + '%"></div></div>' +
      '</div>';

    if (A.reached) {
      html += '<div class="ref-cmp pass" style="font-size:13px">恭喜！按当前文化和专业成绩计算为 ' + A.curComp.toFixed(1) + ' 分，已经达到你设定的目标分 ' + A.targetScore.toFixed(1) + '。接下来的重点是保持优势、稳定发挥，文化专业都不要掉出省控线！</div>';
    }

    // 策略选择与精确分配摘要
    if (!A.reached) {
      html += '<div class="field-label mt12">提分分配策略（文化、专业怎么分工）</div>' +
        '<div class="segmented">' +
          [['balanced', '智能均衡'], ['pro', '主攻专业'], ['culture', '主攻文化']].map(pair =>
            '<button type="button" class="' + (c.targetStrategy === pair[0] ? 'active' : '') + '" data-tstrategy="' + pair[0] + '">' + pair[1] + '</button>').join('') +
        '</div>' +
        '<div class="hint" style="margin-top:6px">' + (A.method === 'pro5' ? '文过专排下文化多考不加投档分，所以文化以稳过省控线（建议平时模考比线高 10~15 分）为目标，冲线主要靠猛拉专业分。' : A.method === 'culture1' ? '专过文排下专业过线后不再加分，专业提到省控线后维持住，把主要时间转给文化课！' : '按该校算法：专业提高 1 分 = 综合分加 ' + A.algoMeta.wP + ' 分，文化提高 1 分 = 综合分加 ' + A.algoMeta.wC + ' 分（即 1 专业分约抵 ' + (Math.round(A.algoMeta.wP / A.algoMeta.wC * 10) / 10) + ' 文化分）。') + '</div>' +

        '<div class="alloc-2col mt8">' +
          '<div class="alloc-box cult"><div class="small bold">文化课目标</div>' +
            '<div class="alloc-big">' + Math.round(A.cult) + ' → <span class="text-primary">' + A.C_target + '</span> 分</div>' +
            '<div class="small" style="margin-top:5px">' + (A.dC > 0 ? '<span class="d-badge b-blue">需要提升 +' + A.dC + ' 分文化</span>' : '<span class="d-badge b-green">保持现有文化水平</span>') + '</div></div>' +
          '<div class="alloc-box pro"><div class="small bold">专业统考总分目标</div>' +
            '<div class="alloc-big">' + A.curProInt + ' → <span class="text-primary">' + A.P_target + '</span> 分</div>' +
            '<div class="small" style="margin-top:5px">' + (A.dP > 0 ? '<span class="d-badge b-purple">需要提升 +' + A.dP + ' 分专业</span>' : '<span class="d-badge b-green">保持现有专业总分</span>') + '</div></div>' +
        '</div>' +
        (A.overCapWarn ? '<div class="text-amber small mt8" style="font-weight:600">' + esc(A.overCapWarn) + '</div>' : '') +

        '<div class="bold" style="font-size:14px;margin-top:14px;margin-bottom:6px">三项成绩分别要提多少？（科学拆解到秒和厘米）</div>' +
        '<div class="small" style="color:#737373;margin-bottom:8px">按官方评分表逐项计算，优先提“花最小力气就能涨分”的项目，接近满分的难提项少分配，并保证取整后的专业总分 ≥ ' + A.P_target + ' 分。</div>';

      html += A.alloc.items.map(it => {
        const scText = it.kind === 's100' ? '100米' : it.kind === 'jump' ? '立定跳远' : '铅球';
        return '<div class="goal-item-card">' +
          '<div class="row" style="justify-content:space-between;align-items:center">' +
            '<span class="bold" style="font-size:15px">' + scText + '</span>' +
            '<span class="role-pill ' + it.roleCls + '">' + it.role + '</span>' +
          '</div>' +
          '<div class="goal-raw-line">' + fmtItemRaw(it.kind, it.raw) + ' <span class="goal-arrow">→</span> <span class="text-primary">' + fmtItemRaw(it.kind, it.displayRaw) + '</span></div>' +
          '<div class="goal-sub-line">' +
            '<span class="bold">' + fmtImproveRaw(it.kind, it.raw, it.displayRaw) + '</span> · 单项得分 ' + Scoring.fmtScore(it.curS) + ' → <b>' + Scoring.fmtScore(it.realScore) + '</b>（' + (it.realScore - it.curS > 0 ? '+' + Scoring.fmtScore(Math.round((it.realScore - it.curS) * 10) / 10) : '不变') + '）' +
          '</div>' +
          '<div class="small" style="color:#737373;margin-top:5px">' + esc(it.reason) + '</div>' +
        '</div>';
      }).join('') +

      '<div class="verify-strip">目标合计：三项单项分相加约 ' + Scoring.fmtScore(A.alloc.finalSum) + ' 分 → 四舍五入专业总分 <b>' + A.alloc.finalProInt + '</b> 分 + 文化 <b>' + A.C_target + '</b> 分 = 该校综合分约 <b>' + A.predComp.toFixed(1) + '</b> 分（目标 ' + A.targetScore.toFixed(1) + '，' + (A.predComp >= A.targetScore - 1e-6 ? '✔ 可达到' : '未达，请检查') + '）</div>';
    }

    // 保存起点按钮
    html += '<div class="btn-bar mt12" style="margin-bottom:0">' +
      '<button type="button" class="btn btn-primary grow" id="btnSaveTargetPlan">' + (baseComp !== null ? '更新保存当前为起点' : '保存我的目标与起点成绩') + '</button>' +
    '</div>' +
    '<p class="hint" style="margin-top:6px;margin-bottom:0">保存后起点成绩和日期会记在本机。以后每次训练测试或模考后改一下上方“现在的成绩”，进度条会自动往前走！</p></div>';

    // 训练与文化计划
    const plan = buildPhasePlan(A);
    html += '<div class="card">' +
      '<div class="card-title">专属训练与文化提升计划</div>' +
      '<div class="row" style="align-items:center;justify-content:space-between;margin-bottom:10px">' +
        '<span class="small">计划周期：</span>' +
        '<div class="segmented" style="width:180px;margin:0">' +
          '<button type="button" class="' + (Number(c.targetWeeks) === 8 ? 'active' : '') + '" data-tweeks="8">8 周冲刺</button>' +
          '<button type="button" class="' + (Number(c.targetWeeks) === 12 ? 'active' : '') + '" data-tweeks="12">12 周系统</button>' +
        '</div>' +
      '</div>' +
      '<p class="hint" style="margin-top:0">本计划围绕「' + esc(plan.focusNames) + '」重点提分方向编排。文化目标 ' + Math.round(A.cult) + ' → ' + A.C_target + ' 分（总提升 ' + plan.dcInt + ' 分），专业目标总分 ' + A.P_target + ' 分。</p>';

    // 重点项训练处方
    if (plan.prescriptions.length) {
      html += '<div class="sub-h">重点提分项怎么练（' + esc(plan.focusNames) + '）</div>';
      plan.prescriptions.forEach(p => {
        html += '<div class="rx-box"><div class="bold" style="margin-bottom:4px;color:var(--accent-strong)">' + esc(p.name) + '</div>' +
          p.tips.map(t => '<div class="small" style="margin-top:4px">• ' + esc(t) + '</div>').join('') + '</div>';
      });
    }

    // 阶段表
    html += '<div class="sub-h mt12">分阶段目标与周任务</div>' +
      '<div class="step-track">' + plan.phases.map((ph, idx) =>
        '<div class="step-item' + (idx === 0 ? ' s-cur' : '') + '"><div class="s-line"></div><div class="s-cir">' + (idx + 1) + '</div><div class="s-name">' + esc(ph.range.replace('第 ', '第').replace(' 周', '周')) + '</div></div>'
      ).join('') + '</div>';
    plan.phases.forEach(ph => {
      html += '<div class="phase-card">' +
        '<div class="row" style="justify-content:space-between;align-items:center"><span class="bold" style="color:var(--accent-strong)">' + ph.range + '</span><span class="small bold">' + ph.name + '</span></div>' +
        '<div class="phase-ms-box"><div class="small bold" style="margin-bottom:3px">本阶段末验收线：</div>' +
          ph.milestones.map(m => '<div class="small">• ' + esc(m.name) + ' 达 <b>' + m.rawText + '</b>（约 ' + Scoring.fmtScore(m.score) + ' 分）' + (m.role === '保持项' ? ' [保持]' : '') + '</div>').join('') +
          (plan.dcInt > 0 ? '<div class="small" style="margin-top:2px">• 文化课累计目标约 <b>' + ph.mCult + ' 分</b>（较现在 +' + ph.mDC + ' 分）</div>' : '') +
        '</div>' +
        '<div class="small" style="margin-top:7px"><b class="text-primary">专业训练：</b>' + esc(ph.proAdvice) + '</div>' +
        '<div class="small" style="margin-top:6px"><b class="text-amber">文化学习：</b>' + esc(ph.cultAdvice) + '</div>' +
      '</div>';
    });

    // 文化科目目标分配
    if (plan.dcInt > 0) {
      html += '<div class="sub-h mt12">文化 +' + plan.dcInt + ' 分怎么分到各科</div>' +
        '<table class="score-table compact"><thead><tr><th>科目</th><th>建议提分</th><th style="text-align:left">提分抓手</th></tr></thead><tbody>' +
        plan.weights.map(w => '<tr><td class="bold">' + esc(w.subj) + '</td><td class="bold text-primary">+' + w.target + '</td><td style="text-align:left;font-size:11px;color:#555555">' + esc(w.tip) + '</td></tr>').join('') +
        '</tbody></table>';
    }

    html += '<p class="hint mt8">教练/家长提示：文过专排、专过文排和加权算法适合的学生类型完全不同——专业拔尖但文化刚够线的学生优先冲“文过专排（专业×5）”的院校；文化 480~550 但专业刚过 106~108 线的学生，重点找“专过文排（文化×1）”或“7:3”的院校能最大发挥优势。每年各校选定算法可能变化，务必以当年省考试院公布为准。</p></div>';

    wrap.innerHTML = html;
    bindTargetDynamicEvents();
  }

  function bindTargetDynamicEvents() {
    $$('[data-tstrategy]').forEach(b => b.onclick = () => {
      ui.calc.targetStrategy = b.dataset.tstrategy; saveCalcState(); render();
    });
    $$('[data-tweeks]').forEach(b => b.onclick = () => {
      ui.calc.targetWeeks = Number(b.dataset.tweeks); saveCalcState(); updateTargetDynamic();
    });
    const saveBtn = $('#btnSaveTargetPlan');
    if (saveBtn) saveBtn.onclick = () => {
      const A = computeTargetAnalysis();
      if (!A.ready) { toast('请先把三项成绩和文化分填完整再保存'); return; }
      ui.calc.targetBaseComp = A.curComp;
      ui.calc.targetBaseSavedAt = todayStr();
      saveCalcState(); updateTargetDynamic();
      toast('已保存目标与起点，去训练后改当前成绩看进度吧');
    };
  }


  // ---------- 数据导入导出模块 ----------
  function renderData(main) {
    main.innerHTML =
      '<div class="card">' +
        '<div class="card-title">导出 Excel</div>' +
        '<div class="btn-bar"><button class="btn btn-primary btn-block" id="expAllBtn">导出完整数据包 Excel</button></div>' +
        '<p class="hint">包含：学生名单、成绩记录（含单项分和总分）、个人最好成绩、点名明细、出勤统计 共 5 个工作表。</p>' +
        '<div class="divider"></div>' +
        '<div class="btn-bar"><button class="btn btn-outline" id="expScoresBtn">仅导出成绩表</button><button class="btn btn-outline" id="expAttBtn">仅导出点名表</button></div>' +
        '<div class="btn-bar" style="margin-bottom:0"><button class="btn btn-light btn-block" id="expTemplateBtn">下载学生名单导入模板</button></div>' +
        '<p class="hint">导出的文件保存在手机「文档 / 体训助手」文件夹，也可直接分享到微信或电脑。</p>' +
      '</div>' +

      '<div class="card">' +
        '<div class="card-title">从 Excel 导入</div>' +
        '<div class="btn-bar"><button class="btn btn-teal" id="impRosterBtn">导入学生名单</button><button class="btn btn-outline" id="impScoresBtn">导入历史成绩</button></div>' +
        '<p class="hint">支持直接导入你的《体育生三项成绩记录表》：「导入学生名单」会读取「学生名单」表；「导入历史成绩」会读取「成绩记录」表并按内置评分标准重新算分。也可在录入成绩页直接导入同一份文件。</p>' +
      '</div>' +

      '<div class="card">' +
        '<div class="card-title">备份与恢复</div>' +
        '<div class="btn-bar"><button class="btn btn-navy" id="backupBtn">导出备份</button><button class="btn btn-light" id="restoreBtn">恢复备份</button></div>' +
        '<p class="hint">数据只保存在本机。卸载 App 或清除应用数据前，建议先点「导出备份」保存 .json 文件，换手机也可通过备份恢复。</p>' +
        '<div class="divider"></div>' +
        '<button class="btn btn-danger btn-block" id="wipeBtn">清空全部数据</button>' +
      '</div>' +

      '<div class="card">' +
        '<div class="card-title">评分标准速查 <button class="btn btn-sm btn-light" id="toggleStdBtn">' + (ui.showStdTable ? '收起' : '展开查看') + '</button></div>' +
        '<p class="hint" style="margin-top:0">已内置原 Excel 的 99 档评分标准：单项满分 50 分，三项总分满分 150 分；低于最低成绩标准记 0 分。</p>' +
        (ui.showStdTable ? '<div class="table-wrap mt12" style="max-height:380px;overflow-y:auto"><table class="data-table">' +
          '<tr><th>分值</th><th>100米男(秒)</th><th>100米女(秒)</th><th>跳远男(米)</th><th>跳远女(米)</th><th>铅球男(米)</th><th>铅球女(米)</th></tr>' +
          window.SCORING_DATA.map(r => '<tr><td class="bold">' + r[0] + '</td><td>' + r[1] + '</td><td>' + r[2] + '</td><td>' + r[5] + '</td><td>' + r[6] + '</td><td>' + r[3] + '</td><td>' + r[4] + '</td></tr>').join('') +
          '</table></div>' : '') +
      '</div>';

    $('#expAllBtn').onclick = exportFullWorkbook;
    $('#expScoresBtn').onclick = () => exportScoresExcel(db.scores, '成绩记录');
    $('#expAttBtn').onclick = () => exportAttendanceFull();
    $('#expTemplateBtn').onclick = () => {
      const wb = makeWorkbook();
      addSheet(wb, '学生名单', [['序号', '姓名', '性别', '班级/组别', '备注'], [1, '张三', '男', '高三(2)班', ''], [2, '李四', '女', '高三(2)班', '']], [8, 14, 8, 16, 24]);
      saveWorkbook(wb, '学生名单导入模板.xlsx');
    };
    $('#impRosterBtn').onclick = () => pickFile('.xlsx,.xls,.csv', 'roster');
    $('#impScoresBtn').onclick = () => pickFile('.xlsx,.xls,.csv', 'scores');
    $('#backupBtn').onclick = exportBackup;
    $('#restoreBtn').onclick = () => pickFile('.json,application/json,*/*', 'backup');
    $('#wipeBtn').onclick = async () => {
      const ok = await confirmBox('清空全部数据？', '将删除本机保存的所有学生、成绩和点名记录！建议先导出备份。此操作不可恢复。', '我已了解，继续清空', true);
      if (ok) {
        const ok2 = await confirmBox('再次确认', '真的要彻底清空所有数据吗？', '确认清空', true);
        if (ok2) {
          db = { version: 1, students: [], scores: [], attendance: {} };
          localStorage.removeItem(STORAGE_KEY);
          ui.entryDraftDate = '';
          toast('已清空全部数据'); render();
        }
      }
    };
    $('#toggleStdBtn').onclick = () => { ui.showStdTable = !ui.showStdTable; render(); };
  }

  // ---------- Excel 构建与文件保存 ----------
  function makeWorkbook() { return XLSX.utils.book_new(); }
  function addSheet(wb, name, aoa, widths) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    if (widths) ws['!cols'] = widths.map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
  }

  function scoresToAOA(recs) {
    const aoa = [['日期', '姓名', '性别', '100米(秒)', '立定跳远(米)', '原地推铅球(米)', '100米得分', '跳远得分', '铅球得分', '总分(三项)', '班级/组别', '备注']];
    recs.slice().sort((a, b) => b.date.localeCompare(a.date)).forEach(r => {
      const s = getStudent(r.studentId) || { name: '', gender: '', group: '' };
      aoa.push([r.date, s.name, s.gender || '', r.s100, r.jump, r.shot, r.s100Score, r.jumpScore, r.shotScore, r.total, s.group || '', r.note || '']);
    });
    return aoa;
  }

  function exportScoresExcel(recs, baseName) {
    if (!recs || recs.length === 0) { toast('没有可导出的成绩记录'); return; }
    const wb = makeWorkbook();
    addSheet(wb, '成绩记录', scoresToAOA(recs), [13, 10, 6, 11, 12, 14, 10, 10, 10, 11, 14, 20]);
    saveWorkbook(wb, (baseName || '成绩记录') + '_' + stampStr() + '.xlsx');
  }

  function attendanceSummaryAOA() {
    const sortedDates = Object.keys(db.attendance).filter(d => Object.keys(db.attendance[d] || {}).length > 0).sort();
    const aoa = [['姓名', '性别', '班级/组别', '出勤次数', '缺勤次数', '请假次数', '未点次数', '有考勤记录的日期数', '备注']];
    db.students.forEach(s => {
      let p = 0, a = 0, l = 0, u = 0;
      sortedDates.forEach(d => {
        const st = attStatus(d, s.id);
        if (st === '出勤') p++; else if (st === '缺勤') a++; else if (st === '请假') l++; else u++;
      });
      aoa.push([s.name, s.gender || '', s.group || '', p, a, l, u, p + a + l + u, s.note || '']);
    });
    return aoa;
  }

  function exportAttendanceFull() {
    const wb = makeWorkbook();
    const detail = [['日期', '姓名', '班级/组别', '状态', '备注']];
    const dates = Object.keys(db.attendance).sort().reverse();
    dates.forEach(d => {
      db.students.forEach(s => {
        const st = attStatus(d, s.id);
        detail.push([d, s.name, s.group || '', st, attNote(d, s.id)]);
      });
    });
    addSheet(wb, '点名明细', detail, [13, 12, 16, 10, 24]);
    addSheet(wb, '出勤统计', attendanceSummaryAOA(), [12, 8, 16, 10, 10, 10, 10, 16, 20]);
    saveWorkbook(wb, '体育课点名记录_' + stampStr() + '.xlsx');
  }

  function exportAttendanceDetailExcel(items, baseName) {
    const wb = makeWorkbook();
    const aoa = [['日期', '姓名', '性别', '班级/组别', '考勤状态', '备注']];
    items.forEach(it => aoa.push([it.date, it.student.name, it.student.gender || '', it.student.group || '', it.status, it.note || '']));
    addSheet(wb, '点名记录', aoa, [13, 12, 8, 16, 11, 24]);
    saveWorkbook(wb, (baseName || '点名记录') + '.xlsx');
  }

  function exportFullWorkbook() {
    const wb = makeWorkbook();
    const rosterAOA = [['序号', '姓名', '性别', '班级/组别', '备注']];
    db.students.forEach((s, i) => rosterAOA.push([i + 1, s.name, s.gender || '', s.group || '', s.note || '']));
    addSheet(wb, '学生名单', rosterAOA, [8, 12, 8, 16, 24]);
    addSheet(wb, '成绩记录', scoresToAOA(db.scores), [13, 10, 6, 11, 12, 14, 10, 10, 10, 11, 14, 20]);

    const pbAOA = [['姓名', '性别', '班级/组别', '测试次数', '100米最快(秒)', '立定跳远最远(米)', '原地推铅球最远(米)', '最高总分']];
    db.students.forEach(s => {
      const pb = studentPB(s.id);
      pbAOA.push([s.name, s.gender || '', s.group || '', pb.count, pb.best100, pb.bestJump, pb.bestShot, pb.bestTotal]);
    });
    addSheet(wb, '个人最好成绩', pbAOA, [12, 8, 16, 10, 14, 16, 18, 10]);

    const detail = [['日期', '姓名', '班级/组别', '考勤状态', '备注']];
    Object.keys(db.attendance).sort().reverse().forEach(d => {
      db.students.forEach(s => detail.push([d, s.name, s.group || '', attStatus(d, s.id), attNote(d, s.id)]));
    });
    addSheet(wb, '点名明细', detail, [13, 12, 16, 11, 24]);
    addSheet(wb, '出勤统计', attendanceSummaryAOA(), [12, 8, 16, 10, 10, 10, 10, 16, 20]);
    saveWorkbook(wb, '体训完整数据_' + stampStr() + '.xlsx');
  }

  function exportBackup() {
    const content = JSON.stringify(db, null, 2);
    saveBlobOrFile(content, '体训助手备份_' + stampStr() + '.json', 'application/json', 'text');
  }

  async function saveWorkbook(wb, fileName) {
    const safeName = fileName.replace(/[\\/:*?"<>|]/g, '_');
    const base64 = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    await saveBlobOrFile(base64, safeName, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'base64');
  }

  async function saveBlobOrFile(data, fileName, mime, mode) {
    const cap = window.Capacitor;
    const isNative = cap && cap.isNativePlatform && cap.isNativePlatform();
    if (isNative && cap.Plugins && cap.Plugins.Filesystem) {
      try {
        const FS = cap.Plugins.Filesystem;
        let writeData = data;
        if (mode === 'text') {
          // 转 base64，避免中文编码问题
          writeData = btoa(unescape(encodeURIComponent(data)));
        }
        const res = await FS.writeFile({
          path: '体训助手/' + fileName,
          data: writeData,
          directory: 'DOCUMENTS',
          recursive: true
        });
        const isIOS = !!(cap.getPlatform && cap.getPlatform() === 'ios');
        const box = openModal('导出成功',
          '<p style="margin:0 0 8px;font-size:14px">文件已保存到手机：</p>' +
          (isIOS
            ? '<p class="bold" style="font-size:13px;word-break:break-all;color:var(--accent-strong)">「文件」App →「我的 iPhone」→「体训助手」/ ' + esc(fileName) + '</p>'
            : '<p class="bold" style="font-size:13px;word-break:break-all;color:var(--accent-strong)">文档（Documents）/ 体训助手 / ' + esc(fileName) + '</p>') +
          '<p class="small">' + (isIOS ? '可以直接在 iPhone 自带「文件」App 中查看，也可以点下方「分享文件」发到微信或电脑。' : '可以在手机的「文件管理」里找到它，也可以点下方按钮直接发送到微信或电脑。') + '</p>' +
          '<div class="modal-actions"><button class="btn btn-light" id="exDone">知道了</button><button class="btn btn-primary" id="exShare">分享文件</button></div>');
        $('#exDone', box).onclick = closeModal;
        $('#exShare', box).onclick = async () => {
          try {
            if (cap.Plugins.Share) {
              await cap.Plugins.Share.share({
                title: fileName,
                text: '体训助手导出数据',
                files: [res.uri],
                dialogTitle: '分享文件'
              });
            } else {
              toast('当前环境不支持系统分享');
            }
          } catch (e) {
            toast('分享已取消或暂不可用');
          }
        };
        return;
      } catch (e) {
        console.error('原生写入文件失败', e);
        toast('文件写入失败，尝试直接下载…');
      }
    }

    // 浏览器 / 兜底下载
    try {
      let blob;
      if (mode === 'base64') {
        const bin = atob(data);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        blob = new Blob([bytes], { type: mime });
      } else {
        blob = new Blob([data], { type: mime + ';charset=utf-8' });
      }
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = fileName;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      toast('已开始下载文件');
    } catch (e) {
      toast('导出失败：' + e.message);
    }
  }

  // ---------- 文件选择与解析 ----------
  let pendingPickType = null;
  function pickFile(accept, type) {
    pendingPickType = type;
    const inp = $('#hiddenFileInput');
    inp.value = '';
    inp.accept = accept;
    inp.onchange = () => {
      const f = inp.files && inp.files[0];
      if (f) handlePickedFile(f, type);
    };
    inp.click();
  }

  async function handlePickedFile(file, type) {
    try {
      if (type === 'backup') {
        const text = await file.text();
        const data = JSON.parse(text);
        if (!data || !Array.isArray(data.students) || !Array.isArray(data.scores)) {
          toast('备份文件格式不正确'); return;
        }
        const ok = await confirmBox('从备份恢复？', '备份包含 ' + data.students.length + ' 名学生、' + data.scores.length + ' 条成绩。恢复后将覆盖当前本机数据。', '确认恢复', true);
        if (ok) {
          db = { version: 1, students: data.students, scores: data.scores, attendance: data.attendance || {} };
          saveDB(); ui.entryDraftDate = ''; closeModal(); toast('备份恢复成功'); render();
        }
        return;
      }
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      if (type === 'roster') parseRosterImport(wb);
      else if (type === 'scores') parseScoresImport(wb);
    } catch (e) {
      console.error(e);
      toast('文件读取失败，请确认是有效的 Excel 文件');
    }
  }

  function sheetMatrix(ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
  }

  function findHeaderRow(mat, keywords) {
    for (let i = 0; i < Math.min(mat.length, 15); i++) {
      const row = mat[i].map(c => String(c || '').replace(/\s+/g, ''));
      if (keywords.every(k => row.some(cell => cell.includes(k)))) return i;
    }
    return -1;
  }

  function parseRosterImport(wb) {
    const sheetName = wb.SheetNames.includes('学生名单') ? '学生名单' : wb.SheetNames[0];
    const mat = sheetMatrix(wb.Sheets[sheetName]);
    const hIdx = findHeaderRow(mat, ['姓名']);
    if (hIdx < 0) { toast('未找到包含「姓名」列的名单表格'); return; }
    const headers = mat[hIdx].map(c => String(c || '').replace(/\s+/g, ''));
    const col = (pred) => headers.findIndex(h => pred(h));
    const cName = col(h => h.includes('姓名'));
    const cGender = col(h => h.includes('性别'));
    const cGroup = col(h => h.includes('班级') || h.includes('组别') || h.includes('分组'));
    const cNote = col(h => h.includes('备注'));

    const rows = [];
    let sampleCount = 0;
    for (let i = hIdx + 1; i < mat.length; i++) {
      const r = mat[i];
      const name = String(cName >= 0 ? r[cName] : '').trim();
      if (!name || name === '姓名') continue;
      const gRaw = String(cGender >= 0 ? r[cGender] : '').trim();
      const gender = gRaw.includes('男') ? '男' : (gRaw.includes('女') ? '女' : '');
      const group = String(cGroup >= 0 ? r[cGroup] : '').trim();
      const note = String(cNote >= 0 ? r[cNote] : '').trim();
      const isSample = note.includes('示例');
      if (isSample) sampleCount++;
      rows.push({ name, gender, group, note, isSample });
    }
    if (!rows.length) { toast('名单表格里没有学生数据'); return; }

    const srcGroups = Array.from(new Set(rows.map(r => r.group).filter(Boolean)));
    const existingGroups = groupsList();
    const keepLabel = srcGroups.length
      ? '保留原表班级（' + esc(srcGroups.slice(0, 3).join('、')) + (srcGroups.length > 3 ? ' 等' : '') + '）'
      : '按原表导入（原表未填写班级）';
    const groupSelectHTML =
      '<label class="field-label mt12" style="font-weight:700;color:var(--accent-strong)">这批学生要放进哪个班级？（防止名单混淆）</label>' +
      '<select id="impGroupChoice">' +
        '<option value="__KEEP__">' + keepLabel + '</option>' +
        existingGroups.map((g, i) => '<option value="__EXIST_' + i + '__">选择已有班级：' + esc(g) + '（现有 ' + db.students.filter(s => s.group === g).length + ' 人）</option>').join('') +
        '<option value="__CUSTOM__">自定义 / 重命名班级名称…</option>' +
      '</select>' +
      '<input type="text" id="impGroupCustom" style="display:none;margin-top:7px" placeholder="输入班级名称，例如：短跑集训一班">';

    const box = openModal('确认导入名单',
      '<p class="small">来源工作表：<b>' + esc(sheetName) + '</b>，识别到 <b>' + rows.length + '</b> 名学生' + (sampleCount ? '（其中 ' + sampleCount + ' 行备注含“示例”）' : '') + '。</p>' +
      (sampleCount ? '<label class="checkbox-row"><input type="checkbox" id="impSkipSample" checked>跳过备注含“示例”的行（' + sampleCount + ' 行）</label>' : '') +
      groupSelectHTML +
      '<div class="divider"></div>' +
      '<label class="radio-row"><input type="radio" name="impMode" value="merge" checked><div><b>合并导入（推荐）</b><br><span class="small">选了目标班级时，只在目标班级内匹配同名学生，不会跨班覆盖</span></div></label>' +
      '<label class="radio-row"><input type="radio" name="impMode" value="replace"><div><b>清空现有全部名单后导入</b><br><span class="small text-red">会删除当前全部学生及其成绩、点名记录，仅在全新开始时使用</span></div></label>' +
      '<div class="modal-actions"><button class="btn btn-light" id="impCancel">取消</button><button class="btn btn-primary" id="impOk">开始导入</button></div>');

    $('#impGroupChoice', box).onchange = e => {
      const custom = $('#impGroupCustom', box);
      custom.style.display = e.target.value === '__CUSTOM__' ? 'block' : 'none';
      if (e.target.value === '__CUSTOM__') custom.focus();
    };

    $('#impCancel', box).onclick = closeModal;
    $('#impOk', box).onclick = () => {
      const choice = $('#impGroupChoice', box).value;
      let overrideGroup = null;
      if (choice === '__CUSTOM__') {
        overrideGroup = $('#impGroupCustom', box).value.trim();
        if (!overrideGroup) { toast('请输入自定义的班级名称'); return; }
      } else if (choice.indexOf('__EXIST_') === 0) {
        const idx = parseInt(choice.replace(/[^0-9]/g, ''), 10);
        overrideGroup = existingGroups[idx] || null;
      }

      const mode = $('input[name="impMode"]:checked', box).value;
      const skipSample = $('#impSkipSample', box) ? $('#impSkipSample', box).checked : false;
      const useRows = rows.filter(r => !(skipSample && r.isSample));
      if (mode === 'replace') {
        db = { version: 1, students: [], scores: [], attendance: {} };
        ui.entryDraftDate = '';
      }
      let added = 0, updated = 0;
      useRows.forEach(r => {
        const finalGroup = overrideGroup !== null ? overrideGroup : r.group;
        let target = null;
        if (overrideGroup !== null) {
          // 指定了目标班级：只在该班级内匹配同名，防止不同班同名或相似名单串班
          target = db.students.find(s => s.name === r.name && (s.group || '') === (finalGroup || ''));
        } else {
          target = db.students.find(s => s.name === r.name && s.group === r.group);
          if (!target) {
            const sameName = db.students.filter(s => s.name === r.name);
            if (sameName.length === 1) target = sameName[0];
          }
        }
        if (target) {
          target.gender = r.gender || target.gender || '';
          target.group = finalGroup;
          if (r.note) target.note = r.note;
          updated++;
        } else {
          db.students.push({ id: uid(), name: r.name, gender: r.gender, group: finalGroup, note: r.note, createdAt: Date.now() });
          added++;
        }
      });
      // 名单更新后重算历史成绩分数（如补齐了性别）
      db.scores.forEach(rec => {
        const stu = getStudent(rec.studentId);
        if (stu) {
          const sc = Scoring.calcAll(rec.s100, rec.jump, rec.shot, stu.gender);
          rec.s100Score = sc.s100; rec.jumpScore = sc.jump; rec.shotScore = sc.shot; rec.total = sc.total;
        }
      });
      saveDB(); closeModal();
      toast(overrideGroup ? ('已归入「' + overrideGroup + '」：新增' + added + '，更新' + updated) : ('导入完成：新增 ' + added + ' 人，更新 ' + updated + ' 人'));
      openSettings('roster');
    };
  }

  function parseScoresImport(wb) {
    let sheetName = wb.SheetNames.includes('成绩记录') ? '成绩记录' : null;
    if (!sheetName) {
      sheetName = wb.SheetNames.find(n => {
        const m = sheetMatrix(wb.Sheets[n]);
        return findHeaderRow(m, ['姓名', '100']) >= 0;
      });
    }
    if (!sheetName) { toast('未找到「成绩记录」表或包含「姓名、100米」列的表格'); return; }
    const mat = sheetMatrix(wb.Sheets[sheetName]);
    const hIdx = findHeaderRow(mat, ['姓名']);
    if (hIdx < 0) { toast('成绩表缺少姓名列'); return; }
    const headers = mat[hIdx].map(c => String(c || '').replace(/\s+/g, ''));
    const col = pred => headers.findIndex(h => pred(h));
    const cDate = col(h => h.includes('日期'));
    const cName = col(h => h.includes('姓名'));
    const cGender = col(h => h.includes('性别'));
    const c100 = col(h => h.includes('100'));
    const cJump = col(h => h.includes('跳远') || (h.includes('立定') && !h.includes('得分')));
    const cShot = col(h => h.includes('铅球') && !h.includes('得分'));
    const cNote = col(h => h.includes('备注'));

    const items = [];
    for (let i = hIdx + 1; i < mat.length; i++) {
      const r = mat[i];
      const name = String(cName >= 0 ? r[cName] : '').trim();
      if (!name || name === '姓名') continue;
      const date = normalizeDate(cDate >= 0 ? r[cDate] : '') || todayStr();
      const note = String(cNote >= 0 ? r[cNote] : '').trim();
      if (note.includes('示例')) continue;
      const s100 = Scoring.toNum(r[c100]);
      const jump = Scoring.toNum(r[cJump]);
      const shot = Scoring.toNum(r[cShot]);
      if (s100 === null && jump === null && shot === null) continue;
      items.push({ name, date, s100, jump, shot, note, gender: String(r[cGender] || '').includes('女') ? '女' : '男' });
    }
    if (!items.length) { toast('没有识别到可导入的历史成绩（已自动跳过“示例”行）'); return; }

    const okPromise = confirmBox('导入 ' + items.length + ' 条历史成绩？',
      '来源：' + sheetName + '。将按姓名匹配现有名单（没有的学生会自动新建），同一学生同一天已有成绩则覆盖，并按内置评分标准重新算分。', '开始导入');
    okPromise.then(ok => {
      if (!ok) return;
      let addedStu = 0, saved = 0;
      items.forEach(it => {
        let stu = db.students.find(s => s.name === it.name);
        if (!stu) {
          stu = { id: uid(), name: it.name, gender: it.gender || '男', group: '', note: '', createdAt: Date.now() };
          db.students.push(stu); addedStu++;
        } else if (!stu.gender && it.gender) {
          stu.gender = it.gender;
        }
        upsertScore(stu.id, it.date, { s100: it.s100, jump: it.jump, shot: it.shot }, it.note);
        saved++;
      });
      saveDB();
      toast('已导入 ' + saved + ' 条成绩' + (addedStu ? '，新建 ' + addedStu + ' 名学生' : ''));
      ui.scoreMode = 'history'; ui.histSort = 'dateDesc'; setTab('scores');
    });
  }

  // ---------- 我的页面 / 设置页 / 学生训练档案主页 ----------
  // v4.0 线性图标集：替换原来的字符/表情图标，统一黑白描边风格
  const ROW_ICONS = {
    edit: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L18.5 9.5a2.1 2.1 0 0 0-3-3L5 17v3z"/><path d="M13.5 7.5l3 3"/></svg>',
    check: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="8.6"/><path d="M8 12.4l2.7 2.7L16 9.3"/></svg>',
    calc: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5" y="3" width="14" height="18" rx="3"/><path d="M8.5 7.5h7"/><path d="M8.5 12h.01M12 12h.01M15.5 12h.01M8.5 16h.01M12 16h3.5"/></svg>',
    roster: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M16 19v-1.5a3.5 3.5 0 0 0-3.5-3.5h-5A3.5 3.5 0 0 0 4 17.5V19"/><circle cx="10" cy="8" r="3.2"/><path d="M20 19v-1.5a3.5 3.5 0 0 0-2.6-3.4M15.5 5.3a3.2 3.2 0 0 1 0 5.4"/></svg>',
    data: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 4v14M7 18l-3-3M7 18l3-3M17 20V6M17 6l-3 3M17 6l3 3"/></svg>',
    settings: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M12 3v2.2M12 18.8V21M3 12h2.2M18.8 12H21M5.6 5.6l1.6 1.6M16.8 16.8l1.6 1.6M18.4 5.6l-1.6 1.6M7.2 16.8l-1.6 1.6"/></svg>',
    info: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="8.8"/><path d="M12 11v5.4"/><circle cx="12" cy="7.7" r="1.05" fill="currentColor" stroke="none"/></svg>'
  };
  function setRowHTML(icCls, ico, title, sub, attr) {
    return '<button type="button" class="set-row" ' + attr + '>' +
      '<div class="set-ic ' + icCls + '">' + ico + '</div>' +
      '<div class="set-txt"><div class="set-title">' + esc(title) + '</div>' + (sub ? '<div class="set-sub">' + esc(sub) + '</div>' : '') + '</div>' +
      '<div class="set-arrow"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M9 5l7 7-7 7"/></svg></div></button>';
  }

  function renderRoleSwitchCard() {
    return '<div class="card role-card">' +
      '<div class="row" style="justify-content:space-between;align-items:center;margin-bottom:10px">' +
        '<div class="card-title" style="margin:0">使用界面切换</div>' +
        '<span class="d-badge ' + (ui.role === 'student' ? 'b-purple' : 'b-blue') + '">' + (ui.role === 'student' ? '学生界面中' : '教练界面中') + '</span>' +
      '</div>' +
      '<div class="role-grid">' +
        '<button type="button" class="role-opt' + (ui.role === 'coach' ? ' on' : '') + '" data-setrole="coach">' +
          '<div class="ro-top"><span>教练界面</span><span class="ro-check">✓</span></div>' +
          '<div class="ro-desc">点名考勤、三项成绩录入、名单管理</div></button>' +
        '<button type="button" class="role-opt' + (ui.role === 'student' ? ' on' : '') + '" data-setrole="student">' +
          '<div class="ro-top"><span>学生界面</span><span class="ro-check">✓</span></div>' +
          '<div class="ro-desc">个人档案、三项与文化、体育算分器、目标建议</div></button>' +
      '</div>' +
      '<p class="hint" style="margin:8px 0 0">教练与学生共用一台手机时可随时切换，两类数据分开保存互不影响。教练端不含算法算分器，需要算分时切到学生版使用。</p>' +
    '</div>';
  }

  function bindRoleSwitch(root) {
    $$('[data-setrole]', root).forEach(b => b.onclick = () => setRole(b.dataset.setrole));
  }

  function renderMyPage(main) {
    let html = renderRoleSwitchCard();
    if (ui.role === 'coach') {
      const groups = Array.from(new Set(db.students.map(s => s.group || '未分组')));
      const groupList = filterByGroup(db.students, ui.attGroup);
      const doneCnt = groupList.filter(s => attStatus(ui.attDate, s.id) !== '未点').length;
      html +=
        '<div class="card">' +
          '<div class="card-title">教练工作概览</div>' +
          '<div class="kpi-strip">' +
            '<div class="kpi-box k-blue"><div class="k-val">' + db.students.length + '</div><div class="k-lbl">名单学生数</div></div>' +
            '<div class="kpi-box k-purple"><div class="k-val">' + groups.length + '</div><div class="k-lbl">班级 / 分组数</div></div>' +
            '<div class="kpi-box ' + (doneCnt >= groupList.length && groupList.length > 0 ? 'k-green' : 'k-amber') + '"><div class="k-val">' + doneCnt + '/' + groupList.length + '</div><div class="k-lbl">今日已点名</div></div>' +
          '</div>' +
          '<div class="set-row" style="cursor:default;padding-bottom:2px;border:none"><div class="set-sub" style="margin:0">班级、学生名单和 Excel 导入导出已统一收进「设置」。底部只保留成绩、点名、我的 3 个核心入口；算分功能请切换到学生版使用。</div></div>' +
        '</div>' +
        '<div class="card">' +
          '<div class="card-title">快捷工作入口</div>' +
          setRowHTML('', ROW_ICONS.edit, '三项成绩录入', '输入自动查表算分 · 日历查历史 · 随时保存', 'id="myGoScores"') +
          setRowHTML('s-green', ROW_ICONS.check, '体育课点名', '手动点选出勤 · 固定记忆所选班级 · 导出点名表', 'id="myGoAtt"') +
        '</div>';
    } else {
      const p = loadProfile();
      const sp = loadSelfSports()[0];
      const cu = loadSelfCult()[0];
      html +=
        '<div class="card">' +
          '<div class="card-title">我的个人档案</div>' +
          '<div class="profile-head">' +
            '<div class="avatar-box">' + esc(p.name ? p.name.slice(0, 1) : '我') + '</div>' +
            '<div class="grow"><div class="bold" style="font-size:19px">' + esc(p.name || '尚未填写姓名') + '</div>' +
              '<div style="display:flex;flex-wrap:wrap;gap:5px;margin-top:6px">' +
                '<span class="d-badge b-blue">' + esc(p.gender) + '</span>' +
                (p.school ? '<span class="d-badge b-soft">' + esc(p.school) + '</span>' : '') +
                (p.className ? '<span class="d-badge b-soft">' + esc(p.className) + '</span>' : '') +
                '<span class="d-badge b-soft">' + esc(p.track) + '</span>' +
              '</div>' +
            '</div>' +
          '</div>' +
          '<div class="kpi-strip">' +
            '<div class="kpi-box k-blue"><div class="k-val">' + (sp && sp.total != null ? sp.total : '—') + '</div><div class="k-lbl">最近三项总分</div></div>' +
            '<div class="kpi-box k-amber"><div class="k-val">' + (cu ? cu.score : '—') + '</div><div class="k-lbl">最近文化分</div></div>' +
            '<div class="kpi-box k-green"><div class="k-val" style="font-size:17px">' + esc(p.track.replace('类', '')) + '</div><div class="k-lbl">首选科类</div></div>' +
          '</div>' +
          '<div class="btn-bar"><button type="button" class="btn btn-primary grow" id="myEditProfileBtn">编辑我的资料</button>' +
            '<button type="button" class="btn btn-light" id="myGoStuHome">进我的档案首页</button></div>' +
        '</div>';
    }

    html += '<div class="card">' +
      '<div class="card-title">设置与数据管理</div>' +
      (ui.role === 'coach'
        ? setRowHTML('', ROW_ICONS.roster, '名单管理（班级/分组）', '添加学生 · 导入名单选班级 · 重命名班级名字', 'id="myGoRoster"') +
          setRowHTML('s-amber', ROW_ICONS.data, '数据导入、导出与备份', 'Excel 导入成绩/名单 · 导出 Excel · 备份与恢复', 'id="myGoData"')
        : setRowHTML('s-amber', ROW_ICONS.data, '数据备份与恢复', '教练名单库备份恢复（个人档案存在本机本地存储）', 'id="myGoData"')) +
      setRowHTML('s-dark', ROW_ICONS.settings, '全部设置', '名单、导入导出、版本与院校收录说明', 'id="myGoSettings"') +
      setRowHTML('s-purple', ROW_ICONS.info, '关于体训助手 v4.5', '功能说明 · 5 种算法速查 · 分数线来源口径', 'id="myGoAbout"') +
    '</div>';

    main.innerHTML = html;
    bindRoleSwitch(main);
    const bindGo = (id, fn) => { const el = $(id, main); if (el) el.onclick = fn; };
    bindGo('#myGoScores', () => { ui.scoreMode = 'entry'; setTab('scores'); });
    bindGo('#myGoAtt', () => setTab('attendance'));
    bindGo('#myGoCalc', () => setTab('calc'));
    bindGo('#myGoRoster', () => openSettings('roster'));
    bindGo('#myGoData', () => openSettings('data'));
    bindGo('#myGoSettings', () => openSettings('roster'));
    bindGo('#myGoAbout', () => openSettings('about'));
    bindGo('#myEditProfileBtn', () => openProfileModal());
    bindGo('#myGoStuHome', () => setTab('stuHome'));
  }

  const SETTINGS_TAB_ORDER = ['roster', 'data', 'about'];
  let settingsTabLastIndex = -1;

  function renderSettingsPage(main) {
    main.innerHTML =
      '<div class="btn-bar" style="margin-bottom:10px"><button type="button" class="btn btn-sm btn-light" id="btnBackFromSettings">‹ 返回我的</button>' +
      '<span class="small" style="margin-left:4px">当前版本 v4.5</span></div>' +
      '<div class="seg-tabs">' +
        '<button type="button" id="setTabRoster" data-subtab="roster" class="' + (ui.settingsTab === 'roster' ? 'on' : '') + '">名单管理</button>' +
        '<button type="button" id="setTabData" data-subtab="data" class="' + (ui.settingsTab === 'data' ? 'on' : '') + '">导入与备份</button>' +
        '<button type="button" id="setTabAbout" data-subtab="about" class="' + (ui.settingsTab === 'about' ? 'on' : '') + '">关于说明</button>' +
        '<i class="seg-ink" aria-hidden="true"></i>' +
      '</div>' +
      '<div id="settingsSubWrap"></div>';
    $('#btnBackFromSettings', main).onclick = () => leaveSettings();
    $('#setTabRoster', main).onclick = () => { ui.settingsTab = 'roster'; render(); };
    $('#setTabData', main).onclick = () => { ui.settingsTab = 'data'; render(); };
    $('#setTabAbout', main).onclick = () => { ui.settingsTab = 'about'; render(); };
    const wrap = $('#settingsSubWrap', main);
    if (ui.settingsTab === 'roster') {
      renderRoster(wrap);
      const backBar = document.createElement('div');
      backBar.className = 'btn-bar';
      backBar.style.marginBottom = '10px';
      backBar.innerHTML = '<button type="button" class="btn btn-sm btn-outline" id="btnRosterToData">去导入 Excel 名单 / 导出数据 ›</button>';
      wrap.parentNode.insertBefore(backBar, wrap);
      $('#btnRosterToData').onclick = () => { ui.settingsTab = 'data'; render(); };
    } else if (ui.settingsTab === 'data') {
      renderData(wrap);
      const backBar = document.createElement('div');
      backBar.className = 'btn-bar';
      backBar.style.marginBottom = '10px';
      backBar.innerHTML = '<button type="button" class="btn btn-sm btn-outline" id="btnDataToRoster">‹ 去管理学生名单与班级</button>';
      wrap.parentNode.insertBefore(backBar, wrap);
      $('#btnDataToRoster').onclick = () => { ui.settingsTab = 'roster'; render(); };
    } else {
      renderAboutInfo(wrap);
    }

    // DawnUI「Underline Tabs」：下划线在标签间拉伸滑动，宽度贴合文字
    const tabsEl = $('.seg-tabs', main);
    const ink = tabsEl && $('.seg-ink', tabsEl);
    const tabBtns = tabsEl ? $$('button', tabsEl) : [];
    const newIdx = Math.max(0, SETTINGS_TAB_ORDER.indexOf(ui.settingsTab));
    const prevIdx = settingsTabLastIndex;
    if (ink && tabBtns[newIdx]) {
      const tabsRect = tabsEl.getBoundingClientRect();
      const geo = idx => {
        const btn = tabBtns[idx];
        let r = null;
        try {
          const range = document.createRange();
          range.selectNodeContents(btn);
          r = range.getBoundingClientRect();
        } catch (e) {}
        if (!r || !r.width) r = btn.getBoundingClientRect();
        return { left: r.left - tabsRect.left, right: tabsRect.width - (r.right - tabsRect.left) };
      };
      const to = geo(newIdx);
      const setInk = g => {
        ink.style.left = g.left + 'px';
        ink.style.right = Math.max(0, g.right) + 'px';
      };
      if (prevIdx >= 0 && prevIdx !== newIdx && prevIdx < tabBtns.length) {
        const from = geo(prevIdx);
        ink.style.transition = 'none';
        setInk(from);
        void ink.offsetWidth;
        const dir = newIdx > prevIdx ? 1 : -1;
        const lead = dir > 0 ? 'right' : 'left';
        const trail = dir > 0 ? 'left' : 'right';
        (window.requestAnimationFrame || ((fn) => setTimeout(fn, 0)))(() => {
          ink.style.transition = lead + ' .22s cubic-bezier(.5,0,.2,1), ' + trail + ' .46s cubic-bezier(.34,1.56,.64,1) .07s';
          setInk(to);
        });
      } else {
        ink.style.transition = 'none';
        setInk(to);
      }
    }
    settingsTabLastIndex = newIdx;
  }

  function renderAboutInfo(wrap) {
    const refs = allSchoolRefs();
    const meta = nationwideSchoolMeta();
    const libEntries = allLibraryEntries();
    const natTotal = meta.totalOrdinary || 2952;
    const provCnt = new Set(libEntries.map(r => r.prov).filter(Boolean)).size;
    const lineCnt = refs.filter(r => !r.custom && r.method && r.min != null).length;
    wrap.innerHTML =
      '<div class="card">' +
        '<div class="card-title">体训助手 v4.5</div>' +
        '<div class="d-callout d-info"><div class="d-ico">★</div><div class="d-body"><b>v4.5 更新：</b>① 应用图标升级为飘逸书法飘带运动 S（黑白风格）；② 教练界面去除「算分」算法模块（底部改为成绩/点名/我的 3 个入口，我的页也不再放入口），算分与学生专属提分计划只在学生版开放；③ 点名界面选中的班级自动固定并永久记忆，重启软件、切换页面后依然停留在该班级，班级重命名也会自动跟随。<br><b>v4.3 更新：</b>所有弹窗、日期日历、下拉选择弹层都可用系统返回键逐层关闭并留在当前页面，不再直接退回桌面；连续弹窗、嵌套弹层和设置页返回也同步处理。<br><b>v4.2 更新：</b>全部搜索支持拼音 / 首字母；所有日期界面统一为只读日期 + 应用内月历选择（不再使用系统日期弹窗）；全国院校库扩展到全国 31 个省级行政区、' + esc(natTotal) + ' 所普通高校名录（补充学校、城市、层次与 985/211/双一流标签；没有投档线数据的院校明确标注且不编造分数，支持自助补充）。<br><b>v4.1 更新：</b>顶部只显示当前「教练版 / 学生版」，不再可点切换（切换请到「我的」页）；重做三项成绩输入格；修复算分算法小格选中后文字不可见；测试日期关闭系统原生日期选择，仅使用应用内日历；班级/组别及所有下拉选择改为应用内底部弹窗。<br><b>v4.0 更新：</b>全新黑白视觉，顶部融入背景；应用图标改为 X 风格白色 S；移除点名红色提醒角标；底部导航、设置标签、按钮与弹窗加入粘滞拉伸、下划线滑动、果冻回弹与涟漪等动效。<br><b>v3.1 修复：</b>设置页按系统返回键会返回「我的」页面，不再直接退出应用；设置页内有弹窗时先关闭弹窗。<br><b>v3.0 更新：</b><b>① 布局精简</b>——名单管理与导入导出统一归入「我的 → 设置」（右上角齿轮可直达）；<b>② 教练/学生双界面</b>——「我的」页面切换，学生端含个人资料、本人三项与文化成绩、目标改善建议和算分器；<b>③ DawnUI 视觉标识</b>——关键提醒采用左侧粗色条提示框、描边胶囊徽标、呼吸状态点、进度连线与大数字指标卡，漏看关键信息更少；<b>④ 院校库全量化</b>；<b>⑤ 黑白运动图标</b>——冲刺奔跑人形融入田径弯道。</div></div>' +
      '</div>' +
      '<div class="card">' +
        '<div class="card-title">院校库收录口径（务必知悉）</div>' +
        '<div class="kpi-strip">' +
          '<div class="kpi-box k-blue"><div class="k-val">' + natTotal + '</div><div class="k-lbl">全国普通高校(所)</div></div>' +
          '<div class="kpi-box k-green"><div class="k-val">' + provCnt + '</div><div class="k-lbl">覆盖省级行政区(个)</div></div>' +
          '<div class="kpi-box k-amber"><div class="k-val">' + lineCnt + '</div><div class="k-lbl">2025投档线记录(条)</div></div>' +
        '</div>' +
        '<p class="small" style="margin:6px 0;line-height:1.65">• 数据来源：河南省教育考试院编印的《2024—2025 年河南省普通高校招生体育类专业录取情况统计表》官方原表，<b>2025 年体育类普通批首次投档最低分</b>（不是征集志愿降分线，也不是体育单招线）。</p>' +
        '<p class="small" style="margin:6px 0;line-height:1.65">• <b>河南省内本科</b>：收录在官方体育本科批首次投档表中全部 32 所招生高校（原 34 个招生代码，河师大中外合作、洛师中外合作已并入主校专业条目）。<b>不同专业算法不同</b>，例如：河南大学体教 5:5、足球运动专过文排；河南科技学院体教 5:5、社体 3:7；安阳师范/许昌学院 3:7；河南体育学院体教/社体文过专排（按方向代码列出最低线）；郑轻社体/新乡学院体教专过文排；郑西亚斯/郑工商等按原表比例逐项核对。</p>' +
        '<p class="small" style="margin:6px 0;line-height:1.65">• <b>河南省内专科</b>：收录官方体育高职专科批首次投档有分数的全部 45 所学校（原表 6276 许昌职院、6390 郑州黄河护理职院仅有 2024 记录、无 2025 首次投档分，故未编造分数列入），专科批官方统一使用 5:5 算法。兼招专科的本科院校（信阳农林、郑州科技、升达、郑州工程技术学院）在专科批次下单独列出。</p>' +
        '<p class="small" style="margin:6px 0;line-height:1.65">• <b>全国院校名录</b>：除上述 2025 河南体育类投档线外，同时收录教育部《全国高等学校名单》（截至 2026 年 6 月 17 日，经开源数据项目 cn-universities 整理，MIT License）中的全国 31 个省级行政区普通高校（本科 / 专科）校名、所在省份城市、办学层次与 985 / 211 / 双一流等标签。名录院校<b>不附带、不编造投档分</b>；可按卡片提示自行补充该校分数线后再设为目标。名录不含港澳台高校和军事院校。</p>' +
        '<p class="hint">提示：没出现在 2025 体育批首次投档表中的学校不代表永远不招体育生（也可能走征集或单招）；名录中暂无投档线的学校，可点卡片「补充该校分数线」或上方「添加全国任意大学分数线」自行录入后再设为目标。每年各校算法可能调整，填报以当年省考试院与高校章程为准。</p>' +
      '</div>' +
      '<div class="card">' +
        '<div class="card-title">河南体育 5 种投档算法速查</div>' +
        '<table class="score-table compact"><thead><tr><th>办法</th><th>综合分公式（满分750）</th></tr></thead><tbody>' +
        '<tr><td>专过文排（①）</td><td style="text-align:left">文化×1（专业过线后只看文化）</td></tr>' +
        '<tr><td>文化3:专业7（②）</td><td style="text-align:left">文化×0.3 + 专业×3.5</td></tr>' +
        '<tr><td>文化5:专业5（③）</td><td style="text-align:left">文化×0.5 + 专业×2.5（专科统一）</td></tr>' +
        '<tr><td>文化7:专业3（④）</td><td style="text-align:left">文化×0.7 + 专业×1.5</td></tr>' +
        '<tr><td>文过专排（⑤）</td><td style="text-align:left">专业×5（文化过线后只看专业）</td></tr>' +
        '</tbody></table>' +
        '<p class="hint mt8">近三年省控线参考：2026 本科历史文化368/物理356/专业108，专科文化179/179/专业92；2025 本科历史370/物理368/专业106，专科185/185/专业94。体育统考专业满分 150 分（三项各 50 分），本 App 内置原 Excel 的 99 档评分标准。</p>' +
      '</div>' +
      '<div class="card">' +
        '<div class="card-title">数据与隐私</div>' +
        '<p class="small" style="margin:0;line-height:1.6">完全离线使用，不需要联网和注册账号。所有数据只存在这台手机本机：教练名单库、学生个人档案与本人三项/文化记录分开存储。换手机或卸载前请先导出 Excel / 备份文件。拼音检索组件 pinyin-match（MIT License），全国院校名录整理自 cn-universities（MIT License）。</p>' +
      '</div>';
  }

  function openProfileModal() {
    const p = loadProfile();
    const body =
      '<label class="field-label">姓名</label><input type="text" id="pfName" value="' + esc(p.name) + '" placeholder="输入你的姓名">' +
      '<div class="row mt8">' +
        '<div class="grow"><label class="field-label">性别（决定评分表档位）</label><select id="pfGender"><option value="男"' + (p.gender === '男' ? ' selected' : '') + '>男</option><option value="女"' + (p.gender === '女' ? ' selected' : '') + '>女</option></select></div>' +
        '<div class="grow"><label class="field-label">首选科目</label><select id="pfTrack"><option value="物理类"' + (p.track === '物理类' ? ' selected' : '') + '>物理类</option><option value="历史类"' + (p.track === '历史类' ? ' selected' : '') + '>历史类</option></select></div>' +
      '</div>' +
      '<div class="row mt8">' +
        '<div class="grow"><label class="field-label">所在学校</label><input type="text" id="pfSchool" value="' + esc(p.school) + '" placeholder="如：安阳某中学"></div>' +
        '<div class="grow"><label class="field-label">班级</label><input type="text" id="pfClass" value="' + esc(p.className) + '" placeholder="如：高三(3)班"></div>' +
      '</div>' +
      '<p class="hint mt8">保存后，你的性别和首选科目会自动同步到体育算分器与目标提分计划。</p>' +
      '<div class="modal-actions"><button type="button" class="btn btn-light" id="pfCancel">取消</button><button type="button" class="btn btn-primary" id="pfSave">保存资料</button></div>';
    const box = openModal('编辑我的个人信息', body);
    $('#pfCancel', box).onclick = closeModal;
    $('#pfSave', box).onclick = () => {
      const np = {
        name: ($('#pfName', box).value || '').trim(),
        gender: $('#pfGender', box).value === '女' ? '女' : '男',
        track: $('#pfTrack', box).value === '历史类' ? '历史类' : '物理类',
        school: ($('#pfSchool', box).value || '').trim(),
        className: ($('#pfClass', box).value || '').trim()
      };
      lsSetJSON(PROFILE_KEY, np);
      const c = ui.calc;
      c.gender = np.gender; c.targetGender = np.gender;
      c.lineGroup = np.track; c.targetTrack = np.track;
      saveCalcState();
      closeModal();
      render();
      toast('个人资料已保存');
    };
  }

  // 把学生本人最新三项、文化成绩同步进算分器与目标计划；fromQuick=true 同时填充快速算分页
  function syncSelfToCalc(fromQuick) {
    const p = loadProfile();
    const sp = loadSelfSports()[0];
    const cu = loadSelfCult()[0];
    if (!sp && !cu) return false;
    const c = ui.calc;
    if (sp) {
      const vals = [sp.s100, sp.jump, sp.shot];
      c.targetS100 = vals[0] == null ? '' : String(vals[0]);
      c.targetJump = vals[1] == null ? '' : String(vals[1]);
      c.targetShot = vals[2] == null ? '' : String(vals[2]);
      if (fromQuick || !c.s100) c.s100 = c.targetS100;
      if (fromQuick || !c.jump) c.jump = c.targetJump;
      if (fromQuick || !c.shot) c.shot = c.targetShot;
    }
    if (cu) {
      c.targetCult = String(cu.score);
      if (fromQuick || !c.culture) c.culture = String(cu.score);
    }
    c.gender = p.gender; c.targetGender = p.gender;
    c.lineGroup = p.track; c.targetTrack = p.track;
    c.inputMode = 'items';
    saveCalcState();
    return true;
  }

  function selfSpPB(recs) {
    let b100 = null, bJ = null, bS = null, bT = null;
    recs.forEach(r => {
      if (r.s100 !== null && r.s100 > 0 && (b100 === null || r.s100 < b100)) b100 = r.s100;
      if (r.jump !== null && r.jump > 0 && (bJ === null || r.jump > bJ)) bJ = r.jump;
      if (r.shot !== null && r.shot > 0 && (bS === null || r.shot > bS)) bS = r.shot;
      if (r.total !== null && (bT === null || r.total > bT)) bT = r.total;
    });
    return { b100, bJ, bS, bT };
  }

  function buildSelfMonthCalHTML(monthStr, dateSet, selectedDate) {
    const parts = (monthStr || todayStr().slice(0, 7)).split('-').map(Number);
    const y = parts[0], m = parts[1];
    const first = new Date(y, m - 1, 1);
    const startOffset = first.getDay();
    const daysInMonth = new Date(y, m, 0).getDate();
    const tStr = todayStr();
    let cells = '';
    ['日', '一', '二', '三', '四', '五', '六'].forEach(w => {
      cells += '<div style="text-align:center;font-size:11px;font-weight:700;color:#8A8A8A;padding:4px 0">' + w + '</div>';
    });
    for (let i = 0; i < startOffset; i++) cells += '<div></div>';
    for (let d = 1; d <= daysInMonth; d++) {
      const ds = y + '-' + pad2(m) + '-' + pad2(d);
      const has = dateSet.has(ds);
      const sel = ds === selectedDate;
      const isT = ds === tStr;
      cells += '<button type="button" data-spday="' + ds + '" style="position:relative;border:' + (sel ? '2px solid var(--accent)' : '1px solid #F2F2F2') + ';background:' + (sel ? 'var(--accent-soft)' : (has ? 'var(--accent-soft)' : '#fff')) + ';color:' + (isT && !sel ? 'var(--accent-strong)' : '#0A0A0A') + ';font-weight:' + ((has || sel) ? '800' : '500') + ';border-radius:9px;padding:7px 0 9px;font-size:12px;cursor:pointer;font-family:inherit">' + d +
        (has ? '<span style="position:absolute;bottom:3px;left:50%;margin-left:-2.5px;width:5px;height:5px;border-radius:50%;background:var(--accent)"></span>' : '') + '</button>';
    }
    return '<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:8px">' +
      '<button type="button" class="btn btn-sm btn-light" id="selfCalPrev" style="padding:4px 12px">‹</button>' +
      '<span class="bold" style="font-size:14px">' + y + ' 年 ' + m + ' 月</span>' +
      '<button type="button" class="btn btn-sm btn-light" id="selfCalNext" style="padding:4px 12px">›</button></div>' +
      '<div style="display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px">' + cells + '</div>' +
      '<div class="small" style="color:#737373;margin-top:6px">蓝点表示当天有三项成绩记录，点日期可直接查看并修改。</div>';
  }

  function renderStudentHome(main) {
    const p = loadProfile();
    const c = ui.calc;
    // 未填目标输入框时，用最新个人成绩静默预填（不覆盖学生已手动改过的内容）
    const spAll = loadSelfSports();
    const cuAll = loadSelfCult();
    if (spAll.length || cuAll.length) {
      let touched = false;
      const sp0 = spAll[0], cu0 = cuAll[0];
      if (sp0) {
        if (!c.targetS100 && sp0.s100 != null) { c.targetS100 = String(sp0.s100); touched = true; }
        if (!c.targetJump && sp0.jump != null) { c.targetJump = String(sp0.jump); touched = true; }
        if (!c.targetShot && sp0.shot != null) { c.targetShot = String(sp0.shot); touched = true; }
      }
      if (cu0 && !c.targetCult) { c.targetCult = String(cu0.score); touched = true; }
      if (touched) saveCalcState();
    }

    // 目标学校下拉（按学校去重，分河南本科/河南专科/外省体育与师范）
    const trackNow = c.targetTrack || p.track || '物理类';
    const refsAll = allSchoolRefs();
    const seen = new Set();
    const schOptList = [];
    [['hnBk', '河南省内本科院校'], ['hnZk', '河南省内专科院校'], ['ext', '外省体育 / 师范院校']].forEach(([gkey, glabel]) => {
      const items = [];
      refsAll.forEach(r => {
        const b = r.batch || '本科';
        const k = r.school + '||' + b;
        if (seen.has(k)) return;
        let cat = r.prov !== '河南' ? 'ext' : (b === '专科' ? 'hnZk' : 'hnBk');
        if (cat !== gkey) return;
        const rSame = refsAll.find(x => x.school === r.school && (x.batch || '本科') === b && x.track === trackNow);
        const chosen = rSame || r;
        seen.add(k);
        items.push('<option value="' + esc(chosen.school + '||' + (chosen.batch || '本科')) + '">' + esc(chosen.school) + '（' + esc(ALGO_META[chosen.method].short) + '）</option>');
      });
      if (items.length) schOptList.push('<optgroup label="' + glabel + '">' + items.join('') + '</optgroup>');
    });

    const curRef = resolveTargetRef();
    const curTargetLabel = curRef ? curRef.school : (c.targetManualName || '自定义目标');

    let html = '';

    // 1. 个人信息卡
    html += '<div class="card">' +
      '<div class="row" style="justify-content:space-between;align-items:center;margin-bottom:10px">' +
        '<div class="card-title" style="margin:0">个人信息</div>' +
        '<button type="button" class="btn btn-sm btn-primary" id="stuEditProfileBtn">编辑资料</button>' +
      '</div>' +
      '<div class="profile-head">' +
        '<div class="avatar-box">' + esc(p.name ? p.name.slice(0, 1) : '我') + '</div>' +
        '<div class="grow"><div class="bold" style="font-size:19px">' + esc(p.name || '点右上角填写姓名') + '</div>' +
          '<div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:6px">' +
            '<span class="d-badge b-blue halo">' + esc(p.gender) + '</span>' +
            '<span class="d-badge b-soft">' + esc(p.track) + '</span>' +
            (p.school ? '<span class="d-badge b-soft">' + esc(p.school) + '</span>' : '') +
            (p.className ? '<span class="d-badge b-soft">' + esc(p.className) + '</span>' : '') +
          '</div>' +
        '</div>' +
      '</div>' +
      (p.name ? '' : '<div class="d-callout d-warn" style="margin:12px 0 0"><div class="d-ico">!</div><div class="d-body">还没有完善个人资料。填好姓名、性别和首选科目后，算分器会自动按你的性别查评分表、按你的科类核对省控线。</div></div>') +
    '</div>';

    // 2. 目标院校与改善建议卡
    html += '<div class="card" id="stuTargetAdviceCard">' +
      '<div class="card-title">我的目标院校与改善建议</div>' +
      '<label class="field-label">目标院校（按当前科类匹配，外省仅体育/师范）</label>' +
      '<select id="stuHomeTargetSel"><option value="__open_lib__"' + (curRef ? '' : ' selected') + '>自定义分数目标或去院校库挑选（当前：' + esc(curTargetLabel) + '）</option>' +
        schOptList.join('') + '</select>' +
      '<div style="margin:6px 0 8px">' +
        (curRef
          ? '<div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center"><span class="bold" style="font-size:15px">' + esc(curRef.school) + '</span><span class="d-badge ' + ((curRef.batch || '本科') === '专科' ? 'b-purple' : 'b-blue') + ' halo">' + (curRef.batch || '本科') + '批</span>' + methodBadge(curRef.method) + '</div>' +
            '<div class="small" style="margin-top:4px;color:#737373">' + esc(curRef.major) + ' · ' + esc(curRef.track) + '</div>'
          : '<div class="small">当前使用手动目标分：' + esc(c.targetManualScore || '—') + '</div>') +
      '</div>';

    const A = computeTargetAnalysis();
    if (A.ready) {
      const gapTxt = A.targetScore - A.curComp > 0 ? '差 ' + Scoring.fmtScore(Math.round((A.targetScore - A.curComp) * 10) / 10) : '已达标';
      html +=
        '<div class="kpi-strip">' +
          '<div class="kpi-box k-blue"><div class="k-val">' + A.curComp.toFixed(1) + '</div><div class="k-lbl">当前综合分</div></div>' +
          '<div class="kpi-box k-purple"><div class="k-val">' + A.targetScore.toFixed(1) + '</div><div class="k-lbl">目标分(含+' + A.buffer + '余量)</div></div>' +
          '<div class="kpi-box ' + (A.reached ? 'k-green' : 'k-amber') + '"><div class="k-val">' + gapTxt + '</div><div class="k-lbl">综合分差距</div></div>' +
        '</div>';
      if (A.cGateShort > 0 || A.pGateShort > 0) {
        html += '<div class="d-callout d-danger"><div class="d-ico">!</div><div class="d-body">' +
          (A.cGateShort > 0 ? '文化未过' + A.batch + '线（需≥' + A.cutC + '），至少要补 <b>' + A.cGateShort + ' 分</b>文化。' : '') +
          (A.pGateShort > 0 ? ' 专业未过' + A.batch + '线（需≥' + A.cutP + '），至少要补 <b>' + A.pGateShort + ' 分</b>专业。' : '') +
          '</div></div>';
      }
      if (A.reached) {
        html += '<div class="d-callout d-success"><div class="d-ico">✓</div><div class="d-body">你现在的成绩（综合 ' + A.curComp.toFixed(1) + '）已经达到目标要求！重点是稳住文化和专业，别掉出省控线。</div></div>';
      } else {
        html += '<div class="alloc-2col mt8">' +
          '<div class="alloc-box cult"><div class="small bold">文化课目标</div><div class="alloc-big">' + Math.round(A.cult) + ' → <span class="text-primary">' + A.C_target + '</span></div>' +
            '<div style="margin-top:5px"><span class="d-badge b-blue">需提升 +' + A.dC + ' 分</span></div></div>' +
          '<div class="alloc-box pro"><div class="small bold">专业统考总分目标</div><div class="alloc-big">' + A.curProInt + ' → <span class="text-primary">' + A.P_target + '</span></div>' +
            '<div style="margin-top:5px"><span class="d-badge b-purple">需提升 +' + A.dP + ' 分</span></div></div>' +
        '</div>' +
        '<div class="sub-h mt12">三项分别要提多少（按官方评分表精算）</div>' +
        A.alloc.items.map(it => {
          return '<div class="goal-item-card" style="margin-bottom:8px">' +
            '<div class="row" style="justify-content:space-between;align-items:center">' +
              '<span class="bold">' + (it.kind === 's100' ? '100米' : it.kind === 'jump' ? '立定跳远' : '铅球') + '</span>' +
              '<span class="role-pill ' + it.roleCls + '">' + it.role + '</span></div>' +
            '<div class="goal-raw-line" style="margin-top:4px">' + fmtItemRaw(it.kind, it.raw) + ' → <span class="text-primary">' + fmtItemRaw(it.kind, it.displayRaw) + '</span></div>' +
            '<div class="small" style="margin-top:2px"><b class="' + (it.gain > 0 ? 'text-primary' : 'text-green') + '">' + fmtImproveRaw(it.kind, it.raw, it.displayRaw) + '</b> · 单项 ' + Scoring.fmtScore(it.curS) + ' → ' + Scoring.fmtScore(it.realScore) + ' 分</div>' +
          '</div>';
        }).join('') +
        '<div class="d-callout d-success"><div class="d-ico">✓</div><div class="d-body">方案验证：调整后文化 <b>' + A.C_target + '</b> + 专业 <b>' + A.alloc.finalProInt + '</b> → 综合分 <b>' + A.predComp.toFixed(1) + '</b>（目标 ' + A.targetScore.toFixed(1) + '，' + (A.predComp >= A.targetScore - 1e-6 ? '✔ 可达到' : '接近目标') + '）。</div></div>';
      }
    } else {
      html += '<div class="d-callout d-info"><div class="d-ico">i</div><div class="d-body">在下方填好你的<b>100米、跳远、铅球</b>三项成绩并保存，再录入一次<b>文化成绩</b>并保存，这里会自动算出：目标综合分差多少、文化要提多少、专业要提多少、三项各提多少秒/厘米！</div></div>';
    }
    html += '<div class="btn-bar" style="margin-bottom:0">' +
      '<button type="button" class="btn btn-primary grow" id="stuSyncPlanBtn">用我最新成绩更新建议</button>' +
      '<button type="button" class="btn btn-light" id="stuGoFullPlan">完整训练计划</button>' +
    '</div></div>';

    // 3. 我的体育三项成绩卡（日历 + 录入 + PB + 历史）
    const dateSet = new Set(spAll.map(r => r.date));
    const curFormDate = ui.selfSpFormDate || todayStr();
    const recOnDay = spAll.find(r => r.date === curFormDate);
    const pb = selfSpPB(spAll);
    html += '<div class="card">' +
      '<div class="card-title">我的体育三项成绩</div>' +
      '<div class="kpi-strip k4">' +
        '<div class="kpi-box k-blue"><div class="k-val" style="font-size:18px">' + (pb.b100 === null ? '—' : pb.b100.toFixed(2)) + '</div><div class="k-lbl">100米最快</div></div>' +
        '<div class="kpi-box k-green"><div class="k-val" style="font-size:18px">' + (pb.bJ === null ? '—' : pb.bJ.toFixed(2)) + '</div><div class="k-lbl">跳远最远</div></div>' +
        '<div class="kpi-box k-purple"><div class="k-val" style="font-size:18px">' + (pb.bS === null ? '—' : pb.bS.toFixed(2)) + '</div><div class="k-lbl">铅球最远</div></div>' +
        '<div class="kpi-box k-amber"><div class="k-val" style="font-size:18px">' + (pb.bT === null ? '—' : Scoring.fmtScore(pb.bT)) + '</div><div class="k-lbl">总分最高</div></div>' +
      '</div>' +
      buildSelfMonthCalHTML(ui.selfCalMonth, dateSet, curFormDate) +
      '<div class="divider"></div>' +
      '<label class="field-label">测试日期</label><input type="date" id="selfSpDate" value="' + esc(curFormDate) + '">' +
      '<div class="col-3 mt8">' +
        '<div><label class="field-label">100米(秒)</label><input type="text" inputmode="decimal" id="selfSpS100" value="' + (recOnDay && recOnDay.s100 != null ? esc(recOnDay.s100) : '') + '" placeholder="12.1"></div>' +
        '<div><label class="field-label">跳远(米)</label><input type="text" inputmode="decimal" id="selfSpJump" value="' + (recOnDay && recOnDay.jump != null ? esc(recOnDay.jump) : '') + '" placeholder="2.65"></div>' +
        '<div><label class="field-label">铅球(米)</label><input type="text" inputmode="decimal" id="selfSpShot" value="' + (recOnDay && recOnDay.shot != null ? esc(recOnDay.shot) : '') + '" placeholder="10.2"></div>' +
      '</div>' +
      '<div id="selfSpPreview" style="margin-top:8px"></div>' +
      '<label class="field-label mt8">备注（选填）</label><input type="text" id="selfSpNote" value="' + esc(recOnDay ? (recOnDay.note || '') : '') + '" placeholder="如：校运会测试 / 考前模拟">' +
      '<button type="button" class="btn btn-primary btn-block mt8" id="selfSpSaveBtn">' + (recOnDay ? '更新这一天成绩' : '保存这一天成绩') + '</button>' +
      (spAll.length ? '<div class="sub-h mt12">历史记录（最近 8 条）</div>' + spAll.slice(0, 8).map(r =>
        '<div class="self-hist-row"><div class="grow"><b>' + esc(r.date) + '</b> · ' + (r.s100 != null ? r.s100 + '秒' : '—') + ' / ' + (r.jump != null ? r.jump + '米' : '—') + ' / ' + (r.shot != null ? r.shot + '米' : '—') + '<div class="small" style="color:#737373">专业得分：<b class="text-primary">' + (r.total == null ? '—' : r.total) + '</b>' + (r.note ? ' · ' + esc(r.note) : '') + '</div></div>' +
        '<button type="button" class="btn btn-sm btn-light" data-spdel="' + esc(r.id) + '" style="color:var(--red);padding:4px 8px">删</button></div>'
      ).join('') : '') +
    '</div>';

    // 4. 我的文化成绩卡
    const cuSorted = cuAll.slice().sort((a, b) => b.date.localeCompare(a.date));
    const lastCu = cuSorted[0], prevCu = cuSorted[1];
    let cuMax = null;
    cuSorted.forEach(r => { if (cuMax === null || r.score > cuMax) cuMax = r.score; });
    const cuDiff = lastCu && prevCu ? Math.round((lastCu.score - prevCu.score) * 10) / 10 : null;
    html += '<div class="card">' +
      '<div class="card-title">我的文化成绩</div>' +
      '<div class="kpi-strip">' +
        '<div class="kpi-box k-blue"><div class="k-val">' + (lastCu ? lastCu.score : '—') + '</div><div class="k-lbl">最近文化分</div></div>' +
        '<div class="kpi-box k-green"><div class="k-val">' + (cuMax === null ? '—' : cuMax) + '</div><div class="k-lbl">最高文化分</div></div>' +
        '<div class="kpi-box ' + (cuDiff !== null && cuDiff >= 0 ? 'k-green' : 'k-amber') + '"><div class="k-val" style="font-size:18px">' + (cuDiff === null ? '—' : (cuDiff >= 0 ? '+' : '') + cuDiff) + '</div><div class="k-lbl">较上次变化</div></div>' +
      '</div>' +
      '<label class="field-label">考试名称（如高三一模、二模）</label><input type="text" id="selfCuLabel" placeholder="如：高三第二次模拟">' +
      '<div class="mt8"><label class="field-label">考试日期</label><input type="date" id="selfCuDate" value="' + todayStr() + '"></div>' +
      '<div class="mt8"><label class="field-label">文化总分（满分750）</label><input type="text" inputmode="decimal" id="selfCuScore" placeholder="如 435"></div>' +
      '<button type="button" class="btn btn-primary btn-block mt8" id="selfCuSaveBtn">保存文化成绩</button>' +
      (cuSorted.length ? '<div class="sub-h mt12">文化成绩记录（最近 8 次）</div>' + cuSorted.slice(0, 8).map(r =>
        '<div class="self-hist-row"><div class="grow"><b>' + esc(r.date) + '</b> · ' + esc(r.label || '文化考试') + '</div>' +
          '<span class="d-badge b-blue">' + r.score + ' 分</span>' +
          '<button type="button" class="btn btn-sm btn-light" data-cudel="' + esc(r.id) + '" style="color:var(--red);padding:4px 8px">删</button></div>'
      ).join('') : '') +
    '</div>' +
    '<div class="card">' +
      '<div class="card-title">体育分数计算器</div>' +
      '<p class="small" style="margin:0 0 10px;color:#555555">学生界面同样保留完整的 5 种算法计算器、本专科省控线、全国院校库和目标计划，一键带入你最新录入的个人成绩。</p>' +
      '<button type="button" class="btn btn-outline btn-block" id="stuGoCalcBtn">去体育分数计算器</button>' +
    '</div>';

    main.innerHTML = html;

    // 事件绑定
    $('#stuEditProfileBtn', main).onclick = openProfileModal;
    const stSel = $('#stuHomeTargetSel', main);
    if (curRef) stSel.value = curRef.school + '||' + (curRef.batch || '本科');
    stSel.onchange = e => {
      const v = e.target.value;
      if (v === '__open_lib__') {
        c.subTab = curRef ? 'target' : 'library';
        saveCalcState(); setTab('calc');
        return;
      }
      const parts = v.split('||');
      const sch = parts[0], bt = parts[1] || '本科';
      const rr = refsAll.find(x => x.school === sch && (x.batch || '本科') === bt && x.track === c.targetTrack) ||
                 refsAll.find(x => x.school === sch && (x.batch || '本科') === bt);
      if (rr) {
        c.targetKey = rr.id; c.targetSchool = rr.school;
        if (rr.track === '历史类' || rr.track === '物理类') c.targetTrack = rr.track;
        saveCalcState(); render();
        toast('目标已设为：' + rr.school);
      }
    };
    $('#stuSyncPlanBtn', main).onclick = () => {
      syncSelfToCalc(true);
      render();
      toast('已同步本人最新三项与文化成绩并更新建议');
    };
    $('#stuGoFullPlan', main).onclick = () => {
      c.subTab = 'target';
      saveCalcState();
      setTab('calc');
    };
    $('#stuGoCalcBtn', main).onclick = () => {
      c.subTab = 'quick';
      saveCalcState();
      setTab('calc');
    };

    // 月历切换与选日
    const calPrev = $('#selfCalPrev', main), calNext = $('#selfCalNext', main);
    const shiftMonth = delta => {
      const ps = (ui.selfCalMonth || todayStr().slice(0, 7)).split('-').map(Number);
      const dt = new Date(ps[0], ps[1] - 1 + delta, 1);
      ui.selfCalMonth = dt.getFullYear() + '-' + pad2(dt.getMonth() + 1);
      render();
    };
    if (calPrev) calPrev.onclick = () => shiftMonth(-1);
    if (calNext) calNext.onclick = () => shiftMonth(1);
    $$('[data-spday]', main).forEach(b => b.onclick = () => {
      ui.selfSpFormDate = b.dataset.spday;
      render();
    });

    const updateSpPreview = () => {
      const box = $('#selfSpPreview', main);
      if (!box) return;
      const v1 = $('#selfSpS100', main).value, v2 = $('#selfSpJump', main).value, v3 = $('#selfSpShot', main).value;
      const sc = Scoring.calcAll(v1, v2, v3, p.gender);
      const hasAny = v1.trim() || v2.trim() || v3.trim();
      if (!hasAny) { box.innerHTML = ''; return; }
      box.innerHTML = '<div class="d-callout d-info" style="margin:0;padding:8px 10px"><div class="d-body">按 ' + esc(p.gender) + ' 生标准：单项分 ' + (sc.s100 == null ? '—' : sc.s100) + ' + ' + (sc.jump == null ? '—' : sc.jump) + ' + ' + (sc.shot == null ? '—' : sc.shot) + ' = 专业总分 <b style="font-size:16px;color:var(--accent-strong)">' + (sc.total == null ? '—' : sc.total) + '</b> / 150</div></div>';
    };
    ['#selfSpS100', '#selfSpJump', '#selfSpShot'].forEach(sel => $(sel, main).addEventListener('input', updateSpPreview));
    updateSpPreview();
    $('#selfSpDate', main).onchange = e => {
      ui.selfSpFormDate = e.target.value || todayStr();
      if (ui.selfSpFormDate.slice(0, 7) !== ui.selfCalMonth) ui.selfCalMonth = ui.selfSpFormDate.slice(0, 7);
      render();
    };
    $('#selfSpSaveBtn', main).onclick = () => {
      const dt = $('#selfSpDate', main).value || todayStr();
      const s100 = Scoring.toNum($('#selfSpS100', main).value), jump = Scoring.toNum($('#selfSpJump', main).value), shot = Scoring.toNum($('#selfSpShot', main).value);
      if (s100 === null && jump === null && shot === null) { toast('至少填写一项成绩'); return; }
      if ((s100 !== null && s100 <= 0) || (jump !== null && jump <= 0) || (shot !== null && shot <= 0)) { toast('成绩数值请填正数，未测的项目留空'); return; }
      const sc = Scoring.calcAll(s100, jump, shot, p.gender);
      const list = loadSelfSports().filter(r => r.date !== dt);
      list.push({ id: uid(), date: dt, s100, jump, shot, total: sc.total, note: $('#selfSpNote', main).value.trim() });
      list.sort((a, b) => b.date.localeCompare(a.date));
      lsSetJSON(SELF_SPORTS_KEY, list);
      ui.selfSpFormDate = dt;
      ui.selfCalMonth = dt.slice(0, 7);
      syncSelfToCalc(false);
      render();
      toast('已保存 ' + dt + ' 三项成绩');
    };
    $$('[data-spdel]', main).forEach(b => b.onclick = () => {
      const id = b.dataset.spdel;
      confirmBox('删除记录', '确定删除这一天的三项成绩记录吗？', '删除', true).then(ok => {
        if (!ok) return;
        lsSetJSON(SELF_SPORTS_KEY, loadSelfSports().filter(r => r.id !== id));
        render(); toast('已删除');
      });
    });

    $('#selfCuSaveBtn', main).onclick = () => {
      const score = Scoring.toNum($('#selfCuScore', main).value);
      if (score === null || score < 0 || score > 750) { toast('请填写 0~750 之间的文化总分'); $('#selfCuScore', main).focus(); return; }
      const dt = $('#selfCuDate', main).value || todayStr();
      const label = ($('#selfCuLabel', main).value || '').trim() || '文化考试';
      const list = loadSelfCult();
      list.push({ id: uid(), date: dt, score: Math.round(score * 10) / 10, label });
      list.sort((a, b) => b.date.localeCompare(a.date));
      lsSetJSON(SELF_CULT_KEY, list);
      ui.calc.targetCult = String(Math.round(score * 10) / 10);
      ui.calc.culture = String(Math.round(score * 10) / 10);
      saveCalcState();
      render();
      toast('文化成绩已保存');
    };
    $$('[data-cudel]', main).forEach(b => b.onclick = () => {
      const id = b.dataset.cudel;
      confirmBox('删除文化记录', '确定删除这条文化成绩记录吗？', '删除', true).then(ok => {
        if (!ok) return;
        lsSetJSON(SELF_CULT_KEY, loadSelfCult().filter(r => r.id !== id));
        render(); toast('已删除');
      });
    });
  }


  // ---------- 软键盘弹出时自动把输入框移到屏幕中部 ----------
  function isTextInput(el) {
    return !!(el && el.matches && el.matches('input[type="text"], input[type="number"], input[type="search"], input:not([type]), textarea'));
  }
  function updateViewportVars() {
    const vv = window.visualViewport;
    const h = vv ? vv.height : (window.innerHeight || 800);
    const t = vv ? (vv.offsetTop || 0) : 0;
    document.documentElement.style.setProperty('--vvh', h + 'px');
    document.documentElement.style.setProperty('--vvt', t + 'px');
  }
  function scrollInputIntoMiddle(el) {
    if (!el || !el.isConnected) return;
    const vv = window.visualViewport;
    const vh = vv ? vv.height : (window.innerHeight || 800);
    const vt = vv ? (vv.offsetTop || 0) : 0;
    const target = el.closest('.score-inputs') || el.closest('.col-3') || el;
    const modalBox = el.closest('.modal-box');
    if (modalBox) {
      const boxRect = modalBox.getBoundingClientRect();
      const tRect = target.getBoundingClientRect();
      const boxH = modalBox.clientHeight || boxRect.height || vh;
      const relTop = tRect.top - boxRect.top + (modalBox.scrollTop || 0);
      const nextTop = Math.max(0, relTop - boxH * 0.32);
      try { modalBox.scrollTo({ top: nextTop, behavior: 'smooth' }); } catch (e) { modalBox.scrollTop = nextTop; }
      if (boxRect.top < vt - 2 || boxRect.bottom > vt + vh + 2) {
        try { window.scrollTo({ top: Math.max(0, (window.scrollY || 0) + boxRect.top - vt), behavior: 'smooth' }); } catch (e) {}
      }
    } else {
      const rect = target.getBoundingClientRect();
      const desiredTop = vt + vh * 0.36;
      const dy = rect.top - desiredTop;
      if (Math.abs(dy) > 10) {
        try { window.scrollTo({ top: Math.max(0, (window.scrollY || window.pageYOffset || 0) + dy), behavior: 'smooth' }); } catch (e) {}
      }
    }
  }
  function scheduleKbCenter(el) {
    ui.kbTimers.forEach(t => clearTimeout(t));
    ui.kbTimers = [120, 320, 600].map(ms => setTimeout(() => {
      if (document.activeElement === el || (el.isConnected && el.matches(':focus'))) scrollInputIntoMiddle(el);
    }, ms));
  }

  document.addEventListener('focusin', e => {
    if (isTextInput(e.target)) {
      ui.kbLastFocusAt = Date.now();
      document.body.classList.add('kb-open');
      scheduleKbCenter(e.target);
    }
  });
  document.addEventListener('focusout', () => {
    setTimeout(() => {
      if (!isTextInput(document.activeElement)) document.body.classList.remove('kb-open');
    }, 160);
  });
  updateViewportVars();
  ui.baseVH = (window.visualViewport ? window.visualViewport.height : (window.innerHeight || 800));
  function onViewportResize() {
    updateViewportVars();
    const vh = window.visualViewport ? window.visualViewport.height : (window.innerHeight || 800);
    ui.baseVH = Math.max(ui.baseVH || 0, vh);
    // 键盘收起后可视高度恢复，立即清除键盘标记（兼容返回手势收起键盘不失焦的情况）
    if (vh >= ui.baseVH - 90) {
      document.body.classList.remove('kb-open');
      return;
    }
    if (Date.now() - (ui.kbLastFocusAt || 0) < 1200 && isTextInput(document.activeElement)) {
      document.body.classList.add('kb-open');
      clearTimeout(ui.kbResizeTimer);
      const active = document.activeElement;
      ui.kbResizeTimer = setTimeout(() => { if (document.activeElement === active) scrollInputIntoMiddle(active); }, 90);
    }
  }
  window.addEventListener('resize', onViewportResize);
  if (window.visualViewport && window.visualViewport.addEventListener) {
    window.visualViewport.addEventListener('resize', onViewportResize);
  }

  // ---------- 启动 ----------
  // DawnUI「Ripple Pad」：可点控件按下时从触点扩散一圈涟漪
  document.addEventListener('pointerdown', e => {
    const target = e.target && e.target.closest ? e.target.closest('.btn, .chip, .chip-btn, .algo-opt, .algo-chip, .role-opt, .set-row, .att-btn, .modal-close, .role-top-btn, .icon-top-btn, .cal-nav, .select-trigger, .sheet-option, .sheet-close') : null;
    if (!target || target.disabled) return;
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const rect = target.getBoundingClientRect();
    const size = Math.max(rect.width, rect.height) * 1.45;
    const ink = document.createElement('span');
    ink.className = 'ripple-ink';
    ink.style.width = ink.style.height = size + 'px';
    ink.style.left = (e.clientX - rect.left - size / 2) + 'px';
    ink.style.top = (e.clientY - rect.top - size / 2) + 'px';
    target.classList.add('ripple-host');
    target.appendChild(ink);
    ink.addEventListener('animationend', () => { if (ink.parentNode) ink.parentNode.removeChild(ink); }, { once: true });
  }, { passive: true });

  $('#headerSaveBtn').onclick = () => {
    clearTimeout(ui.autoSaveTimer);
    saveEntryDraft(true);
    const btn = $('#headerSaveBtn');
    if (btn && btn.animate) {
      btn.animate([
        { transform: 'scale(1)' },
        { transform: 'scale(.9, .86)' },
        { transform: 'scale(1.05, 1.09)' },
        { transform: 'scale(1)' }
      ], { duration: 440, easing: 'cubic-bezier(.34,1.56,.64,1)' });
    }
  };
  $('#headerSettingsBtn').onclick = () => openSettings(ui.settingsTab === 'about' ? 'roster' : (ui.settingsTab || 'roster'));
  $('#headerBackBtn').onclick = () => leaveSettings();
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) {
      clearTimeout(ui.autoSaveTimer);
      saveEntryDraft(false);
      saveDB();
    }
  });
  window.addEventListener('pagehide', () => {
    clearTimeout(ui.autoSaveTimer);
    saveEntryDraft(false);
    saveDB();
  });

  loadDB();
  render();
})();
