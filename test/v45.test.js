// v4.5 专项测试：1) 教练端彻底去除算分算法（仅学生版可用） 2) 点名班级固定记忆（切页/重启/改名后仍保持）
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const root = path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'www', 'index.html'), 'utf8');
const SCRIPTS = ['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'];

function boot(seedStorage) {
  const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
  const w = dom.window;
  w.scrollTo = () => {};
  w.HTMLElement.prototype.scrollTo = function () {};
  w.requestAnimationFrame = cb => w.setTimeout(cb, 0);
  if (seedStorage) Object.keys(seedStorage).forEach(k => w.localStorage.setItem(k, seedStorage[k]));
  SCRIPTS.forEach(f => w.eval(fs.readFileSync(path.join(root, 'www', f), 'utf8')));
  return w;
}
function dumpLS(w) {
  const o = {};
  for (let i = 0; i < w.localStorage.length; i++) { const k = w.localStorage.key(i); o[k] = w.localStorage.getItem(k); }
  return o;
}
function assert(cond, msg) { if (!cond) { console.error('V45 TEST FAIL:', msg); process.exit(1); } }
function changeVal(w, el, v) { el.value = v; el.dispatchEvent(new w.Event('change', { bubbles: true })); }

setTimeout(() => {
  try {
    const w1 = boot(null);
    const d1 = w1.document;
    const $1 = s => d1.querySelector(s);
    const $$1 = s => Array.from(d1.querySelectorAll(s));

    // ============ 1. 教练端算分模块彻底移除 ============
    assert($1('#headerRoleBtn').textContent === '教练版', 'starts in coach role');
    assert($$1('#bottomNav .nav-item').length === 3, 'coach bottom nav has exactly 3 items');
    assert(!$1('#bottomNav [data-tab="calc"]'), 'coach bottom nav has NO calc button');
    assert($1('#bottomNav [data-tab="scores"]') && $1('#bottomNav [data-tab="attendance"]') && $1('#bottomNav [data-tab="me"]'), 'coach tabs are 成绩/点名/我的');

    $1('#bottomNav [data-tab="me"]').click();
    assert(!$1('#myGoCalc') && !d1.querySelector('#myGoCalc'), 'coach My page has no 体育分数计算器 entry row');
    assert(d1.querySelector('#appMain').textContent.includes('2028新政策'), 'coach overview explains 2028 3+1 policy');

    // v4.7：学生端同样移除算法与院校推荐，仅保留个人档案/记录分数/文化分数/我的
    $1('[data-setrole="student"]').click();
    assert(w1.localStorage.getItem('tixun_role_v1') === 'student', 'student role persisted');
    assert(!$1('#bottomNav [data-tab="calc"]') && !d1.querySelector('#stuGoCalcBtn'), 'student bottom nav has NO 算分');
    assert($1('#bottomNav [data-tab="stuProfile"]') && $1('#bottomNav [data-tab="stuSports"]') && $1('#bottomNav [data-tab="stuCult"]'), 'student tabs are 个人档案/记录分数/文化分数');
    assert(!d1.querySelector('#stuTargetAdviceCard') && !d1.querySelector('#stuHomeTargetSel'), 'student profile has NO school recommendation card');
    $1('#bottomNav [data-tab="stuSports"]').click();
    assert(!d1.querySelector('#calcMainScore') && !d1.querySelector('#stuTargetAdviceCard'), 'student record page has no calculator');
    $1('#bottomNav [data-tab="stuCult"]').click();
    assert(!!$1('#selfCuSaveBtn') && !d1.querySelector('#calcMainScore'), 'student culture page renders cleanly');

    $1('[data-tab="me"]').click();
    $1('[data-setrole="coach"]').click();
    assert($1('#headerRoleBtn').textContent === '教练版' && !$1('#calcMainScore'), 'switch back to coach lands cleanly on coach interface');

    // ============ 2. 点名班级固定记忆 ============
    // 录入 2 个班级共 4 名学生
    $1('#headerSettingsBtn').click();
    function addStu(name, gender, group) {
      $1('#btnAddStu').click();
      $1('#stuFName').value = name; $1('#stuFGender').value = gender; $1('#stuFGroup').value = group;
      $1('#stuFOk').click();
    }
    addStu('张一', '男', '体训A班');
    addStu('张二', '男', '体训A班');
    addStu('李一', '男', '体训B班');
    addStu('李二', '女', '体训B班');

    $1('#bottomNav [data-tab="attendance"]').click();
    assert($1('#attGroup').value === '__ALL__', 'fresh install attendance defaults to all classes');

    // 用真实底部弹窗下拉手势切换到「体训B班」
    const trig = $1('#attGroup')._tixunTrigger || $1('#attGroup').nextElementSibling;
    assert(trig && trig.classList.contains('select-trigger'), 'attendance class select uses bottom-sheet trigger');
    trig.click();
    const optB = $$1('#selectSheetRoot .sheet-option').find(b => b.textContent.trim() === '体训B班');
    assert(optB, 'bottom sheet shows 体训B班 option');
    optB.click();

    assert($1('#attGroup').value === '体训B班', 'class select updated to 体训B班');
    assert(w1.localStorage.getItem('tixun_att_group_v1') === '体训B班', 'selected attendance class saved to localStorage');
    assert(d1.querySelector('#attGroup').nextElementSibling.querySelector('.select-label').textContent === '体训B班', 'visible select trigger label shows 体训B班');
    const namesShown = $$1('#attRows .att-item .bold').map(e => e.textContent);
    assert(namesShown.length === 2 && namesShown.includes('李一') && namesShown.includes('李二'), 'only 体训B班 students shown in roster list');

    // 标记其中 1 人出勤，再切换到成绩页再切回来，班级不丢
    $1('#attRows .att-item .att-btn').click();
    $1('#bottomNav [data-tab="scores"]').click();
    $1('#bottomNav [data-tab="attendance"]').click();
    assert($1('#attGroup').value === '体训B班' && $$1('#attRows .att-item').length === 2, 'switching away & back keeps fixed class');

    // 模拟彻底关闭软件（新 JSDOM + 携带 localStorage 重启）→ 进入点名页自动就是体训B班
    const w2 = boot(dumpLS(w1));
    const d2 = w2.document;
    const $2 = s => d2.querySelector(s);
    assert($2('#headerRoleBtn').textContent === '教练版', 'restarted app still coach role');
    $2('#bottomNav [data-tab="attendance"]').click();
    assert($2('#attGroup').value === '体训B班', 'after full app restart, attendance auto-selects previously chosen class');
    assert(d2.querySelector('#attGroup').nextElementSibling.querySelector('.select-label').textContent === '体训B班', 'after restart visible label shows fixed class (not 全部班级)');
    assert(d2.querySelectorAll('#attRows .att-item').length === 2, 'after restart roster rows belong to fixed class');

    // 班级重命名后：记忆跟随新班级名，重启依然是新名字
    $2('#headerSettingsBtn').click();
    if ($2('#setTabRoster')) $2('#setTabRoster').click();
    $2('#btnGroupRename').click();
    changeVal(w2, $2('#rnOld'), '体训B班');
    $2('#rnNew').value = '高三冲刺B班';
    $2('#rnOk').click();
    assert(w2.localStorage.getItem('tixun_att_group_v1') === '高三冲刺B班', 'after class rename, saved attendance class follows new name');
    const w3 = boot(dumpLS(w2));
    const d3 = w3.document;
    d3.querySelector('#bottomNav [data-tab="attendance"]').click();
    assert(d3.querySelector('#attGroup').value === '高三冲刺B班', 'after rename + another restart, attendance class is 高三冲刺B班');

    // 若记忆的班级被删除（名单里已不存在），安全回退到全部班级而不显示空列表错乱
    const seedDel = dumpLS(w3);
    const dbObj = JSON.parse(seedDel['tixun_assistant_db_v1']);
    dbObj.students.forEach(st => { if (st.group === '高三冲刺B班') st.group = '体训A班'; });
    seedDel['tixun_assistant_db_v1'] = JSON.stringify(dbObj);
    const w4 = boot(seedDel);
    w4.document.querySelector('#bottomNav [data-tab="attendance"]').click();
    assert(w4.document.querySelector('#attGroup').value === '__ALL__', 'deleted remembered class safely falls back to 全部班级');

    // 关于页显示当前版本 v4.6（并保留 v4.5 更新日志）
    w4.document.querySelector('#headerSettingsBtn').click();
    w4.document.querySelector('#setTabAbout').click();
    assert(w4.document.querySelector('#appMain').textContent.includes('体训助手 v4.8') && w4.document.querySelector('#appMain').textContent.includes('v4.8 更新'), 'About page shows v4.7 title and keeps changelog');

    console.log('v4.5 coach-calc-removal & sticky-attendance-class tests passed.');
    process.exit(0);
  } catch (e) {
    console.error('v45.test ERROR:', e && e.stack || e);
    process.exit(1);
  }
}, 50);
