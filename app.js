(function () {
  'use strict';

  var LS_KEY = 'pe_test_assistant_v2';       // 沿用旧 key，老数据能自动迁移
  var CAP_CLASSES = Infinity;                 // 班数上限已彻底取消（保留仅为兼容，勿改回有限数字）
  var CAP_STUDENTS = Infinity;                // 每班人数上限已彻底取消（保留仅为兼容，勿改回有限数字）
  var P = window.Projects;

  /* ---------- Excel 解析库懒加载（只在导入 Excel 时下载，首屏更快） ---------- */
  var xlsxLoading = null;
  function ensureXLSX(cb) {
    if (typeof XLSX !== 'undefined') { cb(); return; }
    if (xlsxLoading) { xlsxLoading.push(cb); return; }
    xlsxLoading = [cb];
    var s = document.createElement('script');
    s.src = 'vendor/xlsx.full.min.js';
    s.async = true;
    s.onload = s.onerror = function () {
      var list = xlsxLoading; xlsxLoading = null;
      list.forEach(function (f) { try { f(); } catch (e) {} });
    };
    document.head.appendChild(s);
  }

  var $ = function (id) { return document.getElementById(id); };
  var DB, running = false, startTs = 0, rafId = null;
  var undoStack = [];
  var expanded = {};        // 名单页展开了成绩的学生
  var pickQuery = '';       // 点名区搜索
  var showDone = false;     // 是否显示已记录的人
  var allMode = 'best';     // 总表：best 最好 / last 最近
  var modalResolve = null;

  var MARKS = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'.split('');

  /* ================= 基础工具 ================= */

  /* 计入总分的 5 个项目：男生（50米、1000米、立定跳远、坐位体前屈、引体向上）
   * 女生（50米、800米、立定跳远、坐位体前屈、仰卧起坐）；未测按 0 分 */
  var TOTAL_PIDS = {
    '男': ['sprint50', 'run1000', 'longjump', 'sitreach', 'pullup'],
    '女': ['sprint50', 'run800', 'longjump', 'sitreach', 'situp']
  };

  /* 班数、人数限制已彻底取消：以下检查一律放行，保留函数签名只为兼容原有调用点 */
  function classLimitHit(extraNames) { return false; }
  function overClassLimit(names) { return false; }

  /** 可再建的班数：无上限 */
  function classRoom(exceptNames) { return Infinity; }

  /** 导入失败要说清楚：弹窗（不会一闪就没）+ 名单页也留一行 */
  function importFail(title, body) {
    try { setMsg(String(body).replace(/<[^>]+>/g, ''), 'err'); } catch (e) {}
    try {
      ask({ title: title || '导入没成功', body: body, ok: '知道了', cancel: '关闭' });
    } catch (e) {
      try { toast(title || '导入没成功'); } catch (e2) {}
    }
  }

  /** 刚清空后本机会留一个空班。它没有学生也没有成绩，新建/导入时直接改名接管，
   *  不需要额外建班、也不会多出一个空班。顺便把多出来的空班收掉（空班删掉不丢数据）。 */
  function takeEmptyClass(name, grade) {
    var e = (DB.classes || []).filter(function (c) { return !(c.students || []).length; })[0];
    if (!e) return null;
    e.name = name;
    var g = parseGradeFromName(name).grade || grade;
    if (g) e.grade = g;
    DB.classes = DB.classes.filter(function (c) { return c === e || (c.students || []).length > 0; });
    return e;
  }
  /* 人数上限已彻底取消：一律放行 */
  function overStudentLimit(n) { return false; }

  function uid() { return 's' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
  function cid() { return 'c' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }
  function pad2(n) { return String(n).padStart(2, '0'); }
  function mark(i) { return MARKS[i] || (Number(i) + 1) + '.'; }

  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c];
    });
  }

  function today() {
    var d = new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
  }

  function vibrate(v) {
    try { if (navigator.vibrate) navigator.vibrate(v); } catch (e) {}
  }

  function fmtClock(sec) {
    if (sec == null) return '00:00.000';
    var ms = Math.round(sec * 1000);
    var m = Math.floor(ms / 60000), s = Math.floor(ms % 60000 / 1000), t = ms % 1000;
    return pad2(m) + ':' + pad2(s) + '.' + String(t).padStart(3, '0');
  }

  function toast(msg) {
    var el = $('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('on');
    clearTimeout(el._t);
    el._t = setTimeout(function () { el.classList.remove('on'); }, 1700);
  }

  function byNo(a, b) {
    return String(a.no == null ? '' : a.no).localeCompare(String(b.no == null ? '' : b.no), 'zh', { numeric: true });
  }

  /* ================= 数据模型 =================
   * DB = {
   *   v: 5,
   *   activeId: 当前班级,
   *   activeProject: 当前项目 id,
   *   classes: [ {
   *     id, name, gender: '男'|'女',
   *     students: [ { id, no, name, gender,
   *                   scores: { 项目id: [ { v, round, date, foul, order } ] } } ],
   *     proj: { 项目id: { splits:[], usedSplits, round } }   // 每个项目各一套计时状态
   *   } ]
   * }
   *
   * 成绩「写入即入库」：一确认就追加到学生的 scores 里，不靠「结束本轮」才保存，
   * 忘了点结束也不会丢数据。本轮成绩 = round 等于当前轮次的那条记录。
   */

  function newProjState() {
    return { splits: [], usedSplits: 0, round: 1 };
  }

  function newClass(name) {
    var c = { id: cid(), name: name || '新班级', gender: '男', grade: 2, students: [], proj: {} };
    P.IDS.forEach(function (pid) { c.proj[pid] = newProjState(); });
    return c;
  }

  var SURNAME = '张李王刘陈杨黄赵周吴徐孙马朱胡林郭何高罗郑梁谢宋唐许韩冯'.split('');
  var GIVEN = ['子豪', '昊然', '梓轩', '宇泽', '嘉豪', '天成', '子骞', '明轩', '雨萱', '思颖', '静怡', '欣悦',
    '浩然', '一诺', '子涵', '雨泽', '若曦', '晨曦', '俊杰', '雅雯'];

  function demoStudents(seed) {
    var out = [];
    for (var i = 0; i < 12; i++) {
      var name = SURNAME[(seed * 5 + i) % SURNAME.length] + GIVEN[(seed * 7 + i) % GIVEN.length];
      var base = +(7.6 + i * 0.18 + seed * 0.15).toFixed(2);
      var n = 3 + ((i + seed) % 4);
      var hist = [];
      for (var k = 0; k < n; k++) {
        var d = (k === n - 1) ? 0 : 0.02 * ((k * 3 + i) % 5);
        hist.push({ v: +(base + d).toFixed(3), round: 0, date: '', foul: false });   // 0 = 往期成绩，不算进当前轮
      }
      out.push({
        id: uid(), no: pad2(i + 1), name: name,
        gender: i < 6 ? '男' : '女',
        scores: { sprint50: hist }
      });
    }
    return out;
  }

  function defaultDB() {
    // 只在"这台设备第一次打开、本机什么都没有"时用到。
    // 现在数据在云端共用一份，所以给一个空班（示例班会被推上云，反而搅乱别人的名单）。
    var a = newClass('一班');
    return { v: 5, activeId: a.id, activeProject: 'sprint50', classes: [a] };
  }

  function cleanRec(r) {
    if (!r || typeof r.v !== 'number' || !isFinite(r.v)) return null;
    var o = { v: r.v, round: r.round > 0 ? r.round : 1, date: String(r.date || ''), foul: !!r.foul };
    if (typeof r.order === 'number' && r.order >= 0) o.order = r.order;
    return o;
  }

  function normalizeStudent(s) {
    s = s || {};
    s.id = s.id || uid();
    s.no = String(s.no == null ? '' : s.no);
    s.name = String(s.name || '').trim();
    s.gender = s.gender === '女' ? '女' : '男';
    if (!s.scores || typeof s.scores !== 'object') s.scores = {};

    // v4 及更早：history / lastTime 是 50 米的成绩 → 搬进 scores.sprint50
    if (!s.scores.sprint50) {
      var hist = [];
      if (Array.isArray(s.history)) {
        s.history.forEach(function (h) {
          if (h && typeof h.t === 'number') hist.push({ v: h.t, round: h.round || 1, date: String(h.date || ''), foul: false });
        });
      }
      if (!hist.length && typeof s.lastTime === 'number' && isFinite(s.lastTime)) {
        hist.push({ v: s.lastTime, round: 1, date: '', foul: false });
      }
      if (hist.length) s.scores.sprint50 = hist;
    }

    Object.keys(s.scores).forEach(function (pid) {
      var arr = Array.isArray(s.scores[pid]) ? s.scores[pid] : [];
      s.scores[pid] = arr.map(cleanRec).filter(Boolean);
      if (!s.scores[pid].length) delete s.scores[pid];
    });

    delete s.history;
    delete s.lastTime;
    return s;
  }

  function normalizeClass(c, fallbackName) {
    c = c || {};
    c.id = c.id || cid();
    c.name = String(c.name || fallbackName || '班级');
    c.gender = c.gender === '女' ? '女' : '男';
    c.grade = (c.grade === 1 || c.grade === 2 || c.grade === 3) ? c.grade : 2;   // 1=初一 2=初二 3=初三
    c.students = (Array.isArray(c.students) ? c.students : [])
      .filter(function (s) { return s && String(s.name || '').trim(); })
      .map(normalizeStudent);

    c.proj = (c.proj && typeof c.proj === 'object') ? c.proj : {};

    // v4 及更早：班级级的 session / splits / round 都是 50 米这一项的
    var legacy = null;
    if (c.round != null || Array.isArray(c.splits) || (c.session && typeof c.session === 'object')) {
      legacy = {
        round: c.round > 0 ? c.round : 1,
        splits: Array.isArray(c.splits) ? c.splits.filter(function (x) { return typeof x === 'number'; }) : [],
        usedSplits: (typeof c.usedSplits === 'number' && c.usedSplits >= 0) ? c.usedSplits : 0,
        session: (c.session && typeof c.session === 'object') ? c.session : {}
      };
    }

    P.IDS.forEach(function (pid) {
      var st = c.proj[pid];
      c.proj[pid] = {
        splits: Array.isArray(st && st.splits) ? st.splits.filter(function (x) { return typeof x === 'number'; }) : [],
        usedSplits: (st && typeof st.usedSplits === 'number' && st.usedSplits >= 0) ? st.usedSplits : 0,
        round: (st && st.round > 0) ? st.round : 1
      };
    });

    if (legacy) {
      var sp = c.proj.sprint50;
      if (legacy.round > sp.round) sp.round = legacy.round;
      if (!sp.splits.length && legacy.splits.length) sp.splits = legacy.splits;
      if (legacy.usedSplits > sp.usedSplits) sp.usedSplits = legacy.usedSplits;
      // 上一轮没点完名字的冲线记录也搬进成绩里，别丢
      Object.keys(legacy.session).forEach(function (sid) {
        var r = legacy.session[sid];
        if (!r || typeof r.t !== 'number') return;
        var s = c.students.filter(function (x) { return x.id === sid; })[0];
        if (!s) return;
        var arr = s.scores.sprint50 = s.scores.sprint50 || [];
        var dup = arr.some(function (o) { return Math.abs(o.v - r.t) < 1e-6; });
        if (dup) return;
        var rec = { v: r.t, round: sp.round, date: '', foul: !!r.foul };
        if (typeof r.order === 'number') rec.order = r.order;
        arr.push(rec);
      });
    }

    delete c.session;
    delete c.splits;
    delete c.usedSplits;
    delete c.round;
    delete c.lastRound;
    delete c.groupsBy;
    delete c.gIdxBy;
    delete c.groups;
    delete c.gIdx;
    return c;
  }

  function migrate(d) {
    if (!d || typeof d !== 'object') return defaultDB();

    if (Array.isArray(d.classes) && d.classes.length) {
      d.classes = d.classes.map(function (c, i) { return normalizeClass(c, '班级' + (i + 1)); });
      if (!d.classes.some(function (c) { return c.id === d.activeId; })) d.activeId = d.classes[0].id;
      if (!P.has(d.activeProject)) d.activeProject = 'sprint50';
      d.v = 5;
      delete d.mixGender;
      return d;
    }

    // 更早的版本：整份数据只有一个班
    if (Array.isArray(d.students)) {
      var only = newClass(d.className || '一班');
      only.students = d.students;
      only.splits = Array.isArray(d.splits) ? d.splits : [];
      only.session = d.session || {};
      only.round = d.round || 1;
      only = normalizeClass(only, '一班');
      return { v: 5, activeId: only.id, activeProject: 'sprint50', classes: [only] };
    }

    return defaultDB();
  }

  function load() {
    try {
      var raw = localStorage.getItem(LS_KEY);
      if (raw) return migrate(JSON.parse(raw));
    } catch (e) {}
    return defaultDB();
  }

  /* 人数、班数上限已彻底取消：写入时不再做任何裁剪，保留调用点以免改动保存流程 */
  function capGuard() { /* no-op */ }

  function save(silent) {
    capGuard();
    try { localStorage.setItem(LS_KEY, JSON.stringify(DB)); } catch (e) {}
    // 有改动就排一轮上云（静默保存 = 云端回写，不再触发推送，避免来回打）
    if (!silent && window.PeSync && window.PeSync.touch) { try { window.PeSync.touch(); } catch (e) {} }
    // 报一次使用情况（只上报数字，30 秒节流，失败静默）
    if (!silent && window.WSQuota) { try { window.WSQuota.report(DB); } catch (e) {} }
  }

  /* ================= 取数 ================= */

  function cls() {
    // 兜底：一个班都没有时自动补一个空班，避免整个名单页报错、按钮点了没反应
    if (!DB.classes || !DB.classes.length) {
      var n = newClass('一班');
      DB.classes = [n];
      DB.activeId = n.id;
      return n;
    }
    for (var i = 0; i < DB.classes.length; i++) {
      if (DB.classes[i].id === DB.activeId) {
        DB.classes[i].students = DB.classes[i].students || [];
        return DB.classes[i];
      }
    }
    DB.activeId = DB.classes[0].id;
    DB.classes[0].students = DB.classes[0].students || [];
    return DB.classes[0];
  }

  function stu(id) {
    var list = cls().students;
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    return null;
  }

  function curPid() { return P.has(DB.activeProject) ? DB.activeProject : 'sprint50'; }
  function pdef() { return P.get(curPid()); }

  function pst() {
    var c = cls();
    c.proj = c.proj || {};
    if (!c.proj[curPid()]) c.proj[curPid()] = newProjState();
    return c.proj[curPid()];
  }

  function curGender() { return cls().gender === '女' ? '女' : '男'; }
  function otherGender(g) { return g === '男' ? '女' : '男'; }

  function customActive() {
    return DB.customMode === true && Array.isArray(DB.customIds) && DB.customIds.length > 0;
  }
  function studentShown(s) {
    if (customActive()) return DB.customIds.indexOf(s.id) >= 0;
    return s.gender === curGender();
  }
  function whoLabel() { return customActive() ? '自定义' : (curGender() + '生'); }

  function fixGender() {
    var c = cls();
    if (c.gender !== '男' && c.gender !== '女') c.gender = '男';
    var has = function (g) { return c.students.some(function (s) { return s.gender === g; }); };
    if (!has(c.gender) && has(otherGender(c.gender))) c.gender = otherGender(c.gender);
  }

  function pool() {
    return cls().students.filter(studentShown).sort(byNo);
  }

  function got(s, pid) {
    return (s.scores && Array.isArray(s.scores[pid])) ? s.scores[pid] : [];
  }

  function recs(s, pid) {
    if (!s.scores) s.scores = {};
    if (!Array.isArray(s.scores[pid])) s.scores[pid] = [];
    return s.scores[pid];
  }

  function bestOf(s, pid) { return P.bestOf(pid, got(s, pid)); }
  function lastOf(s, pid) { return P.lastOf(pid, got(s, pid)); }

  /* ---------- 评分（国家学生体质健康标准 2014 修订，见 projects.js） ---------- */

  /** 当前班级的年级：1=初一 2=初二 3=初三（决定用哪一列评分表） */
  function gradeOf() {
    var C = cls();
    return (C && (C.grade === 1 || C.grade === 2 || C.grade === 3)) ? C.grade : 2;
  }

  function gradeName(g) {
    return ['初一', '初二', '初三'][P.gradeIndex(g) - 1];
  }

  /** 某个成绩的国标单项得分；v 省略时用这个项目的最好成绩 */
  function scoreOf(s, pid, v) {
    if (!s) return null;
    var val = (v === undefined) ? bestOf(s, pid) : v;
    return P.scoreOf(pid, s.gender, val, gradeOf());
  }

  /**
   * 体测总分 = 固定 5 个项目的国标标准分「算术平均」（0~100），未测的项目按 0 分算，
   * 分母始终是 5，不会因为少测几项就变高。
   * 男生：50米 / 1000米 / 立定跳远 / 坐位体前屈 / 引体向上
   * 女生：50米 / 800米  / 立定跳远 / 坐位体前屈 / 仰卧起坐
   * 返回 { total, w:5, n:已测项目数, level, fixed:true }
   */
  function totalOf(s) {
    if (!s) return null;
    var pids = TOTAL_PIDS[s.gender === '女' ? '女' : '男'];
    var sum = 0, tested = 0;
    pids.forEach(function (pid) {
      var r = scoreOf(s, pid);
      if (r) { sum += r.s; tested++; }
      /* 未测 = 0 分：不加分，但分母仍是 5 */
    });
    var total = sum / pids.length;
    return { total: total, w: pids.length, n: tested, level: P.levelOf(total), fixed: true };
  }

  /** 总分口径说明（供界面各处复用） */
  function totalRule(gender) {
    var g = gender === '女' ? '女' : '男';
    return g + '生计分 5 项：50米、' + (g === '男' ? '1000米' : '800米') +
      '、立定跳远、坐位体前屈、' + (g === '男' ? '引体向上' : '仰卧起坐') +
      '；取每项国标标准分平均，未测按 0 分。';
  }

  /** 兼容旧调用：返回总分数值 */
  function avgScore(s) {
    var t = totalOf(s);
    return t ? t.total : null;
  }

  function fmtAvg(v) {
    if (v == null) return '—';
    return (Math.round(v * 10) / 10).toFixed(1);
  }

  /** 等级 → 样式后缀（a 优秀 b 良好 c 及格 d 不及格） */
  function lvKey(level) {
    return level === '优秀' ? 'a' : (level === '良好' ? 'b' : (level === '及格' ? 'c' : 'd'));
  }

  /** 等级 → 界面上的评价词：优（≥90）/ 良（80~90）/ 合格（60~80）/ 不合格（<60） */
  function evalWord(level) {
    return level === '优秀' ? '优' : (level === '良好' ? '良' : (level === '及格' ? '合格' : (level === '不及格' ? '不合格' : '')));
  }

  /** 全班总平均分：只把「至少测了 1 项」的学生算进平均，一个人都没测就返回 null */
  function classTotalAvg() {
    var c = cls(), sum = 0, n = 0;
    (c.students || []).forEach(function (s) {
      var t = totalOf(s);
      if (!t || !t.n) return;
      sum += t.total; n++;
    });
    return { avg: n ? sum / n : null, n: n, all: (c.students || []).length };
  }

  /** 分值小标签：>=90 蓝（优秀档）、<60 红（不及格） */
  function scTag(r, extraCls) {
    if (!r) return '';
    var c = 'sc' + (r.s >= 90 ? ' hi' : (r.s < 60 ? ' lo' : ''));
    return '<i class="' + c + (extraCls ? ' ' + extraCls : '') + '">' + r.s + '</i>';
  }

  function roundRecs(s, pid, round) {
    return got(s, pid).filter(function (r) { return r.round === round; });
  }

  function roundRec(s, pid, round) {
    var a = roundRecs(s, pid, round);
    return a.length ? a[a.length - 1] : null;
  }

  /** 本轮已录人数 */
  function doneCount(pid, round) {
    var n = 0;
    cls().students.forEach(function (s) {
      if (!studentShown(s)) return;
      if (roundRecs(s, pid, round == null ? pst().round : round).length) n++;
    });
    return n;
  }

  /** 本轮成绩行（按男女分段排好序）；all=true 时男女都要 */
  function roundRows(all) {
    var pid = curPid(), st = pst(), rows = [];
    cls().students.forEach(function (s) {
      if (!all && !studentShown(s)) return;
      var r = roundRec(s, pid, st.round);
      if (!r) return;
      rows.push({
        sid: s.id, name: s.name, no: s.no, gender: s.gender,
        v: r.foul ? null : r.v, foul: !!r.foul, raw: r
      });
    });
    return P.rankByGender(pid, rows);
  }

  /** 全员最好成绩行；all=true 时男女都要 */
  function bestRows(all) {
    var pid = curPid(), rows = [];
    cls().students.forEach(function (s) {
      if (!all && !studentShown(s)) return;
      var b = bestOf(s, pid);
      if (b == null) return;
      rows.push({ sid: s.id, name: s.name, no: s.no, gender: s.gender, v: b, foul: false, n: got(s, pid).length });
    });
    return P.rankByGender(pid, rows);
  }

  /* ================= 弹层 ================= */

  function ask(opts) {
    var m = $('modal');
    $('modalTitle').textContent = opts.title || '提示';
    $('modalBody').innerHTML = opts.body || '';
    $('modalOk').textContent = opts.ok || '确定';
    $('modalCancel').textContent = opts.cancel || '取消';
    var alt = $('modalAlt');
    if (alt) {
      if (opts.alt) {
        alt.hidden = false; alt.textContent = opts.alt;
        alt.className = opts.altWide ? 'btn alt-wide' : 'btn';
      } else alt.hidden = true;
    }
    m.hidden = false;
    m.classList.add('on');

    var focus = $('modalBody').querySelector('input');
    if (focus) {
      // 手机上「点名字 → 数字键盘自动弹出来」：同步 focus 才算在用户手势里（iOS 必须），
      // 之后再补一次 focus/select，兼容部分安卓浏览器。
      try { focus.focus(); } catch (e) {}
      setTimeout(function () {
        try { focus.focus(); focus.select && focus.select(); } catch (e) {}
      }, 60);
    }
    fitModalToKeyboard();
    return new Promise(function (resolve) { modalResolve = resolve; });
  }

  /* 键盘弹起时把底部弹层往上顶，别让成绩输入框被盖住 */
  var vvHandler = null;
  function fitModalToKeyboard() {
    var vv = window.visualViewport;
    var m = $('modal');
    if (!vv || !m) return;
    if (!vvHandler) {
      vvHandler = function () {
        var mm = $('modal'), box = mm && mm.querySelector('.modal-box');
        if (!box) return;
        var h = Math.max(0, window.innerHeight - vv.height - (vv.offsetTop || 0));
        box.style.transform = (!mm.hidden && h > 80) ? 'translateY(-' + Math.min(h, 280) + 'px)' : '';
      };
      vv.addEventListener('resize', vvHandler);
      vv.addEventListener('scroll', vvHandler);
    }
    vvHandler();
  }

  function modalValues() {
    var inputs = $('modalBody').querySelectorAll('input');
    return Array.prototype.map.call(inputs, function (i) { return i.value; });
  }

  function closeModal(val) {
    var r = modalResolve;
    modalResolve = null;
    var m = $('modal');
    if (m) {
      m.hidden = true; m.classList.remove('on');
      var box = m.querySelector('.modal-box');
      if (box) box.style.transform = '';
    }
    if (r) r(val);
  }

  /* ================= 列表右侧大滑块 ================= */

  function updateBar() {
    var list = $('pickList'), bar = $('pickBar'), thumb = $('pickThumb');
    if (!list || !bar || !thumb) return;
    var sh = list.scrollHeight || 0, ch = list.clientHeight || 0;
    if (!sh || sh <= ch + 2) { bar.classList.add('off'); return; }
    bar.classList.remove('off');
    var trackH = bar.clientHeight || 0;
    if (!trackH) return;
    var h = Math.round(trackH * ch / sh);
    if (h < 64) h = 64;
    if (h > trackH) h = trackH;
    thumb.style.height = h + 'px';
    var max = trackH - h;
    var p = sh - ch > 0 ? list.scrollTop / (sh - ch) : 0;
    if (p < 0) p = 0; if (p > 1) p = 1;
    thumb.style.transform = 'translateY(' + Math.round(max * p) + 'px)';
  }

  /* ================= 首页 ================= */

  /** 下拉里只允许出现「本账号被授权的班级」；权限异常时保底用本机已有班级 */
  function allowedClasses() {
    var all = (DB.classes || []).slice();
    var keep = all;
    if (window.Auth && window.Auth.canClass) {
      keep = all.filter(function (c) { return window.Auth.canClass(c.id, c.name); });
    }
    return keep.length ? keep : all;
  }
  function gradeList() {
    var list = allowedClasses();
    var gs = [1, 2, 3].filter(function (g) {
      return list.some(function (c) { return c.grade === g; });
    });
    if (!gs.length) gs = [gradeOf()];
    return gs;
  }
  function classesInGrade(g) {
    return allowedClasses().filter(function (c) { return c.grade === g; }).slice().sort(classSort);
  }

  /** null = 顶部年级跟着「当前班级」走；用户点过顶部年级下拉就先按他选的来 */
  var hdGrade = null;

  /**
   * 顶部第二栏：年级 + 班级。header 是全局的，所以测试 / 排名 / 总表 / 名单
   * 四个页面共用这一组，选一次班所有页面同步，不用回首页。
   */
  function renderHdPick() {
    var gs = $('hdGradeSel'), cs = $('hdClassSel');
    if (!gs || !cs) return;
    var gl = gradeList(), cur = cls();
    var g = (hdGrade && gl.indexOf(+hdGrade) >= 0) ? +hdGrade : gradeOf();
    if (gl.indexOf(g) < 0) g = gl[0];

    gs.innerHTML = gl.map(function (x) {
      return '<option value="' + x + '"' + (x === g ? ' selected' : '') + '>' + gradeName(x) + '</option>';
    }).join('');
    gs.onchange = function () {
      if (running) { toast('先停表再换年级'); renderHdPick(); return; }
      var ng = +gs.value;
      DB.homeGrade = ng; hdGrade = ng;
      var inG = classesInGrade(ng);
      if (inG.length) {
        // 选了年级就切到该年级第一个班，顶部下拉和页面数据始终对得上
        DB.classPicked = true;
        switchClass(inG[0].id);
        renderHdPick();
        renderHome();
      } else {
        save(); renderHdPick(); renderHome();
      }
    };

    var inGrade = classesInGrade(g);
    // 和首页一样：没明确选过班就停在占位，别让「看起来选好了」把测试门禁骗过去
    var pickedId = (DB.classPicked && inGrade.some(function (k) { return k.id === cur.id; })) ? cur.id : '';
    cs.innerHTML = '<option value="">— 请选择班级 —</option>' + inGrade.map(function (k) {
      return '<option value="' + k.id + '"' + (k.id === pickedId ? ' selected' : '') + '>' +
        esc(k.name) + (k.id === DB.activeId ? '（当前）' : '') + '（' + k.students.length + ' 人）</option>';
    }).join('');
    var onPick = function () { if (cs.value) switchClass(cs.value); };
    cs.onchange = onPick;
    cs.oninput = onPick;   // 有些手机浏览器点已高亮那项只发 input
    if ($('rosterClassNow')) $('rosterClassNow').textContent = '当前班级：' + cur.name;
  }

  function renderHome() {
    var c = cls();
    var box = $('homeClasses');
    if (box) {
      if (!DB.homeGrade) DB.homeGrade = gradeOf();
      var gradesPresent = gradeList();
      var gbox = $('homeGrades');
      if (gbox) {
        if (!gradesPresent.length) gradesPresent = [gradeOf()];
        if (gradesPresent.indexOf(DB.homeGrade) < 0) DB.homeGrade = gradesPresent[0];
        gbox.innerHTML = gradesPresent.map(function (g) {
          return '<button class="gbtn' + (DB.homeGrade === g ? ' active' : '') + '" data-g="' + g + '">' + gradeName(g) + '</button>';
        }).join('');
        Array.prototype.forEach.call(gbox.querySelectorAll('.gbtn'), function (b) {
          b.addEventListener('click', function () { DB.homeGrade = +b.dataset.g; renderHome(); });
        });
      }
      var inGrade = classesInGrade(DB.homeGrade);   // 1班、2班…按班号排，且只含有权限的班
      var seenCN = {}, dupCN = [];
      allowedClasses().forEach(function (k) {
        if (seenCN[k.name] && dupCN.indexOf(k.name) < 0) dupCN.push(k.name);
        seenCN[k.name] = 1;
      });
      var classHtml = inGrade.map(function (k) {
        var nm = 0, nf = 0;
        k.students.forEach(function (s) { if (s.gender === '女') nf++; else nm++; });
        return '<button class="cchip' + (k.id === DB.activeId ? ' active' : '') + '" data-cid="' + k.id + '">' +
          esc(k.name.replace(/^初[一二三]/, '')) + '<i>' + nm + '男' + (nf ? '·' + nf + '女' : '') + '</i></button>';
      }).join('') || '<div class="empty">该年级还没有班级</div>';
      box.innerHTML = (dupCN.length
        ? '<div class="dupwarn">⚠ 有重复班名：' + esc(dupCN.join('、')) +
          '。请管理员到「名单」页改名或删掉多余的那个班。</div>'
        : '') + classHtml;
      Array.prototype.forEach.call(box.querySelectorAll('.cchip[data-cid]'), function (b) {
        b.addEventListener('click', function () { switchClass(b.dataset.cid); });
      });

      /* 首页下拉：年级 → 班级。选一次班才算「已选班」，测试页门禁照旧生效 */
      var gs = $('homeGradeSel');
      if (gs) {
        gs.innerHTML = gradesPresent.map(function (g) {
          return '<option value="' + g + '"' + (DB.homeGrade === g ? ' selected' : '') + '>' + gradeName(g) + '</option>';
        }).join('');
        gs.onchange = function () {
          DB.homeGrade = +gs.value;
          hdGrade = DB.homeGrade;
          // 换了年级、原来的班不在这一级里，就必须重新选一次班
          var still = DB.classes.some(function (k) { return k.id === DB.activeId && k.grade === DB.homeGrade; });
          if (!still) { DB.classPicked = false; save(true); }
          renderHome();
          renderHdPick();
        };
      }
      var hs = $('homeClassSel');
      if (hs) {
        // 关键：还没选过时默认停在「请选择班级」。否则当前班看起来像已经选好，
        // 用户点下拉里那一项浏览器不触发 change，会一直卡在「先选择班级」。
        var pickedId = DB.classPicked ? DB.activeId : '';
        hs.innerHTML = '<option value="">— 请选择班级 —</option>' + inGrade.map(function (k) {
          return '<option value="' + k.id + '"' + (k.id === pickedId ? ' selected' : '') + '>' +
            esc(k.name) + (k.id === DB.activeId ? '（当前）' : '') + '（' + k.students.length + ' 人）</option>';
        }).join('');
        var onPickClass = function () { if (hs.value) switchClass(hs.value); };
        hs.onchange = onPickClass;
        hs.oninput = onPickClass;   // 有些手机浏览器只发 input、不发 change
      }
      if ($('homeClassStat')) $('homeClassStat').textContent = '共 ' + allowedClasses().length + ' 个班 · 当前「' + c.name + '」';
    }

    var grid = $('projGrid');
    if (!grid) return;
    grid.innerHTML = P.LIST.map(function (p) {
      var done = 0, tot = 0, bm = null, bf = null, pts = 0, pn = 0;
      c.students.forEach(function (s) {
        tot++;
        var b = bestOf(s, p.id);
        if (b == null) return;
        if (roundRecs(s, p.id, (c.proj[p.id] || {}).round || 1).length) done++;
        var sc = P.scoreOf(p.id, s.gender, b, gradeOf());
        if (sc) { pts += sc.s; pn++; }
        if (s.gender === '男') { if (bm == null || P.better(p.id, b, bm)) bm = b; }
        else { if (bf == null || P.better(p.id, b, bf)) bf = b; }
      });
      return '<button class="pcard' + (p.id === curPid() ? ' on' : '') + '" data-pid="' + p.id + '">' +
        '<span class="pc-h"><b>' + p.name + '</b><i>' + P.kindLabel(p.id) + '</i></span>' +
        '<span class="pc-n">本轮已录 <b>' + done + '</b>/' + tot + '</span>' +
        '<span class="pc-b">' + (bm == null && bf == null ? '<em>暂无成绩</em>'
          : '男 ' + P.fmt(p.id, bm) + ' · 女 ' + P.fmt(p.id, bf) +
            (pn ? '<i class="pc-avg">均 ' + Math.round(pts / pn) + ' 分</i>' : '')) + '</span>' +
      '</button>';
    }).join('');

    Array.prototype.forEach.call(grid.querySelectorAll('.pcard'), function (b) {
      b.addEventListener('click', function () { switchProject(b.dataset.pid); });
    });
  }

  function renderGenderSeg() {
    var seg = $('genderSeg');
    if (!seg) return;
    var c = cls();
    var n = { '男': 0, '女': 0 };
    c.students.forEach(function (s) { n[s.gender === '女' ? '女' : '男']++; });
    var html = ['男', '女'].map(function (g) {
      return '<button class="gbtn' + (curGender() === g && !customActive() ? ' active' : '') + '" data-g="' + g + '" type="button">' +
        g + '生<i>' + n[g] + ' 人</i></button>';
    }).join('');
    html += '<button class="gbtn' + (customActive() ? ' active' : '') + '" data-g="custom" type="button">自定义<i>' +
      (customActive() ? DB.customIds.length + ' 人' : '选人') + '</i></button>';
    seg.innerHTML = html;
    Array.prototype.forEach.call(seg.querySelectorAll('.gbtn'), function (b) {
      b.addEventListener('click', function () {
        if (b.dataset.g === 'custom') openCustomPicker();
        else { DB.customMode = false; setGender(b.dataset.g); }
      });
    });
    seg.title = '当前：' + c.name + ' · ' + whoLabel();
  }

  function openCustomPicker() {
    var c = cls();
    var ids = customActive() ? DB.customIds.slice() : [];
    var rows = c.students.slice().sort(byNo).map(function (s) {
      var on = ids.indexOf(s.id) >= 0;
      return '<label class="crow"><input type="checkbox" data-sid="' + s.id + '"' + (on ? ' checked' : '') + '>' +
        '<span class="cno">' + esc(s.no || '') + '</span><span class="cnm">' + esc(s.name) + '</span>' +
        '<span class="cg">' + (s.gender === '女' ? '女' : '男') + '</span></label>';
    }).join('');
    var body = '<div class="ctip">勾选本班要测试的学生（不限男女），确定后只录这些人。</div>' +
      '<div class="cscroll">' + (rows || '<div class="empty">本班还没有名单</div>') + '</div>';
    ask({ title: '自定义选人', body: body, ok: '确定', cancel: '取消' }).then(function (ok) {
      if (!ok) { renderGenderSeg(); return; }
      var checked = Array.prototype.map.call(
        document.querySelectorAll('#modalBody .crow input'), function (i) { return i.checked ? i.dataset.sid : null; }
      ).filter(Boolean);
      if (checked.length === 0) { DB.customMode = false; toast('未勾选，已退出自定义'); }
      else { DB.customMode = true; DB.customIds = checked; }
      save();
      if (DB.customMode) setGender('男'); else renderAll();
      renderGenderSeg();
    });
  }

  /**
   * 进「测试」前的兜底：个别手机浏览器点下拉里已经高亮的那一项不会触发 change，
   * 界面看着选好了、内存里的标记却还是 false。这里直接读一次下拉真正选中的值，
   * 避免再出现「年级、班级、项目都选了却进不去测试」。
   */
  function syncPickedFromDom() {
    var changed = false;
    var cs = $('homeClassSel');
    if (cs && cs.options.length > 1) {
      if (cs.value && DB.classes.some(function (k) { return k.id === cs.value; })) {
        if (!DB.classPicked) { DB.classPicked = true; changed = true; }
      } else if (!cs.value && DB.classPicked && DB.activeId) {
        // 从名单页下拉等别处选过班：把首页下拉同步显示出来，别让界面看着像没选
        var has = Array.prototype.some.call(cs.options, function (o) { return o.value === DB.activeId; });
        if (has) cs.value = DB.activeId;
      }
    }
    // 顶部第二栏也能选班：读一次真正选中的值，防止「选了却进不去测试」；
    // 反过来，别处已经选过班时把顶部下拉也显示出来，别让它停在占位。
    var hs = $('hdClassSel');
    if (hs && hs.options.length > 1) {
      if (hs.value && DB.classes.some(function (k) { return k.id === hs.value; })) {
        if (!DB.classPicked) { DB.classPicked = true; changed = true; }
      } else if (!hs.value && DB.classPicked && DB.activeId) {
        var has2 = Array.prototype.some.call(hs.options, function (o) { return o.value === DB.activeId; });
        if (has2) hs.value = DB.activeId;
      }
    }

    var pv = '';
    ['homeProjSel', 'projSel'].forEach(function (id) {
      var e = $(id);
      if (!pv && e && e.value && P.has(e.value)) pv = e.value;
    });
    if (pv) {
      if (!DB.projPicked || DB.activeProject !== pv) {
        DB.projPicked = true; DB.activeProject = pv; changed = true;
      }
    }
    if (changed) save(true);
  }

  /* 项目下拉：顶部常驻一个、首页一个，两处共用同一状态 */
  function renderProjects() {
    var opts = '<option value="">— 请选择项目 —</option>' + P.LIST.map(function (p) {
      return '<option value="' + p.id + '">' + esc(p.name) + '</option>';
    }).join('');
    var picked = (DB.projPicked && P.has(curPid())) ? curPid() : '';
    ['projSel', 'homeProjSel'].forEach(function (id) {
      var el = $(id);
      if (!el) return;
      el.innerHTML = opts;
      el.value = picked;
      el.classList.toggle('picked', !!picked);
      el.onchange = function () {
        if (!el.value) { DB.projPicked = false; save(); renderAll(); return; }
        pickProject(el.value);
      };
    });
  }

  function pickProject(pid) {
    if (!P.has(pid)) return;
    DB.projPicked = true;
    save(true);            // 选中的正好是当前项目时，switchProject 会直接切页，这里先落盘
    switchProject(pid);
  }

  /* 首页操作指南：各项目怎么测（国标 7 项） */
  function renderGuide() {
    var box = $('guideBox');
    if (!box) return;
    var RULES = {
      sprint50: '秒表计时，学生冲过终点依次点名字；保留 2 位小数，越小越好。',
      run800:   '女生耐力跑，按「分′秒″」记，用时越短越好。',
      run1000:  '男生耐力跑，按「分′秒″」记，用时越短越好。',
      longjump: '输入<b>厘米整数</b>（如 185），越大越好。',
      sitreach: '输入厘米，可以是负数（如 -3.5、12.5），越大越好。',
      pullup:   '男生力量项，输入完成个数，越多越好。',
      situp:    '女生力量项，输入 1 分钟完成个数，越多越好。'
    };
    var html = '<div class="ghead">开始测试的顺序</div>';
    html += '<div class="grow">① 用<b>下拉菜单</b>选年级、班级（首页卡片里有一组，其它页面<b>顶部第二栏</b>也有一组，选一次全站同步）→ ② 用<b>下拉菜单</b>选项目（顶部那个在其它页面也能用）→ ③ 测试页选<b>男生／女生／自定义</b>（自定义＝自己勾要测的人）→ ④ 点名字录成绩。没选班、没选项目都不会让你开测。</div>';
    html += '<div class="ghead">通用规则</div>';
    html += '<div class="grow">每项按《国家学生体质健康标准》评分，总表取<b>最好成绩</b>。<b>总分＝固定 5 项标准分相加 ÷ 5</b>：男生（50米、1000米、立定跳远、坐位体前屈、引体向上），女生把 1000米 换 800米、引体向上 换 仰卧起坐；<b>没测的项目按 0 分</b>，分母始终是 5。另外两项成绩照记，不计分。</div>';
    html += '<div class="ghead">7 个项目怎么测</div>';
    P.LIST.forEach(function (p) {
      html += '<div class="grow"><b>' + esc(p.name) + '</b>：' + (RULES[p.id] || '点名字后按提示录入成绩。') + '</div>';
    });

    /* 怎么测 ≠ 怎么录：这一段专门讲「进测试页以后怎么把成绩填进去」 */
    var INPUT = {
      sprint50: '点名字弹出<b>一个框</b>，填秒数 <span class="gval">7.85</span>（2 位小数）；也可以按「计时」开秒表，冲线依次记下时间，再用上方搜索框点名字把时间分给谁。',
      run800:   '点名字弹出<b>两个框</b>，分别填「分」和「秒」，如 <span class="gval">3</span> 分 <span class="gval">21</span> 秒；也可用秒表记时间再分配。',
      run1000:  '点名字弹出<b>两个框</b>，分别填「分」和「秒」，如 <span class="gval">4</span> 分 <span class="gval">08</span> 秒；也可用秒表记时间再分配。',
      longjump: '点名字弹出<b>一个框</b>，填整数厘米 <span class="gval">185</span>，数字键盘自动弹出。',
      sitreach: '点名字弹出<b>一个框</b>，填厘米 <span class="gval">12.5</span>；可以带小数、也可以是负数 <span class="gval">-3.5</span>，键盘带小数点。',
      pullup:   '点名字弹出<b>一个框</b>，填完成个数 <span class="gval">8</span>，整数键盘。',
      situp:    '点名字弹出<b>一个框</b>，填 1 分钟个数 <span class="gval">42</span>，整数键盘。'
    };
    html += '<div class="ghead">各项目怎么录成绩</div>';
    html += '<div class="grow">测试页上方<b>搜索框</b>按姓名或学号找人（立定跳远、坐位体前屈、引体向上、仰卧起坐一直显示；计时项目在分配冲线时间时出现）。点名字 → 输数字 → 点<b>「记录并下一位」</b>会自动打开下一位同学，<b>「仅记录」</b>只存不跳；弹窗里「找下一位同学」还能搜姓名／学号直接跳过去。已经录过的人再点一次就是<b>改这一轮的成绩</b>。</div>';
    html += '<div class="grow"><b>计时分配弹窗的三个按钮</b>：<b>「记录」</b>存到这位同学名下；<b>「这个成绩作废」</b>把这个冲线时间扔掉（比如误按多记了一下），后面的时间自动顶上来，不影响已经记好的成绩；<b>「先不记」</b>什么都不动，这个时间还留着，可以点下一位同学再给他。</div>';
    P.LIST.forEach(function (p) {
      html += '<div class="grow"><b>' + esc(p.name) + '</b>：' + (INPUT[p.id] || '点名字后按弹窗提示填数字。') + '</div>';
    });
    box.innerHTML = html;
  }

  function switchProject(pid) {
    if (!P.has(pid) || pid === curPid()) { switchTab('test'); return; }
    if (running) {
      ask({ title: '正在计时', body: '切换到「' + P.get(pid).name + '」会停止当前计时，继续吗？', ok: '切换' })
        .then(function (r) { if (r) { haltTimer(); switchProject(pid); } });
      return;
    }
    DB.activeProject = pid;
    haltTimer();
    running = false;
    pickQuery = '';
    showDone = false;
    if ($('assignSearch')) $('assignSearch').value = '';
    save();
    renderAll();
    switchTab('test');
    toast('已进入「' + P.get(pid).name + '」');
  }

  /**
   * 切男生 / 女生名单。
   * 冲线时间是「这一次计时」共用的，和男女无关：切过去照样按原来的顺序往下发，
   * 所以这里既不清空 splits，也不动 usedSplits，点名时的序号接着上一个继续。
   */
  function setGender(g) {
    if (g !== '男' && g !== '女') return;
    if (curGender() === g) return;
    if (running) { toast('先停表再切性别'); return; }

    var st = pst();
    var left = st.splits.length - st.usedSplits;

    cls().gender = g;
    pickQuery = '';
    if ($('assignSearch')) $('assignSearch').value = '';
    save();
    renderAll();

    if (left > 0) {
      toast('已切到 ' + g + '生 · 还剩 ' + left + ' 个时间，接着点名字');
    } else {
      toast('已切到 ' + cls().name + ' · ' + g + '生');
    }
  }

  function switchClass(id) {
    DB.classPicked = true;                 // 点过班 = 明确选过，才允许开测
    hdGrade = null;                        // 顶部年级回到「跟着当前班级走」
    if (id === DB.activeId) { save(); renderHdPick(); return; }
    if (running) { toast('先停表再切班级'); return; }
    DB.activeId = id;
    undoStack = [];
    pickQuery = '';
    showDone = false;
    expanded = {};
    if ($('assignSearch')) $('assignSearch').value = '';
    haltTimer();
    fixGender();
    save(); renderAll();
    toast('已切换到「' + cls().name + '」');
  }

  /* ================= 名单页 ================= */

  function renderClasses() {
    var sorted = allowedClasses().slice().sort(classSort);
    var box = $('classChips');
    if (box) {
      box.innerHTML = sorted.map(function (k) {
        var nm = 0, nf = 0;
        k.students.forEach(function (s) { if (s.gender === '女') nf++; else nm++; });
        return '<button class="cchip' + (k.id === DB.activeId ? ' active' : '') + '" data-cid="' + k.id + '">' +
          esc(k.name) + '<i>' + nm + '男' + (nf ? '·' + nf + '女' : '') + '</i></button>';
      }).join('');
      Array.prototype.forEach.call(box.querySelectorAll('.cchip[data-cid]'), function (b) {
        b.addEventListener('click', function () { switchClass(b.dataset.cid); });
      });
    }
    /* 名单页下拉：那一排班级按钮已隐藏，改用这个选班 */
    var rs = $('rosterClassSel');
    if (rs) {
      rs.innerHTML = sorted.map(function (k) {
        return '<option value="' + k.id + '"' + (k.id === DB.activeId ? ' selected' : '') + '>' +
          esc(k.name) + '（' + k.students.length + ' 人）</option>';
      }).join('');
      rs.onchange = function () { if (rs.value) switchClass(rs.value); };
    }
    if ($('classStat')) $('classStat').textContent = '共 ' + allowedClasses().length + ' 个班 · 当前「' + cls().name + '」';

    var seg = $('gradeSeg');
    if (seg) {
      var g = gradeOf();
      Array.prototype.forEach.call(seg.querySelectorAll('.gbtn'), function (b) {
        b.classList.toggle('active', +b.dataset.g === g);
        b.disabled = false;
        b.title = '切换评分年级';
        b.onclick = function () { setGrade(b.dataset.g); };
      });
      var hint = $('gradeHint');
      if (hint) hint.textContent = gradeName(g) + '评分表';
    }
  }

  /** 切换当前班级的年级（决定用国标哪一列评分表） */
  function setGrade(g) {
    g = +g;
    if (g !== 1 && g !== 2 && g !== 3) return;
    if (gradeOf() === g) return;
    cls().grade = g;
    save();
    renderAll();
    toast('已设为' + gradeName(g) + '，评分改用' + gradeName(g) + '标准');
  }

  function openNewClass() {
    $('classNewRow').hidden = false;
    $('newClassName').value = '';
    $('newClassName').focus();
  }

  function closeNewClass() {
    $('classNewRow').hidden = true;
    $('newClassName').value = '';
  }

  function createClass() {
    var raw = $('newClassName').value.trim();
    if (!raw) { toast('先输入班级名'); $('newClassName').focus(); return; }
    var name = canonicalClassName(raw) || raw;
    if (overClassLimit([name])) return;
    if (DB.classes.some(function (x) { return x.name === name; })) {
      toast('「' + name + '」已经有了，直接点它就行，不用再建一个'); return;
    }
    var g0 = parseGradeFromName(name).grade;
    var c = takeEmptyClass(name, g0);
    if (!c) {
      c = newClass(name);
      if (g0) c.grade = g0;      // 输入「初一1班」就自动归到初一
      DB.classes.push(c);
    }
    DB.activeId = c.id;
    closeNewClass();
    undoStack = [];
    expanded = {};
    save(); renderAll();
    toast('已新建「' + name + '」，现在可以导入名单');
  }

  function deleteClass() {
    var c = cls();
    ask({
      title: '删除班级',
      body: '删除「' + esc(c.name) + '」？<br><br>这个班的 <b>' + c.students.length + '</b> 人和全部成绩会一起删除，<b>不可恢复</b>。',
      ok: '删除', cancel: '算了'
    }).then(function (r) {
      if (!r) return;
      DB.classes = DB.classes.filter(function (x) { return x.id !== c.id; });
      // 删光了就自动补一个空班，cls() 里有兜底，这里只保证 activeId 有效
      if (!DB.classes.length) { DB.classes = [newClass('一班')]; }
      DB.activeId = DB.classes[0].id;
      undoStack = [];
      haltTimer(); running = false;
      if (window.PeSync && window.PeSync.drop) { try { window.PeSync.drop(c.id); } catch (e) {} }
      save(true); renderAll();
      toast('已删除「' + c.name + '」');
    });
  }

  function renderRoster() {
    var c = cls();
    var nm = 0, nf = 0;
    c.students.forEach(function (s) { if (s.gender === '女') nf++; else nm++; });
    $('rosterStat').textContent = '共 ' + c.students.length + ' 人 · 男 ' + nm + ' / 女 ' + nf;
    if ($('className').value !== c.name) $('className').value = c.name;

    var wrap = $('rosterList');
    if (!c.students.length) {
      wrap.innerHTML = '<div class="empty">「' + esc(c.name) + '」还没有学生。<br>点上面「选择文件导入」，或手动添加。</div>';
      return;
    }

    var pid = curPid();
    var html = '';
    ['男', '女'].forEach(function (g) {
      var list = c.students.filter(function (s) { return s.gender === g; }).sort(byNo);
      if (!list.length) return;
      var best = null, who = '', done = 0;
      list.forEach(function (s) {
        var b = bestOf(s, pid);
        if (b == null) return;
        done++;
        if (best == null || P.better(pid, b, best)) { best = b; who = s.name; }
      });
      html += '<div class="gsec-h">' + g + '生<i>' + list.length + ' 人 · 已测 ' + done + '</i>' +
        (best == null ? '<b class="none">暂无成绩</b>' : '<b>' + P.fmt(pid, best) + '</b><em>' + esc(who) + '</em>') + '</div>';
      html += '<div class="srow roster-row thead"><span>本项目最好</span><span>姓名</span><span>学号</span><span>性</span><span></span></div>';
      list.forEach(function (s) {
        var n = got(s, pid).length;
        var b = bestOf(s, pid);
        html += '<div class="srow roster-row' + (expanded[s.id] ? ' open' : '') + '" data-sid="' + s.id + '">' +
          '<span class="tm bst">' + (b == null ? '<i class="nt">未测</i>' : P.fmt(pid, b)) + '</span>' +
          '<span class="nm"><span class="nmt">' + esc(s.name) + '</span>' +
            (n ? '<i class="cnt">' + n + ' 次</i>' : '') + '</span>' +
          '<span class="sub">' + (s.no || '—') + '</span>' +
          '<span class="sub">' + s.gender + '</span>' +
          '<button class="del" data-sid="' + s.id + '" title="删除">×</button>' +
        '</div>';
        if (expanded[s.id]) html += histBlock(s);
      });
    });
    wrap.innerHTML = html;

    Array.prototype.forEach.call(wrap.querySelectorAll('.roster-row[data-sid]'), function (row) {
      row.addEventListener('click', function (e) {
        if (e.target && e.target.classList && e.target.classList.contains('del')) return;
        var id = row.dataset.sid;
        expanded[id] = !expanded[id];
        renderRoster();
      });
    });

    Array.prototype.forEach.call(wrap.querySelectorAll('.del'), function (b) {
      b.addEventListener('click', function (e) {
        e.stopPropagation();
        var s = stu(b.dataset.sid);
        if (!s) return;
        ask({ title: '删除学生', body: '从「' + esc(c.name) + '」删除「' + esc(s.name) + '」？<br>他的全部成绩也会一起删掉。', ok: '删除', cancel: '算了' })
          .then(function (r) {
            if (!r) return;
            c.students = c.students.filter(function (x) { return x.id !== s.id; });
            delete expanded[s.id];
            save(); renderAll();
            toast('已删除');
          });
      });
    });
  }

  /** 展开：每个项目一段，当前项目额外列出每一次成绩 */
  function histBlock(s) {
    var pid = curPid();
    var t = totalOf(s);
    var html = '<div class="hist-row"><div class="havg">体测总分 <b>' + (t ? fmtAvg(t.total) : '—') + '</b>' +
      (t ? '<i>' + gradeName(gradeOf()) + '国标 · ' + t.level + ' · 已测 ' + t.n + '/5 项（未测计 0 分）</i>'
         : '<i>还没有成绩</i>') + '</div><div class="hlist">';
    P.LIST.forEach(function (p) {
      var rs = got(s, p.id);
      var b = P.bestOf(p.id, rs), l = P.lastOf(p.id, rs);
      var sc = scoreOf(s, p.id, b);
      html += '<div class="hline' + (p.id === pid ? ' on' : '') + '">' +
        '<span class="hpn">' + p.name + '</span>' +
        '<span class="hpb">' + P.fmt(p.id, b) + '</span>' +
        '<span class="hpl">' + (l == null ? '未测' : '最近 ' + P.fmt(p.id, l)) + '</span>' +
        '<span class="hpc">' + (rs.length ? rs.length + ' 次' : '') + '</span>' +
        '<span class="hps">' + (b == null ? '' : (sc ? scTag(sc) : '<em>不计分</em>')) + '</span>' +
      '</div>';
      if (p.id === pid && rs.length) {
        html += '<div class="hg">' + rs.slice().reverse().slice(0, 12).map(function (r, i) {
          return '<span class="hcell' + (r.v === b && !r.foul ? ' best' : '') + (r.foul ? ' f' : '') + '">' +
            '<i>' + (r.date || (r.round > 0 ? '第 ' + r.round + ' 轮' : '往期')) + '</i>' +
            '<b>' + (r.foul ? '犯规' : P.fmt(p.id, r.v)) + '</b></span>';
        }).join('') + '</div>';
      }
    });
    html += '</div></div>';
    return html;
  }

  function addStudent() {
    var c = cls();
    var name = $('newName').value.trim();
    if (!name) { toast('先输入姓名'); $('newName').focus(); return; }
    if (overStudentLimit(c.students.length + 1)) return;
    var gender = $('newGender').value;
    var maxNo = 0;
    c.students.forEach(function (s) { var n = parseInt(s.no, 10); if (!isNaN(n) && n > maxNo) maxNo = n; });
    c.students.push({ id: uid(), no: pad2(maxNo + 1), name: name, gender: gender, scores: {} });
    $('newName').value = '';
    save(); renderAll();
    $('newName').focus();
    toast('已添加到「' + c.name + '」');
  }

  /* ================= 测试页 ================= */

  function isAssigning() {
    var st = pst();
    return !running && pdef().kind === 'timed' && st.splits.length > 0;
  }

  function renderTest() {
    var c = cls(), pid = curPid(), p = P.get(pid), st = pst();
    $('testTitle').textContent = p.name;
    $('testTag').textContent = c.name + ' · ' + whoLabel() + ' · 第 ' + st.round + ' 轮';

    var timed = p.kind === 'timed';
    $('clock').hidden = !timed;
    $('chips').hidden = !timed;
    // 计时项目：发完冲线时间、按顺序点名字时才出搜索框；
    // 计量 / 计数项目（立定跳远、坐位体前屈、引体向上、仰卧起坐）：一直显示，方便按姓名或学号找人。
    $('assignBar').hidden = timed ? !isAssigning() : false;

    if (timed) {
      syncTimerUI();
      renderChips();
    } else {
      var n = doneCount(pid), tot = pool().length;
      $('hint').textContent = (p.kind === 'measure'
        ? '搜姓名/学号 → 点名字 → 输数值（' + p.unit + '）'
        : '搜姓名/学号 → 点名字 → 输个数（' + p.unit + '）') +
        ' → 自动存好并跳下一位。本轮已录 ' + n + '/' + tot + ' 人';
      $('testTip').textContent = '上面的搜索框可以输入姓名或学号找人；点名字后数字键盘会自动弹出。输完点「记录并下一位」就存好并自动打开下一位同学，点「仅记录」就只存不跳。录成绩弹窗里也有搜索框，可以直接输姓名／学号跳到任意一位同学。已经录过的人会从名单里消失（点「显示已记录」可以改）。';
    }

    renderPick();
    renderLive();
    syncDock();

    if (timed) {
      $('testTip').textContent = '计时中点的是「冲线」——每冲过一人按一下，按几次记几个时间，不限次数，大按钮位置永远不动。全冲完后按右边「停表」，再在下面按冲线顺序点名字：点第一个，弹窗确认「要记录他的成绩吗」→ 确定，名字就从名单里消失，绝不会点第二遍。哪个时间记错了或不用记，弹窗里点「这个成绩作废」，它就消失、后面的时间自动顶上来；点「先不记」则这个时间留着给下一位。';
    }
  }

  function syncTimerUI() {
    var st = pst(), clock = $('clock');
    clock.classList.remove('run', 'done');
    if (running) {
      clock.classList.add('run');
      return;
    }
    if (st.splits.length) {
      clock.classList.add('done');
      clock.textContent = fmtClock(st.splits[st.splits.length - 1]);
    } else {
      clock.textContent = fmtClock(0);
    }
  }

  function renderChips() {
    var st = pst();
    var box = $('chips');
    if (!box) return;
    if (!st.splits.length) { box.innerHTML = ''; box.style.display = 'none'; return; }
    box.style.display = 'flex';
    box.innerHTML = st.splits.map(function (t, i) {
      return '<span class="chip' + (i < st.usedSplits ? ' used' : '') + '">' +
        '<b>' + mark(i) + '</b> ' + P.fmt(curPid(), t) + '</span>';
    }).join('');
    box.scrollLeft = box.scrollWidth;
    requestAnimationFrame(function () { if (box && box.scrollWidth) box.scrollLeft = box.scrollWidth; });
  }

  function renderPick() {
    var pid = curPid(), p = P.get(pid), st = pst();
    var list = $('pickList');
    if (!list) return;

    var all = pool();
    var q = pickQuery.trim().toLowerCase();
    var done = 0;

    var rows = all.filter(function (s) {
      var has = !!roundRec(s, pid, st.round);
      if (has) done++;
      if (has && !showDone) return false;
      if (!q) return true;
      return s.name.toLowerCase().indexOf(q) >= 0 || String(s.no).toLowerCase().indexOf(q) >= 0;
    });

    var title = $('listTitle'), sub = $('listSub');
    if (p.kind === 'timed') {
      title.textContent = running ? '计时中 · 名单' : (st.splits.length ? '按冲线顺序点名字' : '本班名单');
    } else {
      title.textContent = '点名字录成绩';
    }
    if (sub) sub.textContent = curGender() + '生 ' + all.length + ' 人 · 已录 ' + done + ' · 剩 ' + (all.length - done);

    var top = list.scrollTop;
    if (!all.length) {
      list.innerHTML = '<div class="empty">「' + esc(cls().name) + '」还没有' + whoLabel() + '名单<br>去「名单」页导入或添加</div>';
    } else if (!rows.length) {
      list.innerHTML = '<div class="empty">' +
        (showDone ? '没有匹配的学生' : (done >= all.length ? '本轮' + whoLabel() + '全部录完了 🎉<br>点「结束本轮」进入下一轮' : '没有匹配的学生')) +
        '</div>';
    } else {
      list.innerHTML = rows.map(function (s) {
        var r = roundRec(s, pid, st.round);
        var last = lastOf(s, pid);
        var valTxt = r ? (r.foul ? '犯规' : P.fmt(pid, r.v)) : (last == null ? '' : P.fmt(pid, last));
        return '<button class="prow' + (r ? ' done' : '') + '" data-sid="' + s.id + '">' +
          '<span class="dot ' + (s.gender === '男' ? 'm' : 'f') + '">' + esc(s.name.charAt(0)) + '</span>' +
          '<span class="pnm">' + esc(s.name) +
            (r && typeof r.order === 'number' ? '<i class="ord">' + mark(r.order) + '</i>' : '') +
            (r ? '<i class="dtag">已录</i>' : '') + '</span>' +
          '<span class="pno">' + esc(s.no || '') + '</span>' +
          '<span class="pval' + (r ? ' ok' : (last == null ? ' none' : '')) + '">' + valTxt + '</span>' +
        '</button>';
      }).join('');
    }

    var astat = $('assignStat');
    if (astat) {
      astat.textContent = (p.kind === 'timed') ? '' :
        (q ? '找到 ' + rows.length + ' 人' : '可搜姓名 / 学号');
    }

    var btnDone = $('btnShowDone');
    if (btnDone) {
      btnDone.textContent = showDone ? '隐藏已记录' : '显示已记录（' + done + '）';
      btnDone.disabled = !done;
    }

    list.scrollTop = top;
    updateBar();
  }

  function syncDock() {
    var pid = curPid(), p = P.get(pid), st = pst();
    var btn = $('btnStart'), num = $('dmNum'), sub = $('dmSub'), stop = $('btnStop');
    btn.className = 'dock-main';
    stop.hidden = p.kind !== 'timed';

    if (p.kind !== 'timed') {
      var n = doneCount(pid), tot = pool().length;
      num.textContent = (tot && n >= tot) ? '本轮已录完' : '录下一人';
      sub.textContent = n + ' / ' + tot + ' 人';
      btn.classList.add('ready');
      stop.disabled = true;
      return;
    }

    if (running) {
      num.textContent = '第 ' + (st.splits.length + 1) + ' 个';
      sub.textContent = '冲线就按这里';
      btn.classList.add('armed');
      stop.disabled = false;
      var hint = $('hint');
      hint.textContent = st.splits.length
        ? '已记 ' + st.splits.length + ' 个 · 下一个冲过来再按，次数不限'
        : '计时中 · 每冲过一人按一次，不限次数';
      return;
    }

    stop.disabled = true;
    if (st.splits.length) {
      num.textContent = '重新计时';
      sub.textContent = '已记 ' + st.splits.length + ' 个';
      btn.classList.add('ready');
      var left = st.splits.length - st.usedSplits;
      $('hint').textContent = left > 0
        ? '按冲线顺序点名字 · 已点 ' + st.usedSplits + ' 人，还剩 ' + left + ' 个时间'
        : '冲线时间都点完了 · 再跑一次或点名字手动填';
    } else {
      num.textContent = '计时';
      sub.textContent = curGender() + '生 · 按一下开始';
      $('hint').textContent = '按下面大按钮开始 · 冲过一人按一下，次数不限';
    }
  }

  function renderLive() {
    var pid = curPid();
    var rows = roundRows();
    var box = $('liveRank');
    if ($('liveCount')) $('liveCount').textContent = rows.length + ' 人';
    if (!box) return;
    if (!rows.length) {
      box.innerHTML = '<div class="empty">本轮还没有成绩</div>';
      return;
    }
    var html = '';
    ['男', '女'].forEach(function (g) {
      var sub = rows.filter(function (r) { return r.gender === g; });
      if (!sub.length) return;
      html += '<div class="gsec-h">' + g + '生<i>' + sub.length + ' 人</i></div>';
      html += '<div class="srow live-row thead"><span>名次</span><span>姓名</span><span style="text-align:right">成绩</span></div>';
      html += sub.map(function (r) {
        var sc = scoreOf(stu(r.sid), pid, r.v);
        return '<div class="srow live-row">' +
          '<span class="rk' + (r.rank === 1 ? ' g1' : '') + '">' + (r.rank || '—') + '</span>' +
          '<span class="nm">' + esc(r.name) + '</span>' +
          '<span class="tm' + (r.foul ? ' bad' : '') + '">' + (r.foul ? '犯规' : P.fmt(pid, r.v)) +
            (sc ? scTag(sc, 'in') : '') + '</span>' +
        '</div>';
      }).join('');
    });
    box.innerHTML = html;
  }

  /* ---------- 计时 ---------- */

  function beep() {
    try {
      var AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) return;
      var ctx = new AC();
      var o = ctx.createOscillator(), gn = ctx.createGain();
      o.type = 'sine'; o.frequency.value = 880;
      gn.gain.setValueAtTime(0.001, ctx.currentTime);
      gn.gain.exponentialRampToValueAtTime(0.25, ctx.currentTime + 0.01);
      gn.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.22);
      o.connect(gn); gn.connect(ctx.destination);
      o.start(); o.stop(ctx.currentTime + 0.24);
    } catch (e) {}
  }

  function tick() {
    if (!running) return;
    $('clock').textContent = fmtClock((performance.now() - startTs) / 1000);
    rafId = requestAnimationFrame(tick);
  }

  function haltTimer() {
    running = false;
    if (rafId) cancelAnimationFrame(rafId);
    rafId = null;
  }

  function startRace() {
    var st = pst();
    if (!pool().length) { toast('还没有' + whoLabel() + '名单'); return; }
    beep();
    st.splits = [];
    st.usedSplits = 0;
    undoStack = [];
    startTs = performance.now();
    running = true;
    $('clock').textContent = '00:00.000';
    save();
    renderTest();
    tick();
  }

  /**
   * 清掉这一次记的冲线时间，秒表归零，回到「蓝按钮待命」的样子。
   * 不会直接开始计时——要老师自己再按一次才开跑，免得手指还没离开屏幕就开表。
   */
  function resetRace() {
    var st = pst();
    haltTimer();
    st.splits = [];
    st.usedSplits = 0;
    save();
    renderTest();
    toast('已清零 · 再按一次大按钮开始计时');
  }

  function pressTimer() {
    var pid = curPid(), p = P.get(pid), st = pst();

    if (p.kind !== 'timed') { nextStudent(); return; }

    if (!running) {
      if (st.splits.length) {
        ask({
          title: '重新计时',
          body: '刚记的 ' + st.splits.length + ' 个冲线时间会清空。<br>点「重新计时」先清零，再按一次大按钮才开跑。<br>已经点好名字的成绩<b>不会</b>动。',
          ok: '重新计时', cancel: '不清零'
        }).then(function (r) { if (r) resetRace(); });
        return;
      }
      startRace();
      return;
    }

    var t = (performance.now() - startTs) / 1000;
    st.splits.push(+t.toFixed(3));
    beep();
    vibrate(18);
    save();
    syncDock();
    renderChips();
  }

  function stopTiming() {
    var st = pst();
    if (!running) { toast('现在没在计时'); return; }
    haltTimer();
    if (!st.splits.length) toast('还没记冲线，已停止');
    else { vibrate([12, 30, 12]); toast('已停表 · ' + st.splits.length + ' 个时间，按顺序点名字'); }
    save();
    renderTest();
  }

  /** 点名单里的一个人 */
  function tapStudent(sid) {
    var pid = curPid(), p = P.get(pid), st = pst(), s = stu(sid);
    if (!s) return;

    var cur = roundRec(s, pid, st.round);

    // 测量 / 计数类：点名字直接录数值；已录过的先问一句
    if (p.kind !== 'timed') {
      if (cur) askModify(sid, cur);
      else openScoreDialog(sid);
      return;
    }

    if (running) { toast('计时中 · 先按「停表」再点名字'); return; }

    // 没在计时、也没记冲线时间：允许手动填（比如用秒表测的）
    if (!st.splits.length) {
      if (cur) { askModify(sid, cur); return; }
      ask({
        title: '手动填成绩',
        body: '现在没有计时的冲线时间。<br>要给「' + esc(s.name) + '」手动填一个吗？',
        ok: '手动填', cancel: '算了'
      }).then(function (r) { if (r) openScoreDialog(sid); });
      return;
    }

    if (cur) { askModify(sid, cur); return; }

    if (st.usedSplits >= st.splits.length) {
      ask({
        title: '时间用完了',
        body: '这次记的 ' + st.splits.length + ' 个冲线时间都点完了。<br>要给「' + esc(s.name) + '」手动填一个吗？',
        ok: '手动填', cancel: '算了'
      }).then(function (r) { if (r) openScoreDialog(sid); });
      return;
    }

    var t = st.splits[st.usedSplits];
    var idx = st.usedSplits;
    ask({
      title: '确认记录',
      body: '<p class="mb-name">' + esc(s.name) + '</p>' +
        '<p class="mb-val">' + P.fmtUnit(pid, t) + '</p>' +
        scoreLine(pid, s.gender, t) +
        '<p class="mb-tip">第 ' + (idx + 1) + ' 个冲线（共 ' + st.splits.length + ' 个）· 点「记录」就存到他名下</p>',
      ok: '记录',
      alt: '这个成绩作废',
      altWide: true,
      cancel: '先不记'
    }).then(function (r) {
      if (!r) return;                                   // 先不记：时间留着，还能给别人
      if (r.act === 'alt') { dropSplit(idx); return; }   // 作废这个冲线时间
      if (st.usedSplits >= st.splits.length) return;
      commitScore(sid, st.splits[st.usedSplits]);
    });
  }

  /**
   * 作废当前这个冲线时间：从列表里删掉，剩下的序号自动往前顶一位。
   * 已经存到学生名下的成绩不受影响，存档结构也不变。
   */
  function dropSplit(idx) {
    var st = pst();
    if (!st || !st.splits.length) return;
    if (idx == null || idx < 0 || idx >= st.splits.length) idx = st.usedSplits;
    if (idx >= st.splits.length) return;
    st.splits.splice(idx, 1);
    if (st.usedSplits > st.splits.length) st.usedSplits = st.splits.length;
    save();
    renderTest(); renderPick();
    var left = st.splits.length - st.usedSplits;
    if (!st.splits.length) {
      toast('第 ' + (idx + 1) + ' 个冲线时间已作废 · 这次的时间用完了，可手动填或重新计时');
    } else if (left <= 0) {
      toast('第 ' + (idx + 1) + ' 个冲线时间已作废 · 时间都用完了');
    } else {
      toast('第 ' + (idx + 1) + ' 个冲线时间已作废 · 直接点下一位同学，用第 ' + (st.usedSplits + 1) + ' 个');
    }
  }

  /** 弹窗里那行评分 */
  function scoreText(pid, gender, v) {
    var sc = P.scoreOf(pid, gender, v, gradeOf());
    if (!sc) {
      if (v == null) return '';
      return '国标不设此项（' + (P.get(pid).name) + '只测'
        + (['pullup', 'run1000'].indexOf(pid) >= 0 ? '男生' : '女生') + '）<i>成绩照常记录，不计分</i>';
    }
    var inTotal = TOTAL_PIDS[gender === '女' ? '女' : '男'].indexOf(pid) >= 0;
    return '国标 <b>' + sc.s + '</b> 分<i>' + gradeName(gradeOf()) + '标准 · ' +
      (inTotal ? '计入总分（5 项平均，占 1/5）' : '不计入总分') + '</i>';
  }
  function scoreLine(pid, gender, v) {
    var t = scoreText(pid, gender, v);
    return t ? '<p class="mb-sc">' + t + '</p>' : '';
  }

  function askModify(sid, rec) {
    var pid = curPid(), s = stu(sid);
    ask({
      title: '已有成绩',
      body: '<p class="mb-name">' + esc(s.name) + '</p>' +
        '<p class="mb-val">' + (rec.foul ? '犯规' : P.fmtUnit(pid, rec.v)) + '</p>' +
        (rec.foul ? '' : scoreLine(pid, s.gender, rec.v)) +
        '<p class="mb-tip">本轮已经录过了，要修改吗？</p>',
      ok: '修改', cancel: '不改'
    }).then(function (r) { if (r) openScoreDialog(sid); });
  }

  /** 计量 / 计数项目：找本轮还没录的下一位（afterSid 之后开始，绕回名单开头） */
  function findNextUnrecorded(afterSid) {
    var pid = curPid(), st = pst(), all = pool();
    if (!all.length) return null;
    var start = 0;
    if (afterSid) {
      for (var i = 0; i < all.length; i++) {
        if (all[i].id === afterSid) { start = i + 1; break; }
      }
    }
    for (var k = 0; k < all.length; k++) {
      var s = all[(start + k) % all.length];
      if (!roundRecs(s, pid, st.round).length) return s;
    }
    return null;
  }

  /** 录成绩弹窗里「找下一位同学」的候选列表 */
  function renderJumpList(sid, q) {
    var box = $('jumpList');
    if (!box) return;
    var pid = curPid(), st = pst(), all = pool();
    var kw = String(q == null ? '' : q).trim().toLowerCase();
    var hits;
    if (kw) {
      hits = all.filter(function (s) {
        return s.name.toLowerCase().indexOf(kw) >= 0 ||
          String(s.no == null ? '' : s.no).toLowerCase().indexOf(kw) >= 0;
      }).slice(0, 8);
    } else {
      // 没输入时默认列出「接下来要录」的几位，一路点下去最快
      hits = [];
      var first = findNextUnrecorded(sid);
      if (first) {
        var idx = 0;
        for (var i = 0; i < all.length; i++) if (all[i].id === first.id) { idx = i; break; }
        for (var j = 0; j < all.length && hits.length < 4; j++) {
          var t = all[(idx + j) % all.length];
          if (!roundRecs(t, pid, st.round).length) hits.push(t);
        }
      }
    }
    if (!hits.length) {
      box.innerHTML = '<div class="jump-empty">' + (kw ? '没找到这个人' : '本轮都录完了') + '</div>';
      return;
    }
    box.innerHTML = (kw ? '' : '<div class="jump-cap">接下来要录 · 点一下直接跳过去</div>') +
      hits.map(function (s) {
        var done = !!roundRec(s, pid, st.round);
        return '<button type="button" class="jump-item' + (s.id === sid ? ' cur' : '') + '" data-sid="' + s.id + '">' +
          '<b>' + esc(s.name) + '</b><i>' + esc(s.no || '') + '</i>' +
          (done ? '<em>已录</em>' : '') + '</button>';
      }).join('');
    Array.prototype.forEach.call(box.querySelectorAll('.jump-item'), function (b) {
      b.addEventListener('click', function () {
        closeModal({ act: 'jump', sid: b.dataset.sid, values: modalValues() });
      });
    });
  }

  function openScoreDialog(sid, preset) {
    var pid = curPid(), p = P.get(pid), s = stu(sid), st = pst();
    if (!s) return;
    var cur = roundRec(s, pid, st.round);
    var init = (preset != null) ? preset : (cur ? cur.v : null);
    var body, quick = (p.kind !== 'timed');   // 计量 / 计数类才有连续录入

    if (p.clock) {
      var m = init == null ? '' : String(Math.floor(Math.round(init) / 60));
      var sec = init == null ? '' : String(Math.round(init) % 60);
      body = '<p class="mb-name">' + esc(s.name) + '</p>' +
        '<div class="valrow">' +
          '<input id="valA" class="valinp" type="tel" inputmode="numeric" value="' + m + '" placeholder="0"><span>分</span>' +
          '<input id="valB" class="valinp" type="tel" inputmode="numeric" value="' + sec + '" placeholder="00"><span>秒</span>' +
        '</div>' +
        '<p class="mb-sc" id="scHint"></p>' +
        '<p class="mb-tip">' + (cur ? '本轮已录过，确定就改掉' : '按分、秒填，比如 3 分 21 秒') + '</p>';
    } else {
      body = '<p class="mb-name">' + esc(s.name) + '</p>' +
        '<div class="valrow">' +
          '<input id="valA" class="valinp wide" type="tel" inputmode="' +
            (p.digits ? 'decimal' : 'numeric') + '" value="' +
            (init == null ? '' : P.fmt(pid, init)) + '" placeholder="' + p.placeholder + '" autocomplete="off"><span>' + p.unit + '</span>' +
        '</div>' +
        '<p class="mb-sc" id="scHint"></p>' +
        '<p class="mb-tip">' +
          (cur ? '本轮已录过，确定就改掉' : '数字键盘已弹出 · 输完点「记录并下一位」自动接着录') +
        '</p>';
      if (quick) {
        body += '<div class="jump-box">' +
          '<div class="jump-hd">找下一位同学<span>输姓名或学号，点结果直接跳过去</span></div>' +
          '<input id="jumpSearch" class="inp" type="text" placeholder="姓名 / 学号" autocomplete="off">' +
          '<div class="jump-list" id="jumpList"></div>' +
        '</div>';
      }
    }

    var opts = { title: cur ? '修改成绩' : '录入成绩', body: body, ok: cur ? '改' : '记录' };
    if (quick && !cur) { opts.ok = '记录并下一位'; opts.alt = '仅记录'; }
    var pr = ask(opts);

    if (quick) {
      renderJumpList(sid, '');
      var js = $('jumpSearch');
      if (js) {
        js.addEventListener('input', function () { renderJumpList(sid, js.value); });
        js.addEventListener('keydown', function (e) {
          if (e.key !== 'Enter') return;
          e.preventDefault(); e.stopPropagation();
          var first = $('jumpList').querySelector('.jump-item');
          if (first) first.click();
        });
      }
    }

    // 一边输入一边算分
    var hint = $('scHint');
    if (hint) {
      var upd = function () {
        var a = $('valA'), b = $('valB');
        var v = p.clock ? readClock(a && a.value, b && b.value) : parseNum(pid, a && a.value);
        hint.innerHTML = (v == null) ? '' : scoreText(pid, s.gender, v);
      };
      Array.prototype.forEach.call($('modalBody').querySelectorAll('.valinp'), function (i) {
        i.addEventListener('input', upd);
      });
      upd();
    }

    pr.then(function (r) {
      if (!r) return;
      if (r.act === 'jump') { openScoreDialog(r.sid); return; }   // 不保存，直接跳去找的人
      var a = $('valA'), b = $('valB');
      var v = p.clock ? readClock(a && a.value, b && b.value) : parseNum(pid, a && a.value);
      if (v == null) { toast('数字没看明白，再点一次'); return; }
      commitScore(sid, v);
      if (quick && !cur && r.act === 'ok') {
        var nxt = findNextUnrecorded(sid);
        if (nxt) openScoreDialog(nxt.id);
        else toast('本轮' + whoLabel() + '全部录完了 · 点「结束本轮」');
      }
    });
  }

  function parseNum(pid, str) {
    var p = P.get(pid);
    var s = String(str == null ? '' : str).trim().replace(/[。．]/g, '.').replace(/[^\d.\-]/g, '');
    if (!s || s === '-' || s === '.') return null;
    var v = parseFloat(s);
    if (!isFinite(v)) return null;
    if (p.min != null && v < p.min) return null;
    if (p.max != null && v > p.max) return null;
    return v;
  }

  function readClock(minStr, secStr) {
    var a = String(minStr == null ? '' : minStr).replace(/[^\d.]/g, '');
    var b = String(secStr == null ? '' : secStr).replace(/[^\d.]/g, '');
    var m = a === '' ? 0 : parseFloat(a);
    var s = b === '' ? 0 : parseFloat(b);
    if (!isFinite(m) && !isFinite(s)) return null;
    if (!isFinite(m)) m = 0;
    if (!isFinite(s)) s = 0;
    var v = m * 60 + s;
    if (v <= 0 || v > 3600) return null;
    return +v.toFixed(2);
  }

  /** 写入 / 修改成绩（写入即入库） */
  function commitScore(sid, v) {
    var pid = curPid(), p = P.get(pid), st = pst(), s = stu(sid);
    if (!s) return;
    var cur = roundRec(s, pid, st.round);

    if (cur) {
      undoStack.push({ type: 'edit', sid: sid, rec: cur, prev: cur.v, prevFoul: cur.foul });
      cur.v = v;
      cur.date = today();
      cur.foul = false;
      toast('已修改 ' + s.name + ' → ' + P.fmtUnit(pid, v));
    } else {
      var r = { v: v, round: st.round, date: today(), foul: false };
      if (p.kind === 'timed' && st.usedSplits < st.splits.length) {
        r.order = st.usedSplits;      // 用的是第几个冲线时间；手动填的不占号
        st.usedSplits++;
      }
      recs(s, pid).push(r);
      undoStack.push({ type: 'add', sid: sid, rec: r });
      toast('已记录 ' + s.name + ' ' + P.fmtUnit(pid, v));
    }

    vibrate(12);
    save();
    refreshScores();
  }

  function refreshScores() {
    renderTest();
    renderRank();
    renderHome();
    renderAllTable();
    renderRoster();
  }

  /** 录下一人（计量 / 计数类的大按钮） */
  function nextStudent() {
    if (!pool().length) { toast('还没有' + whoLabel() + '名单'); return; }
    var next = findNextUnrecorded(null);
    if (!next) { toast('本轮' + whoLabel() + '全部录完了 · 点「结束本轮」'); return; }
    openScoreDialog(next.id);
  }

  function undo() {
    var a = undoStack.pop();
    if (!a) { toast('没有可撤销的'); return; }
    var pid = curPid(), s = stu(a.sid);
    if (!s) { toast('这个学生已经删掉了'); return; }

    if (a.type === 'edit') {
      if (a.rec) { a.rec.v = a.prev; a.rec.foul = a.prevFoul; }
      toast('已撤销修改');
    } else {
      var arr = recs(s, pid);
      var i = arr.indexOf(a.rec);
      if (i >= 0) arr.splice(i, 1);
      recomputeUsed();
      toast('已撤销 ' + s.name);
    }
    save();
    refreshScores();
  }

  /** 撤销后重新算「用掉了几个冲线时间」 */
  function recomputeUsed() {
    var pid = curPid(), st = pst();
    if (P.get(pid).kind !== 'timed') { st.usedSplits = 0; return; }
    var max = -1;
    cls().students.forEach(function (s) {
      roundRecs(s, pid, st.round).forEach(function (r) {
        if (typeof r.order === 'number' && r.order > max) max = r.order;
      });
    });
    st.usedSplits = max + 1;
  }

  function finishRound() {
    var pid = curPid(), st = pst(), p = P.get(pid);
    var rows = roundRows(true);
    if (!rows.length) { toast('本轮还没有成绩，不用结束'); return; }
    ask({
      title: '结束本轮',
      body: '「' + esc(p.name) + '」第 ' + st.round + ' 轮共 <b>' + rows.length + '</b> 条成绩。<br><br>' +
        '结束后轮次 +1，重新开始一轮。<br>成绩早就存好了，<b>不会丢</b>。',
      ok: '结束本轮'
    }).then(function (r) {
      if (!r) return;
      st.round++;
      st.splits = [];
      st.usedSplits = 0;
      undoStack = [];
      haltTimer();
      running = false;
      pickQuery = '';
      showDone = false;
      if ($('assignSearch')) $('assignSearch').value = '';
      $('clock').textContent = '00:00.000';
      save(); renderAll();
      toast('已进入第 ' + st.round + ' 轮');
    });
  }

  /* ================= 排名页 ================= */

  function renderRank() {
    var pid = curPid(), p = P.get(pid), st = pst();
    var rows = roundRows(true);
    var title, sub;

    if (rows.length) {
      title = p.name + ' · 第 ' + st.round + ' 轮';
      sub = rows.filter(function (r) { return !r.foul; }).length + ' 人有成绩';
    } else {
      rows = bestRows(true);
      title = p.name + ' · 最好成绩排行';
      sub = rows.length + ' 人';
    }

    $('rankTitle').textContent = title;

    // 本项目平均分（只算有评分的人）
    var pts = 0, pn = 0;
    rows.forEach(function (r) {
      var sc = scoreOf(stu(r.sid), pid, r.v);
      if (sc) { pts += sc.s; pn++; }
    });
    if (pn) sub += ' · 平均 ' + Math.round(pts / pn) + ' 分';
    $('rankSub').textContent = sub;
    $('statTitle').textContent = p.name + ' 最好成绩';
    renderStat();

    var box = $('rankList');
    if (!rows.length) {
      box.innerHTML = '<div class="empty">还没有成绩。<br>去「测试」页点名字录入。</div>';
      return;
    }

    var html = '';
    ['男', '女'].forEach(function (g) {
      var sub2 = rows.filter(function (r) { return (r.gender === '女' ? '女' : '男') === g; });
      if (!sub2.length) return;
      html += '<div class="gsec-h">' + g + '生<i>' + sub2.length + ' 人</i></div>';
      html += '<div class="srow rank-row thead"><span>名次</span><span>姓名</span><span>成绩</span><span>得分</span><span>总分</span></div>';
      sub2.forEach(function (r) {
        var rk = r.rank === 1 ? 'g1' : (r.rank === 2 ? 'g2' : (r.rank === 3 ? 'g3' : ''));
        var s = stu(r.sid);
        var sc = scoreOf(s, pid, r.v);
        var tt = totalOf(s);
        var tc = tt ? ' lv-' + lvKey(tt.level) : '';
        html += '<div class="srow rank-row">' +
          '<span class="rk ' + rk + '">' + (r.rank || '—') + '</span>' +
          '<span class="nm">' + esc(r.name) + '</span>' +
          '<span class="tm' + (r.foul ? ' bad' : '') + '">' + (r.foul ? '犯规' : P.fmt(pid, r.v)) + '</span>' +
          '<span class="rk2">' + (sc ? scTag(sc) : '—') + '</span>' +
          '<span class="tot' + tc + '">' + (tt ? fmtAvg(tt.total) : '—') + '</span>' +
        '</div>';
      });
    });
    box.innerHTML = html;
  }

  function renderStat() {
    var pid = curPid(), box = $('statBox');
    if (!box) return;
    box.innerHTML = ['男', '女'].map(function (g) {
      var list = cls().students.filter(function (s) { return s.gender === g; });
      var best = null, who = '', done = 0, pts = 0, pn = 0;
      list.forEach(function (s) {
        var b = bestOf(s, pid);
        if (b == null) return;
        done++;
        var sc = scoreOf(s, pid, b);
        if (sc) { pts += sc.s; pn++; }
        if (best == null || P.better(pid, b, best)) { best = b; who = s.name; }
      });
      var bsc = best == null ? null : P.scoreOf(pid, g, best, gradeOf());
      return '<div class="stat-box">' +
        '<i>' + g + '生最好成绩</i>' +
        '<b>' + (best == null ? '—' : P.fmt(pid, best)) + (bsc ? scTag(bsc) : '') + '</b>' +
        '<span>' + (best == null ? '还没测' : esc(who)) + ' · 已测 ' + done + '/' + list.length +
          (pn ? ' · 平均 ' + Math.round(pts / pn) + ' 分' : '') + '</span>' +
      '</div>';
    }).join('');
  }

  /* ================= 总表 ================= */

  function renderAllTable() {
    var c = cls();
    var tbl = $('allTbl');
    if (!tbl) return;
    $('allTitle').textContent = c.name + ' · 全班总表';
    $('allSub').textContent = (allMode === 'best' ? '每人每项最好成绩' : '每人每项最近一次') + ' · 总分=5 项平均';

    if (!c.students.length) {
      if ($('allAvg')) $('allAvg').innerHTML = '';
      tbl.innerHTML = '<tbody><tr><td class="empty">还没有名单</td></tr></tbody>';
      return;
    }

    var head = '<thead><tr><th class="namecol">姓名</th>' +
      P.LIST.map(function (p) { return '<th>' + p.short + '</th>'; }).join('') +
      '<th class="avgcol" title="固定 5 项国标标准分的平均，未测按 0 分">总分</th>' +
      '<th class="lvcol" title="90 分及以上=优，80~90=良，60~80=合格，60 分以下=不合格">评价</th></tr></thead>';

    /* 全班总平均分：贴在表头上方，一眼看到 */
    var ca = classTotalAvg();
    var avgEl = $('allAvg');
    if (avgEl) {
      var caLv = ca.avg == null ? null : P.levelOf(ca.avg);
      avgEl.innerHTML = '全班总平均分 <b>' + (ca.avg == null ? '—' : fmtAvg(ca.avg)) + '</b>' +
        '<span class="havg-u">分</span>' +
        (caLv ? '<i class="avglv lv-' + lvKey(caLv) + '">' + evalWord(caLv) + '</i>' : '') +
        '<i>' + (ca.avg == null ? '还没有成绩' : '已测 ' + ca.n + ' / ' + ca.all + ' 人') + '</i>';
    }

    var body = '<tbody>';
    var order = c.students.slice().sort(function (a, b) {
      if (a.gender !== b.gender) return a.gender === '男' ? -1 : 1;
      return byNo(a, b);
    });
    var curG = '';
    order.forEach(function (s) {
      if (s.gender !== curG) {
        curG = s.gender;
        body += '<tr class="gdiv"><td class="namecol">' + curG + '生</td><td colspan="' + (P.LIST.length + 2) + '"></td></tr>';
      }
      var cells = P.LIST.map(function (p) {
        var v = allMode === 'best' ? bestOf(s, p.id) : lastOf(s, p.id);
        var sc = scoreOf(s, p.id, v);
        return '<td class="' + (v == null ? 'nv' : '') + '">' + (v == null ? '·' : P.fmt(p.id, v)) +
          (sc ? scTag(sc, 'cell') : '') + '</td>';
      }).join('');
      var tt = totalOf(s);
      var tested = !!(tt && tt.n);
      body += '<tr><td class="namecol"><b>' + esc(s.name) + '</b><i>' + esc(s.no || '') + '</i></td>' + cells +
        '<td class="avgcol tot' + (tested ? ' lv-' + lvKey(tt.level) : ' none') + '">' +
        (tt ? fmtAvg(tt.total) : '·') + '</td>' +
        '<td class="lvcol ' + (tested ? lvKey(tt.level) : 'none') + '">' +
        (tested ? evalWord(tt.level) : '未测') + '</td></tr>';
    });
    body += '</tbody>';

    tbl.innerHTML = head + body;
  }

  /* ================= 导入 ================= */

  function decodeText(buf) {
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch (e) {
      try { return new TextDecoder('gbk').decode(buf); }
      catch (e2) { return new TextDecoder('utf-8').decode(buf); }
    }
  }

  function parseCSV(text) {
    var rows = [], row = [], cur = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; }
        else cur += ch;
      } else {
        if (ch === '"') q = true;
        else if (ch === ',') { row.push(cur); cur = ''; }
        else if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; }
        else if (ch !== '\r') cur += ch;
      }
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (x) { return String(x).trim() !== ''; }); });
  }

  function normalizeGender(v) {
    var s = String(v == null ? '' : v).trim();
    if (/女|female|^f$|^2$|^女生$/.test(s)) return '女';
    return '男';
  }

  function setMsg(text, cls2) {
    var el = $('importMsg');
    if (!el) return;
    el.textContent = text;
    el.className = 'msg ' + (cls2 || '');
  }

  /* 从班级文字里识别年级与班号：初三9班 / 初二(5)班 / 九年级3班 / 初一01班 / 初一（一）班
     → {grade:3, clsNo:'9'}。全角数字、括号、前导零、中文数字都统一，避免同一个班被认成两个。 */
  function parseGradeFromName(raw) {
    var s = String(raw == null ? '' : raw)
      .replace(/[０-９]/g, function (d) { return String.fromCharCode(d.charCodeAt(0) - 0xFEE0); })
      .replace(/[\s（）()【】\[\]·.、，,]/g, '');
    var g = 0;
    if (/初一|七年级|七级/.test(s)) g = 1;
    else if (/初二|八年级|八级/.test(s)) g = 2;
    else if (/初三|九年级|九级/.test(s)) g = 3;
    if (g === 0) {
      if (/^七/.test(s)) g = 1;
      else if (/^八/.test(s)) g = 2;
      else if (/^九/.test(s)) g = 3;
    }
    // 去掉年级字样后，剩下的就是「1班」「01班」「1」这类班号
    var rest = s.replace(/初一|初二|初三|七年级|八年级|九年级|七级|八级|九级/g, '');
    var m = rest.match(/^(\d+)\s*班?$/) || s.match(/(\d+)\s*班/);
    var clsNo = '';
    if (m) clsNo = String(parseInt(m[1], 10) || '');      // 01班 → 1班
    if (!clsNo) {
      var cn = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9, 十: 10 };
      var cm = rest.match(/^([一二三四五六七八九十]+)班?$/);
      if (cm) clsNo = String(cn[cm[1]] || '');
    }
    return { grade: g, clsNo: clsNo };
  }

  /** 班名统一成「初一1班」这种写法；认不出来的原样保留，不擅自改老师的命名 */
  function canonicalClassName(raw) {
    var s = String(raw == null ? '' : raw).trim();
    var g = parseGradeFromName(s);
    if (g.grade && g.clsNo) return '初' + ['一', '二', '三'][g.grade - 1] + g.clsNo + '班';
    return s;
  }

  /** 班级列表按班号从小到大排，1班不会再被挤到一堆十几班后面 */
  function classSort(a, b) {
    var ga = parseGradeFromName(a.name), gb = parseGradeFromName(b.name);
    var la = ga.grade || a.grade || 2, lb = gb.grade || b.grade || 2;
    if (la !== lb) return la - lb;
    var na = ga.clsNo ? +ga.clsNo : 9999, nb = gb.clsNo ? +gb.clsNo : 9999;
    if (na !== nb) return na - nb;
    return String(a.name).localeCompare(String(b.name), 'zh');
  }

  function upsertClass(fullName, grade, list) {
    fullName = canonicalClassName(fullName) || fullName;
    var c = DB.classes.filter(function (x) { return x.name === fullName; })[0];
    if (!c) {
      // 先看有没有空的占位班可以直接改名接管，避免「清空后导不进来」
      c = takeEmptyClass(fullName, grade);
      if (!c) { c = newClass(fullName); DB.classes.push(c); }
    }
    // 年级以班名为准：手建的班默认是初二，容易把「初一1班」放到初二那一栏去
    var gg = parseGradeFromName(fullName).grade || grade;
    if (gg) c.grade = gg;
    var byNoName = {}, byName = {};
    c.students.forEach(function (s) {
      byNoName[String(s.no) + '|' + s.name] = s; byName[s.name] = s;
    });
    var kept = 0;
    list.forEach(function (n) {
      var old = byNoName[String(n.no) + '|' + n.name] || byName[n.name];
      if (old) { n.id = old.id; n.scores = mergeScores(old.scores, n.scores); kept++; var idx = c.students.indexOf(old); if (idx >= 0) c.students[idx] = n; }
      else c.students.push(n);
    });
    return { c: c, kept: kept };
  }

  /* 单班导入：保留现有学生，同名同姓合并（保留成绩），新学生追加 */
  function singleClassImport(list) {
    var c = cls();
    if (!list.length) { importFail('没读到学生', '没有读到有效学生，请检查文件里的姓名列。'); return; }
    var byNoName = {}, byName = {};
    c.students.forEach(function (s) { byNoName[String(s.no) + '|' + s.name] = s; byName[s.name] = s; });

    /* 人数无上限：名单里的新学生全部追加，不做任何截断 */

    var kept = 0;
    list.forEach(function (n) {
      var old = byNoName[String(n.no) + '|' + n.name] || byName[n.name];
      if (old) { n.id = old.id; n.scores = mergeScores(old.scores, n.scores); kept++; var idx = c.students.indexOf(old); if (idx >= 0) c.students[idx] = n; }
      else c.students.push(n);
    });
    undoStack = []; expanded = {};
    save(); renderAll();
    setMsg('「' + c.name + '」导入 ' + c.students.length + ' 人' + (kept ? ('，' + kept + ' 人保留成绩') : ''), 'ok');
    toast('导入成功');
  }

  function importRows(rows) {
    if (!rows || !rows.length) { importFail('导入没成功', '文件是空的，或者这一页没有内容。请确认选的是名单表格那一页。'); return; }
    var head = rows[0].map(function (x) { return String(x == null ? '' : x).trim(); });
    var hasHeader = head.some(function (x) { return /姓名|名字|学生|name|性别|gender|sex|学号|编号|序号|班级|成绩|^no\.?$|^id$/i.test(x); });
    var cols = { no: -1, name: -1, gender: -1, time: -1, cls: -1 };
    var start = 0;
    if (hasHeader) {
      head.forEach(function (x, i) {
        if (cols.no < 0 && /学号|编号|考号|^no\.?$|^id$/i.test(x)) cols.no = i;
        if (cols.name < 0 && /姓名|名字|学生|name/i.test(x)) cols.name = i;
        if (cols.gender < 0 && /性别|gender|sex/i.test(x)) cols.gender = i;
        if (cols.cls < 0 && /班级|班别|class/i.test(x)) cols.cls = i;
        if (cols.time < 0 && /成绩|秒|用时|time|result|个数|距离/i.test(x)) cols.time = i;
      });
      start = 1;
    } else {
      cols.no = 0; cols.name = 1; cols.gender = 2; cols.cls = 3;
    }
    if (cols.name < 0) {
      importFail('找不到「姓名」这一列',
        '第一行要写表头，其中必须有一列叫「姓名」。<br><br>现在读到的表头是：<b>' +
        esc(head.filter(function (x) { return x; }).join(' / ') || '（空）') + '</b>');
      return;
    }

    var groups = {}; var order = []; var classColEmpty = true;
    for (var i = start; i < rows.length; i++) {
      var r = rows[i];
      var name = String(r[cols.name] == null ? '' : r[cols.name]).trim();
      if (!name) continue;
      var no = cols.no >= 0 ? String(r[cols.no] == null ? '' : r[cols.no]).trim() : '';
      var clsRaw = cols.cls >= 0 ? String(r[cols.cls] == null ? '' : r[cols.cls]).trim() : '';
      if (clsRaw) classColEmpty = false;
      var g = parseGradeFromName(clsRaw);
      var fullName = canonicalClassName(clsRaw) || '未命名班级';
      if (!groups[fullName]) { groups[fullName] = { grade: g.grade, list: [] }; order.push(fullName); }
      groups[fullName].list.push({
        id: uid(), no: no || pad2(groups[fullName].list.length + 1), name: name,
        gender: normalizeGender(cols.gender >= 0 ? r[cols.gender] : ''), scores: {}
      });
    }
    if (!order.length) {
      importFail('没读到学生', '表格里「姓名」这一列全是空的。请确认名单放在第一页、姓名在「姓名」那一列。');
      return;
    }

    if (cols.cls < 0 || classColEmpty) {
      singleClassImport(groups['未命名班级'] ? groups['未命名班级'].list : []);
      return;
    }

    /* 班数、人数均无上限：表格里所有班级、所有学生全部导入，不做任何截断 */

    var total = 0; order.forEach(function (k) { total += groups[k].list.length; });

    // 防「选错班」：班名已存在、但新名单里几乎没有老名字 → 很可能这一批人本该是另一个班
    var suspect = order.filter(function (k) {
      var old = DB.classes.filter(function (x) { return x.name === k; })[0];
      if (!old || !old.students.length) return false;
      var names = {};
      old.students.forEach(function (s) { names[s.name] = 1; });
      var hit = groups[k].list.filter(function (n) { return names[n.name]; }).length;
      return hit < Math.max(1, Math.floor(groups[k].list.length * 0.2));
    });

    var body = '将分班导入 <b>' + order.length + ' 个班、共 ' + total + ' 人</b>：<br><br>' +
      order.map(function (k) { return '· ' + esc(k) + '（' + groups[k].list.length + ' 人）'; }).join('<br>') +
      (suspect.length
        ? '<br><br><b style="color:#b42318">⚠ 注意：' + suspect.map(esc).join('、') +
          ' 已经有名单了，但这次导入的名字几乎全是新人。请确认班级这一列没填错，' +
          '否则两班人会被并到一个班。</b>'
        : '') +
      '<br><br>已存在的班会合并（同名同姓保留成绩），新班自动创建。';
    ask({ title: '确认分班导入', body: body, ok: '导入', cancel: '取消' }).then(function (ok) {
      if (!ok) { setMsg('已取消导入', ''); return; }
      try {
        var totKept = 0;
        order.forEach(function (k) {
          var res = upsertClass(k, groups[k].grade, groups[k].list);
          totKept += res.kept;
        });
        var fc = DB.classes.filter(function (x) { return x.name === order[0]; })[0];
        if (fc) DB.activeId = fc.id;
        undoStack = []; expanded = {};
        save(); renderAll();
        setMsg('已创建/更新 ' + order.length + ' 个班，导入 ' + total + ' 人' + (totKept ? ('，' + totKept + ' 人保留成绩') : ''), 'ok');
        toast('分班导入成功');
      } catch (e) {
        importFail('导入出错', '出错原因：<b>' + esc(e && e.message ? e.message : String(e)) +
          '</b><br><br>名单可能只导进了一部分。请刷新页面看看名单，再决定要不要重导。');
      }
    });
  }

  function mergeScores(a, b) {
    var out = {};
    Object.keys(a || {}).forEach(function (k) { out[k] = (a[k] || []).slice(); });
    Object.keys(b || {}).forEach(function (k) {
      var tgt = out[k] = out[k] || [];
      (b[k] || []).forEach(function (r) {
        var dup = tgt.some(function (o) { return Math.abs(o.v - r.v) < 1e-6 && String(o.date) === String(r.date); });
        if (!dup) tgt.push(r);
      });
    });
    return out;
  }

  function handleFile(file) {
    if (!file) return;

    var ext = (file.name.split('.').pop() || '').toLowerCase();
    setMsg('正在读取 ' + file.name + ' …', '');
    var reader = new FileReader();

    reader.onerror = function () { importFail('文件读不出来', '手机没能读取这个文件。请换一个文件，或把表格另存为 CSV 再试。'); };

    reader.onload = function (e) {
      try {
        var buf = e.target.result;
        if (ext === 'csv' || ext === 'txt') {
          importRows(parseCSV(decodeText(buf)));
        } else {
          if (typeof XLSX === 'undefined') {
            setMsg('正在加载 Excel 解析组件（首次会下载，联网更快）…', '');
            ensureXLSX(function () {
              try {
                var wb2 = XLSX.read(new Uint8Array(buf), { type: 'array' });
                var ws2 = wb2.Sheets[wb2.SheetNames[0]];
                importRows(XLSX.utils.sheet_to_json(ws2, { header: 1, blankrows: false, defval: '' }));
              } catch (err2) {
                importFail('文件读不出来', '出错原因：<b>' + esc(err2 && err2.message ? err2.message : String(err2)) +
                  '</b><br><br>如果是 Excel 文件，请用 Excel 打开后「另存为 CSV」再导入；也可能是文件太大或已经损坏。');
              }
            });
            return;
          }
          var wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
          var ws = wb.Sheets[wb.SheetNames[0]];
          var rows = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false, defval: '' });
          importRows(rows);
        }
      } catch (err) {
        importFail('文件读不出来', '出错原因：<b>' + esc(err && err.message ? err.message : String(err)) +
          '</b><br><br>如果是 Excel 文件，请用 Excel 打开后「另存为 CSV」再导入；也可能是文件太大或已经损坏。');
      }
    };

    reader.readAsArrayBuffer(file);
  }

  /* ================= 导出 ================= */

  function makeBlob(text, mime, bom) {
    return new Blob([(bom ? '\uFEFF' : '') + text],
      { type: (mime || 'text/plain') + ';charset=utf-8' });
  }

  function downloadBlob(filename, blob) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 1500);
  }

  function downloadText(filename, text, mime, bom) {
    downloadBlob(filename, makeBlob(text, mime, bom));
  }

  /* ---------- 发到微信 ---------- */

  /** 当前浏览器能不能把文件交给系统分享面板（手机上可以选「微信」） */
  function shareSupported() {
    if (!navigator.canShare || !navigator.share || typeof File !== 'function') return false;
    try {
      return navigator.canShare({ files: [new File([new Blob(['x'])], 't.txt', { type: 'text/plain' })] });
    } catch (e) { return false; }
  }

  function inWeChat() { return /MicroMessenger/i.test(navigator.userAgent || ''); }

  /**
   * 把文件发出去：手机上唤起系统分享面板（可直接选微信、发给同事或自己）；
   * 电脑或微信内置浏览器不支持时，退回「下载」，并告诉用户手动发。
   * @returns Promise<boolean> true = 已通过分享面板发出
   */
  function shareText(filename, text, mime, bom) {
    var file = null;
    try {
      file = new File([makeBlob(text, mime, bom)], filename, { type: mime || 'text/plain' });
    } catch (e) { file = null; }

    if (file && shareSupported() && navigator.canShare({ files: [file] })) {
      return navigator.share({ files: [file], title: filename })
        .then(function () { return true; })
        .catch(function () { downloadText(filename, text, mime, bom); return false; });
    }
    downloadText(filename, text, mime, bom);
    return Promise.resolve(false);
  }

  function downloadCsv(filename, text) {
    downloadText(filename, text, 'text/csv', true);
  }

  function csvCell(v) {
    var s = String(v == null ? '' : v);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  function exportRankCsv() {
    var pid = curPid(), p = P.get(pid), st = pst();
    var rows = roundRows();
    var label = '第' + st.round + '轮';
    if (!rows.length) { rows = bestRows(); label = '最好成绩'; }
    if (!rows.length) { toast('没有可导出的成绩'); return; }

    var unitHead = p.unit ? '(' + p.unit + ')' : '';
    var lines = ['名次,学号,姓名,性别,' + p.name + unitHead + ',国标得分,犯规'];
    rows.forEach(function (r) {
      var sc = r.foul ? null : P.scoreOf(pid, r.gender, r.v, gradeOf());
      lines.push([r.rank || '', csvCell(r.no), csvCell(r.name), r.gender,
        r.v == null ? '' : r.v.toFixed(P.digitsOf(pid)), sc ? sc.s : '', r.foul ? '是' : ''].join(','));
    });
    downloadCsv('成绩_' + p.name + '_' + cls().name + '_' + label + '_' + today() + '.csv', lines.join('\r\n'));
    toast('已导出');
  }

  function exportAllCsv(share) {
    var c = cls();
    if (!c.students.length) { toast('这个班的名单是空的'); return; }

    var head = ['姓名', '性别', '学号']
      .concat(P.LIST.map(function (p) { return p.name; }))
      .concat(P.LIST.map(function (p) { return p.name + '得分'; }))
      .concat(['体测总分', '评价']);
    var lines = [head.map(csvCell).join(',')];

    c.students.slice().sort(function (a, b) {
      if (a.gender !== b.gender) return a.gender === '男' ? -1 : 1;
      return byNo(a, b);
    }).forEach(function (s) {
      var row = [s.name, s.gender, s.no || ''];
      P.LIST.forEach(function (p) {
        var v = allMode === 'best' ? bestOf(s, p.id) : lastOf(s, p.id);
        row.push(v == null ? '' : (P.get(p.id).clock ? P.fmt(p.id, v) : v.toFixed(P.digitsOf(p.id))));
      });
      P.LIST.forEach(function (p) {
        var v = allMode === 'best' ? bestOf(s, p.id) : lastOf(s, p.id);
        var sc = scoreOf(s, p.id, v);
        row.push(sc ? sc.s : '');
      });
      var tt = totalOf(s);
      row.push(tt ? fmtAvg(tt.total) : '');
      row.push(tt ? evalWord(tt.level) : '');
      lines.push(row.map(csvCell).join(','));
    });

    var text = lines.join('\r\n');
    var fname = '全班总表_' + c.name + '_' + today() + '.csv';
    if (share) {
      shareText(fname, text, 'text/csv', true).then(function (sent) {
        toast(sent ? '已发送' : '已下载，可手动发到微信');
      });
      return;
    }
    downloadCsv(fname, text);
    toast('总表已导出');
  }

  function downloadTemplate() {
    var rows = [
      ['学号', '姓名', '性别', '成绩'],
      ['01', '张三', '男', '7.85'],
      ['02', '李四', '女', '9.15'],
      ['03', '王五', '男', '8.40']
    ];
    var csvFallback = function () {
      downloadCsv('体测名单模板.csv', rows.map(function (r) { return r.join(','); }).join('\r\n'));
      toast('Excel 组件没加载成功，已下载 CSV 模板');
    };
    var make = function () {
      try {
        var wb = XLSX.utils.book_new();
        var ws = XLSX.utils.aoa_to_sheet(rows);
        XLSX.utils.book_append_sheet(wb, ws, '名单');
        XLSX.writeFile(wb, '体测名单模板.xlsx');
        toast('Excel 模板已下载');
      } catch (e) { csvFallback(); }
    };
    if (typeof XLSX === 'undefined') {
      setMsg('正在加载 Excel 组件…', '');
      ensureXLSX(make);
      return;
    }
    make();
  }

  /* ================= 备份 / 恢复 / 合并 ================= */

  var BACKUP_FORMAT = 'pe-timer-backup';

  function setBkMsg(text, cls2) {
    var el = $('backupMsg');
    if (!el) return;
    el.textContent = text;
    el.className = 'msg ' + (cls2 || '');
  }

  function stamp() {
    var d = new Date();
    return d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) +
      '_' + pad2(d.getHours()) + pad2(d.getMinutes());
  }

  function totalsOf(classes) {
    var stuN = 0, recN = 0;
    (classes || []).forEach(function (c) {
      stuN += c.students.length;
      c.students.forEach(function (s) {
        Object.keys(s.scores || {}).forEach(function (k) { recN += s.scores[k].length; });
      });
    });
    return { stu: stuN, rec: recN };
  }

  function backupAll(share) {
    var t = totalsOf(DB.classes);
    if (!t.stu) { toast('还没有学生，没有可备份的内容'); return; }

    var payload = {
      format: BACKUP_FORMAT,
      version: 3,
      app: '体育测试助手',
      exportedAt: new Date().toISOString(),
      activeClass: cls().name,
      projects: P.IDS,
      classes: DB.classes.map(function (c) {
        var rounds = {};
        P.IDS.forEach(function (pid) { rounds[pid] = (c.proj[pid] || {}).round || 1; });
        return {
          name: c.name,
          grade: c.grade || 2,
          rounds: rounds,
          students: c.students.map(function (s) {
            var sc = {};
            Object.keys(s.scores || {}).forEach(function (pid) {
              if (!P.has(pid)) return;
              sc[pid] = s.scores[pid].map(function (r) {
                return { v: r.v, round: r.round || 1, date: r.date || '', foul: !!r.foul };
              });
            });
            return { no: s.no || '', name: s.name, gender: s.gender, scores: sc };
          })
        };
      })
    };

    var fname = '体测备份_' + stamp() + '.json';
    var json = JSON.stringify(payload, null, 1);
    var info = DB.classes.length + ' 个班 / ' + t.stu + ' 人 / ' + t.rec + ' 条成绩';

    if (!share) {
      downloadText(fname, json, 'application/json');
      setBkMsg('已备份 ' + info + '：' + fname, 'ok');
      toast('备份已下载');
      return;
    }

    shareText(fname, json, 'application/json').then(function (sent) {
      setBkMsg((sent ? '已发送：' : '已下载：') + fname + '（' + info + '）'
        + (sent ? '' : '，可手动发到微信'), 'ok');
      toast(sent ? '已发送' : '已下载，可手动发到微信');
    });
  }

  /* ---------- 从微信导入：说明 + 选文件 ---------- */

  function wechatHelpText() {
    var ua = navigator.userAgent || '';
    var ios = /iPhone|iPad|iPod/i.test(ua);
    var wx = inWeChat();

    if (wx) {
      return '<p class="mb-tip">你正在<b>微信内置浏览器</b>里，它不允许网页直接读聊天文件。</p>' +
        '<ol class="mb-ol"><li>点右上角「<b>…</b>」→「<b>在浏览器打开</b>」</li>' +
        '<li>回到本页，再点一次「从微信导入」</li></ol>';
    }
    if (ios) {
      return '<ol class="mb-ol">' +
        '<li>在微信里点开那个名单文件（Excel）</li>' +
        '<li>右上角「<b>…</b>」→「<b>存储到"文件"</b>」→ 存到「我的 iPhone」</li>' +
        '<li>回到这里点下面的「去选文件」，选刚存的那个</li></ol>' +
        '<p class="mb-tip">存过一次后，系统会记住位置，下次在「最近项目」里就能找到。</p>';
    }
    return '<ol class="mb-ol">' +
      '<li>在微信里点开名单文件 → 右上角「<b>…</b>」→「<b>保存到手机</b>」或「用其他应用打开」</li>' +
      '<li>回到这里点下面的「去选文件」</li>' +
      '<li>在文件列表里找「<b>下载 / Download</b>」或「最近」，文件名一般是 <b>xxx.xlsx</b></li></ol>' +
      '<p class="mb-tip">微信里的文件不能直接被网页读取，这是手机系统的限制，任何网站都做不到。</p>';
  }

  function wechatImport() {
    ask({
      title: '从微信导入名单',
      body: wechatHelpText(),
      ok: '去选文件',
      cancel: '知道了'
    }).then(function (r) {
      if (r) $('fileInput').click();
    });
  }

  function cleanIncoming(arr) {
    return (Array.isArray(arr) ? arr : []).filter(function (s) {
      return s && String(s.name || '').trim();
    }).map(function (s) {
      var scores = {};
      var src = (s.scores && typeof s.scores === 'object') ? s.scores : null;

      if (src) {
        Object.keys(src).forEach(function (pid) {
          if (!P.has(pid)) return;
          var arr2 = (Array.isArray(src[pid]) ? src[pid] : []).map(cleanRec).filter(Boolean);
          if (arr2.length) scores[pid] = arr2;
        });
      } else {
        // 旧备份（v2）：history / lastTime 全是 50 米
        var hist = [];
        (Array.isArray(s.history) ? s.history : []).forEach(function (h) {
          if (h && typeof h.t === 'number' && isFinite(h.t)) hist.push({ v: h.t, round: h.round || 1, date: String(h.date || ''), foul: false });
        });
        if (!hist.length && typeof s.lastTime === 'number' && isFinite(s.lastTime)) {
          hist.push({ v: s.lastTime, round: 1, date: '', foul: false });
        }
        if (hist.length) scores.sprint50 = hist;
      }

      return {
        no: String(s.no == null ? '' : s.no),
        name: String(s.name).trim(),
        gender: s.gender === '女' ? '女' : '男',
        scores: scores
      };
    });
  }

  function restoreBackup(file) {
    if (!file) return;

    var reader = new FileReader();
    reader.onerror = function () { setBkMsg('文件读不出来，换一个再试', 'err'); };

    reader.onload = function (e) {
      var data;
      try { data = JSON.parse(String(e.target.result)); }
      catch (err) { setBkMsg('这不是有效的备份文件（内容读不出来，可能选错了文件）', 'err'); return; }

      if (!data || data.format !== BACKUP_FORMAT) {
        setBkMsg('这不是本应用导出的备份文件', 'err'); return;
      }

      var incoming = [];
      if (Array.isArray(data.classes) && data.classes.length) {
        data.classes.forEach(function (c, i) {
          var list = cleanIncoming(c && c.students);
          if (!list.length) return;
          var rounds = {};
          P.IDS.forEach(function (pid) {
            var r = (c && c.rounds && c.rounds[pid]) || (pid === 'sprint50' && c.round) || 1;
            rounds[pid] = r > 0 ? r : 1;
          });
          var gr = (c && (c.grade === 1 || c.grade === 2 || c.grade === 3)) ? c.grade : 2;
          incoming.push({ name: String((c && c.name) || ('班级' + (i + 1))), grade: gr, rounds: rounds, students: list });
        });
      }

      if (!incoming.length) { setBkMsg('备份里没有学生数据', 'err'); return; }

      var nStu = 0, nRec = 0;
      incoming.forEach(function (c) {
        nStu += c.students.length;
        c.students.forEach(function (s) {
          Object.keys(s.scores).forEach(function (k) { nRec += s.scores[k].length; });
        });
      });
      var when = '';
      try { when = data.exportedAt ? new Date(data.exportedAt).toLocaleString('zh-CN') : ''; } catch (err) {}

      ask({
        title: '导入备份',
        body: '备份时间：' + (when || '未知') + '<br>' +
          '内容：<b>' + incoming.length + ' 个班 / ' + nStu + ' 人 / ' + nRec + ' 条成绩</b><br><br>' +
          '<b>合并</b>：并到现有数据里，同一个人同一天同一个成绩不会重复，两边都不丢。<br>' +
          '<b>替换</b>：把本机数据全换掉。',
        ok: '合并', alt: '替换', cancel: '取消'
      }).then(function (r) {
        if (!r) { setBkMsg('已取消', ''); return; }
        if (r.act === 'alt') doReplace(incoming, nStu, nRec);
        else doMerge(incoming);
      });
    };

    reader.readAsText(file, 'utf-8');
  }

  function doReplace(incoming, nStu, nRec) {
    DB.classes = incoming.map(function (ic) {
      var k = newClass(ic.name);
      k.grade = ic.grade || 2;
      k.students = ic.students.map(function (s) {
        return { id: uid(), no: s.no, name: s.name, gender: s.gender, scores: s.scores };
      });
      P.IDS.forEach(function (pid) { k.proj[pid].round = ic.rounds[pid] || 1; });
      return k;
    });
    DB.activeId = DB.classes[0].id;
    undoStack = [];
    expanded = {};
    pickQuery = '';
    showDone = false;
    haltTimer(); running = false;
    save(); renderAll();
    setBkMsg('已替换为 ' + DB.classes.length + ' 个班 / ' + nStu + ' 人 / ' + nRec + ' 条成绩', 'ok');
    toast('替换完成');
  }

  function doMerge(incoming) {
    var addStu = 0, addRec = 0, dupRec = 0;

    incoming.forEach(function (ic) {
      var target = DB.classes.filter(function (c) { return c.name === ic.name; })[0];
      if (!target) {
        target = newClass(ic.name);
        target.grade = ic.grade || 2;
        P.IDS.forEach(function (pid) { target.proj[pid].round = ic.rounds[pid] || 1; });
        DB.classes.push(target);
      } else {
        if (ic.grade && target.grade !== ic.grade && target.grade === 2) target.grade = ic.grade;
        P.IDS.forEach(function (pid) {
          var t = ic.rounds[pid] || 1;
          if (t > target.proj[pid].round) target.proj[pid].round = t;   // 轮次取大的那个
        });
      }

      ic.students.forEach(function (ns) {
        var t = target.students.filter(function (s) {
          return s.name === ns.name && String(s.no) === String(ns.no);
        })[0] || target.students.filter(function (s) { return s.name === ns.name; })[0];

        if (!t) {
          target.students.push({ id: uid(), no: ns.no, name: ns.name, gender: ns.gender, scores: ns.scores });
          addStu++;
          Object.keys(ns.scores).forEach(function (k) { addRec += ns.scores[k].length; });
          return;
        }

        Object.keys(ns.scores).forEach(function (pid) {
          var arr = recs(t, pid);
          ns.scores[pid].forEach(function (r) {
            var dup = arr.some(function (o) {
              return Math.abs(o.v - r.v) < 1e-6 && String(o.date) === String(r.date);
            });
            if (dup) { dupRec++; return; }
            arr.push({ v: r.v, round: r.round || 1, date: r.date || '', foul: !!r.foul });
            addRec++;
          });
        });
      });
    });

    undoStack = [];
    haltTimer(); running = false;
    save(); renderAll();
    setBkMsg('合并完成：新增 ' + addStu + ' 人，补入 ' + addRec + ' 条成绩' +
      (dupRec ? '，跳过 ' + dupRec + ' 条重复' : ''), 'ok');
    toast('已合并');
  }

  /* ================= 交互绑定 ================= */

  function switchTab(name) {
    // 顺序：先选年级 → 选班 → 再选项目 → 才能进测试
    if (name === 'test') syncPickedFromDom();
    if (name === 'test' && !DB.classPicked) {
      ask({ title: '先选择班级', body: '请用首页或<b>顶部第二栏</b>的<b>年级</b>、<b>班级</b>下拉各选一次，<b>班级下拉里要显示出班名</b>（例如「初三9班」），然后才能开始测试。', ok: '去选择' })
        .then(function () { switchTab('home'); });
      return;
    }
    if (name === 'test' && !DB.projPicked) {
      ask({ title: '先选择项目', body: '请先用<b>项目下拉菜单</b>选要测的项目（50米、立定跳远…），下拉里要显示出项目名，再开始测试。', ok: '去选项目' })
        .then(function () { switchTab('home'); });
      return;
    }
    // 首页不重复显示顶部那一组「当前班级名 + 项目下拉」，其它页面照常显示
    try { document.body.dataset.tab = name; } catch (e) {}
    Array.prototype.forEach.call(document.querySelectorAll('.tab'), function (t) {
      t.classList.toggle('active', t.dataset.tab === name);
    });
    Array.prototype.forEach.call(document.querySelectorAll('.view'), function (v) {
      v.classList.toggle('active', v.id === 'view-' + name);
    });
    if (name === 'home') renderHome();
    else if (name === 'test') renderTest();
    else if (name === 'rank') renderRank();
    else if (name === 'all') renderAllTable();
    else if (name === 'roster') renderRoster();
    applyPermissions();
  }

  /* ============ 清空本班成绩（每个账号都能用） ============
     只清当前班级所有学生的成绩，名单、班级、项目设置都不动；
     清空前自动留一份快照，5 分钟内可撤销（快照只存在本机）。 */
  var PE_CLEAR_KEY = 'pe_lastclear_v1';

  function readPeClearSnap() {
    try {
      var raw = JSON.parse(localStorage.getItem(PE_CLEAR_KEY) || 'null');
      if (!raw || !raw.at || !raw.students) return null;
      return raw;
    } catch (e) { return null; }
  }

  function countPeScores(c) {
    var n = 0;
    (c.students || []).forEach(function (s) {
      Object.keys(s.scores || {}).forEach(function (pid) {
        n += (s.scores[pid] || []).filter(function (r) { return !r.del; }).length;
      });
    });
    return n;
  }

  function clearScores() {
    var c = cls(), n = countPeScores(c);
    if (!n) { toast('本来就没有成绩'); return; }
    ask({
      title: '清空本班成绩',
      body: '班级：<b>' + esc(c.name) + '</b><br>共 <b>' + n + '</b> 条成绩（全部项目、全部轮次）。<br><br>' +
        '只清成绩，<b>名单不动</b>。清空前会自动留一份，<b>5 分钟内可撤销</b>。',
      ok: '确认清空', cancel: '取消'
    }).then(function (r) {
      if (!r) return;
      try {
        localStorage.setItem(PE_CLEAR_KEY, JSON.stringify({
          at: Date.now(), cid: c.id, students: JSON.stringify(c.students)
        }));
      } catch (e) {}
      c.students.forEach(function (s) { s.scores = {}; });
      P.IDS.forEach(function (pid) { c.proj[pid] = newProjState(); });
      undoStack = [];
      expanded = {};
      haltTimer(); running = false;
      save(); renderAll();
      setMsg('');
      toast('已清空「' + c.name + '」全部成绩');
    });
  }

  function undoClear() {
    var snap = readPeClearSnap();
    if (!snap) { toast('没有可撤销的清空'); updateUndoClearBtn(); return; }
    if (Date.now() - snap.at > 5 * 60 * 1000) {
      try { localStorage.removeItem(PE_CLEAR_KEY); } catch (e) {}
      updateUndoClearBtn();
      toast('超过 5 分钟，撤销入口已关闭');
      return;
    }
    var c = cls();
    if (c.id !== snap.cid) { toast('已经切到别的班，撤销不了'); return; }
    try { c.students = JSON.parse(snap.students); } catch (e) { toast('快照读不出来'); return; }
    try { localStorage.removeItem(PE_CLEAR_KEY); } catch (e) {}
    undoStack = [];
    save(); renderAll();
    updateUndoClearBtn();
    toast('已撤销清空，成绩回来了');
  }

  function updateUndoClearBtn() {
    var b = $('btnUndoClear');
    if (!b) return;
    var snap = readPeClearSnap();
    var ok = !!snap && (Date.now() - snap.at < 5 * 60 * 1000) && snap.cid === cls().id;
    b.hidden = !ok;
    b.style.display = ok ? '' : 'none';
    if (ok) {
      var left = Math.max(0, Math.ceil((5 * 60 * 1000 - (Date.now() - snap.at)) / 1000));
      b.textContent = '撤销清空（' + left + ' 秒）';
    }
  }

  /* ================= 权限：全校名单只能由管理员上传 / 修改 ================= */
  /** 是否管理员（账号体系以 Auth.isOwner() 为准；离线自检替身也提供同款接口） */
  function isAdmin() {
    return !!(window.Auth && window.Auth.isOwner && window.Auth.isOwner());
  }
  function denyRoster(msg) {
    toast(msg || '名单由管理员统一上传，老师只能选择班级并录入成绩');
    return false;
  }

  /* ================= 一键清空全部名单 / 班级（只有管理员） ================= */

  /** 清空前强制留一份完整备份，格式和「备份全部数据」一致，可直接用「合并备份」恢复 */
  function downloadWipeBackup() {
    var payload = {
      format: BACKUP_FORMAT, version: 3, app: '体育测试助手', kind: 'wipe-backup',
      exportedAt: new Date().toISOString(), activeClass: cls().name, projects: P.IDS,
      classes: DB.classes.map(function (c) {
        var rounds = {};
        P.IDS.forEach(function (pid) { rounds[pid] = (c.proj[pid] || {}).round || 1; });
        return {
          name: c.name, grade: c.grade || 2, rounds: rounds,
          students: c.students.map(function (s) {
            var sc = {};
            Object.keys(s.scores || {}).forEach(function (pid) {
              if (!P.has(pid)) return;
              sc[pid] = s.scores[pid].map(function (r) {
                return { v: r.v, round: r.round || 1, date: r.date || '', foul: !!r.foul };
              });
            });
            return { no: s.no || '', name: s.name, gender: s.gender, scores: sc };
          })
        };
      })
    };
    downloadText('清空前备份_' + stamp() + '.json', JSON.stringify(payload, null, 1), 'application/json');
  }

  function wipeAll() {
    var t = totalsOf(DB.classes);
    ask({
      title: '一键清空全部名单、班级',
      body: '将清空 <b>' + DB.classes.length + ' 个班 / ' + t.stu + ' 人 / ' + t.rec + ' 条成绩</b>，' +
        '所有班级一起移除，本机恢复成 1 个空班。<br><br>' +
        '系统会先<b>自动下载一份完整备份</b>，接着还要再输入「清空」两个字才真正执行。' +
        '<br>云端只打删除标记、不物理删，误删可用备份恢复。',
      ok: '下一步：下载备份', cancel: '取消'
    }).then(function (r1) {
      if (!r1 || r1.act !== 'ok') return;
      downloadWipeBackup();
      return ask({
        title: '最后确认',
        body: '备份已下载到本机，请确认文件名里有「清空前备份」。<br>' +
          '请输入 <b>清空</b> 两个字继续：<br>' +
          '<input id="wipeWord" class="inp" style="width:100%;margin-top:8px" placeholder="在这里输入：清空" autocomplete="off">',
        ok: '确认清空', cancel: '取消'
      }).then(function (r2) {
        if (!r2 || r2.act !== 'ok') return;
        var word = String((r2.values && r2.values[0]) || '').trim();
        if (word !== '清空') { toast('输入的不是「清空」，已取消'); return; }
        doWipeAll();
      });
    });
  }

  function doWipeAll() {
    var ids = DB.classes.map(function (c) { return c.id; });
    var one = newClass('一班');
    DB.classes = [one];
    DB.activeId = one.id;
    DB.classPicked = false;
    DB.projPicked = false;
    DB.customMode = false; DB.customIds = [];
    DB.homeGrade = 0;
    undoStack = []; expanded = {};
    haltTimer(); running = false;
    // 云端：旧班逐个打删除标记（只标不删）
    ids.forEach(function (id) {
      if (window.PeSync && window.PeSync.drop) { try { window.PeSync.drop(id); } catch (e) {} }
    });
    save(); renderAll();
    // 兜底：把云端所有未删的班也打上标记，别的设备不会把旧名单拉回来
    if (window.PeSync && window.PeSync.wipeCloud) {
      try {
        window.PeSync.wipeCloud().then(function (n) {
          if (n) toast('云端已同步清除 ' + n + ' 个班');
        }).catch(function () {});
      } catch (e) {}
    }
    toast('已清空全部班级和名单，备份文件已下载');
    // 两个软件数据隔离，各留各的备份：给个直达入口，免得漏清另一边
    setTimeout(function () {
      ask({
        title: '另一个软件也要清空吗？',
        body: '「国标体测」已清空并留好备份。<br>田径队那边的名单还在，要到它自己的页面再点一次「一键清空」（会另存一份备份，两份数据不会混在一起）。',
        ok: '去田径队清空', cancel: '稍后再说'
      }).then(function (r) {
        if (r && r.act === 'ok') location.href = '/' + (location.search || '');
      });
    }, 800);
  }

  /** 每次重绘都按角色收一次界面：藏起所有能改名单的入口 */
  function applyPermissions() {
    var admin = isAdmin();
    Array.prototype.forEach.call(document.querySelectorAll('[data-admin]'), function (el) {
      el.hidden = !admin;
      el.style.display = admin ? '' : 'none';   // 防止组件 CSS 的 display 覆盖 hidden 属性
    });
    var ci = $('className');
    if (ci) {
      ci.readOnly = !admin;
      ci.title = admin ? '在名单页改这里就是给班级改名' : '只有管理员能改班级名';
    }
    var nb = $('btnNewClass');
    if (nb) nb.style.display = admin ? '' : 'none';
    var seg = $('gradeSeg');
    if (seg) seg.title = admin ? '选择国标评分表对应的年级' : '年级由管理员设定';
    var tip = $('rosterPermTip');
    if (tip) {
      tip.hidden = false;
      tip.textContent = '班级数和每班人数都没有上限，可以自由建班、导入或手动添加名单；换手机、清缓存之前，请先点顶部「备份」存一份。';
    }
  }

  function renderAll() {
    fixGender();
    renderHome();
    renderClasses();
    renderRoster();
    renderTest();
    renderRank();
    renderAllTable();
    renderGenderSeg();
    renderProjects();
    renderGuide();
    renderHdPick();
    applyPermissions();
    updateUndoClearBtn();
    renderWho();
  }

  function bind() {
    Array.prototype.forEach.call(document.querySelectorAll('.tab'), function (t) {
      t.addEventListener('click', function () { switchTab(t.dataset.tab); });
    });

    $('className').addEventListener('change', function () {
      var c = cls();
      var name = canonicalClassName($('className').value.trim()) || '未命名班级';
      if (DB.classes.some(function (x) { return x !== c && x.name === name; })) {
        $('className').value = c.name;
        toast('已经有「' + name + '」这个班了，换个名字'); return;
      }
      c.name = name;
      var g = parseGradeFromName(name).grade;    // 改名同时把年级归位
      if (g) c.grade = g;
      $('className').value = c.name;
      save(); renderAll();
      toast('班级已改名为「' + c.name + '」');
    });

    if ($('btnNewClass')) $('btnNewClass').addEventListener('click', openNewClass);
    $('btnNewClassOk').addEventListener('click', createClass);
    $('btnNewClassCancel').addEventListener('click', closeNewClass);
    $('newClassName').addEventListener('keydown', function (e) { if (e.key === 'Enter') createClass(); });
    $('btnDelClass').addEventListener('click', deleteClass);
    ['btnWipeAll', 'btnWipeAllHome'].forEach(function (id) {
      if ($(id)) $(id).addEventListener('click', wipeAll);
    });

    // 「选择文件导入」现在是 label[for=fileInput]，浏览器原生触发，不再用脚本点隐藏 input
    // （微信 / QQ 浏览器会拦掉脚本对隐藏 input 的 click，表现就是「点了没反应」）
    $('fileInput').addEventListener('change', function (e) {
      handleFile(e.target.files[0]);
      e.target.value = '';
    });
    $('btnTemplate').addEventListener('click', downloadTemplate);
    if ($('btnWechatIn')) $('btnWechatIn').addEventListener('click', wechatImport);

    var doBackup = function () { backupAll(); };
    var pickRestore = function () { $('backupInput').click(); };
    ['btnBackup', 'btnBackupHome'].forEach(function (id) { if ($(id)) $(id).addEventListener('click', doBackup); });
    ['btnRestore', 'btnRestoreHome'].forEach(function (id) { if ($(id)) $(id).addEventListener('click', pickRestore); });
    if ($('btnShareBk')) $('btnShareBk').addEventListener('click', function () { backupAll(true); });
    $('backupInput').addEventListener('change', function (e) {
      restoreBackup(e.target.files[0]);
      e.target.value = '';
    });

    $('btnAdd').addEventListener('click', addStudent);
    $('newName').addEventListener('keydown', function (e) { if (e.key === 'Enter') addStudent(); });

    if ($('btnGoRoster')) $('btnGoRoster').addEventListener('click', function () { switchTab('roster'); });
    if ($('btnGoAll')) $('btnGoAll').addEventListener('click', function () { switchTab('all'); });

    $('assignSearch').addEventListener('input', function () {
      pickQuery = $('assignSearch').value;
      renderPick();
    });

    $('btnShowDone').addEventListener('click', function () {
      showDone = !showDone;
      renderPick();
    });

    $('pickList').addEventListener('click', function (e) {
      var b = e.target.closest ? e.target.closest('.prow') : null;
      if (!b) return;
      tapStudent(b.dataset.sid);
    });

    $('btnStart').addEventListener('click', function () {
      syncPickedFromDom();
      if (!DB.classPicked) {
        ask({ title: '先选择班级', body: '请先用首页的<b>年级</b>和<b>班级</b>下拉各选一次，班级下拉里要显示出班名。', ok: '去选择' })
          .then(function () { switchTab('home'); });
        return;
      }
      if (!DB.projPicked) {
        ask({ title: '先选择项目', body: '请先用<b>项目下拉菜单</b>选要测的项目（50米、立定跳远…），再开始测试。', ok: '去选项目' })
          .then(function () { switchTab('home'); });
        return;
      }
      pressTimer();
    });
    $('btnStop').addEventListener('click', stopTiming);
    $('btnUndo').addEventListener('click', undo);
    $('btnFinish').addEventListener('click', finishRound);
    $('btnFinish2').addEventListener('click', finishRound);
    $('btnExport').addEventListener('click', exportRankCsv);
    $('btnExportAll').addEventListener('click', function () { exportAllCsv(false); });
    if ($('btnShareAll')) $('btnShareAll').addEventListener('click', function () { exportAllCsv(true); });

    Array.prototype.forEach.call(document.querySelectorAll('#allMode .seg-btn'), function (b) {
      b.addEventListener('click', function () {
        allMode = b.dataset.mode;
        Array.prototype.forEach.call(document.querySelectorAll('#allMode .seg-btn'), function (x) {
          x.classList.toggle('active', x === b);
        });
        renderAllTable();
      });
    });

    $('btnClearScores').addEventListener('click', clearScores);
    $('btnUndoClear').addEventListener('click', undoClear);
    setInterval(function () { try { updateUndoClearBtn(); } catch (e) {} }, 1000);

    $('btnClear').addEventListener('click', function () {
      var c = cls();
      if (!c.students.length) { toast('名单已经是空的'); return; }
      ask({
        title: '清空名单',
        body: '清空「' + esc(c.name) + '」全部 <b>' + c.students.length + '</b> 名学生？<br>全部项目的成绩一起删除，<b>不可恢复</b>。',
        ok: '清空', cancel: '取消'
      }).then(function (r) {
        if (!r) return;
        c.students = [];
        P.IDS.forEach(function (pid) { c.proj[pid] = newProjState(); });
        undoStack = [];
        expanded = {};
        haltTimer(); running = false;
        save(); renderAll();
        setMsg('');
        toast('已清空');
      });
    });

    // 弹层按钮
    $('modalOk').addEventListener('click', function () {
      closeModal({ act: 'ok', values: modalValues() });
    });
    $('modalBody').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        closeModal({ act: 'ok', values: modalValues() });
      }
    });
    $('modalCancel').addEventListener('click', function () { closeModal(null); });
    $('modalMask').addEventListener('click', function () { closeModal(null); });
    var alt = $('modalAlt');
    if (alt) alt.addEventListener('click', function () { closeModal({ act: 'alt', values: modalValues() }); });

    // 列表右侧滑块
    (function bindBar() {
      var list = $('pickList'), bar = $('pickBar'), thumb = $('pickThumb');
      var dragging = false, startY = 0, startTop = 0;

      thumb.addEventListener('pointerdown', function (e) {
        e.preventDefault(); e.stopPropagation();
        dragging = true;
        startY = e.clientY;
        startTop = list.scrollTop;
        thumb.classList.add('drag');
        if (thumb.setPointerCapture) { try { thumb.setPointerCapture(e.pointerId); } catch (err) {} }
      });
      thumb.addEventListener('pointermove', function (e) {
        if (!dragging) return;
        e.preventDefault();
        var barH = bar.clientHeight || 0, thumbH = thumb.offsetHeight || 0;
        var max = barH - thumbH;
        if (max <= 0) return;
        var range = (list.scrollHeight || 0) - (list.clientHeight || 0);
        if (range <= 0) return;
        list.scrollTop = startTop + ((e.clientY - startY) / max) * range;
        updateBar();
      });
      var end = function () { dragging = false; thumb.classList.remove('drag'); };
      thumb.addEventListener('pointerup', end);
      thumb.addEventListener('pointercancel', end);

      bar.addEventListener('pointerdown', function (e) {
        if (e.target === thumb || (thumb.contains && thumb.contains(e.target))) return;
        var r = bar.getBoundingClientRect();
        var page = (list.clientHeight || 0) * 0.9;
        list.scrollTop += (e.clientY < r.top + r.height / 2) ? -page : page;
        updateBar();
      });
      list.addEventListener('scroll', updateBar);
    })();

    document.addEventListener('keydown', function (e) {
      if (/INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) return;
      if (e.code === 'Space') { e.preventDefault(); pressTimer(); return; }
      if (e.key === 'Backspace') { e.preventDefault(); undo(); return; }
      var n = parseInt(e.key, 10);
      if (n >= 1 && n <= 9 && !running && $('view-test').classList.contains('active')) {
        var rows = document.querySelectorAll('#pickList .prow');
        if (rows[n - 1]) tapStudent(rows[n - 1].dataset.sid);
      }
    });

    window.addEventListener('resize', updateBar);
  }

  /* ================= 启动 ================= */

  /**
   * 按账号权限裁剪：不是自己名下的班级不留在本机。
   * 保底：一个都不剩时什么都不裁（权限配错也不能让数据凭空消失）。
   */
  function applyScope() {
    if (!window.Auth || !window.Auth.canClass) return false;
    var keep = [], drop = 0;
    DB.classes.forEach(function (c) {
      if (window.Auth.canClass(c.id, c.name)) keep.push(c); else drop++;
    });
    if (!drop || !keep.length) return false;
    DB.classes = keep;
    if (!DB.classes.some(function (c) { return c.id === DB.activeId; })) DB.activeId = DB.classes[0].id;
    return true;
  }

  /* ================= 云端同步挂钩 =================
     pe-sync.js 在背后把改动推上云、把别人的改动拉回来；
     界面本身不需要知道自己在上云。 */
  window.PeApp = {
    getDB: function () { return DB; },
    /* 班名规范化工具（给自检用，也方便排查名单问题） */
    className: canonicalClassName,
    parseClass: parseGradeFromName,
    /* 顶部年级 / 班级下拉：给自检验证「只列有权限班级」 */
    allowedClasses: allowedClasses,
    renderHdPick: renderHdPick,
    /** 云端来的班：upserts 覆盖或新增，dels 移除 */
    applyRemote: function (patch) {
      if (!patch) return;
      (patch.dels || []).forEach(function (id) {
        DB.classes = DB.classes.filter(function (c) { return c.id !== id; });
      });
      (patch.upserts || []).forEach(function (it) {
        if (!it || !it.data) return;
        var c = normalizeClass(JSON.parse(JSON.stringify(it.data)), it.data.name);
        var i = -1;
        for (var k = 0; k < DB.classes.length; k++) if (DB.classes[k].id === c.id) { i = k; break; }
        if (i >= 0) DB.classes[i] = c;
        else DB.classes.push(c);
      });
      if (!DB.classes.length) {
        var one = newClass('一班');
        DB.classes = [one];
        DB.activeId = one.id;
      }
      if (!DB.classes.some(function (c) { return c.id === DB.activeId; })) DB.activeId = DB.classes[0].id;
      applyScope();
      fixGender();
      save(true);
      renderAll();
    }
  };

  function startAll() {
    DB = load();
    if (!P.has(DB.activeProject)) DB.activeProject = 'sprint50';
    DB.projPicked = false;                 // 每次进软件都必须手动选项目（防误测错项）
    DB.classPicked = false;                // 并且必须先点一次年级里的班
    fixGender();
    applyScope();
    save(true);        // 立刻回写迁移结果，避免下次打开又按旧结构重来
    bind();
    renderAll();
    renderWho();

    if (window.WSQuota) { try { window.WSQuota.report(DB); } catch (e) {} }

    if (window.PeSync) {
      window.PeSync.start({
        getDB: window.PeApp.getDB,
        applyRemote: window.PeApp.applyRemote,
        onStatus: function (s) {
          var bar = document.getElementById('cloudBar');
          if (!bar) return;
          var t = s.on ? (s.at ? '云端已同步' : '云端') : '离线 · 本机照常录';
          if (s.err) t += '（' + s.err + '）';
          bar.textContent = t;
          bar.className = 'cloudbar' + (s.on ? ' on' : ' off');
          bar.hidden = false;
        }
      });
    }
  }

  /** 顶部信息条：这一版没有账号，显示本机数据概况，并提供备份/恢复 */
  function renderWho() {
    var el = document.getElementById('whoBar');
    if (!el) return;
    var students = 0;
    (DB.classes || []).forEach(function (c) { students += (c.students || []).length; });
    el.hidden = false;
    el.innerHTML = '<span>本机 · ' + (DB.classes || []).length + ' 个班 · ' + students +
      ' 人</span>' +
      '<button id="whoBak" type="button">备份</button>' +
      '<button id="whoRes" type="button">恢复</button>';
    var b = document.getElementById('whoBak'), r = document.getElementById('whoRes');
    if (b) b.addEventListener('click', exportBackup);
    if (r) r.addEventListener('click', importBackup);
  }

  /** 备份成一个文件：换手机、清缓存之前先存一份 */
  function exportBackup() {
    try {
      var data = { app: 'wensmile-score', v: 1, at: new Date().toISOString(), db: DB };
      var blob = new Blob([JSON.stringify(data)], { type: 'application/json' });
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = '温笑体测备份-' + today() + '.json';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { try { URL.revokeObjectURL(a.href); a.remove(); } catch (e) {} }, 1500);
      toast('已生成备份文件，建议发到微信收藏或网盘');
    } catch (e) { toast('备份失败，请换一个浏览器再试'); }
  }

  /** 从备份文件恢复 */
  function importBackup() {
    var inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = '.json,application/json';
    inp.onchange = function () {
      var f = inp.files && inp.files[0];
      if (!f) return;
      var fr = new FileReader();
      fr.onload = function () {
        var d = null;
        try {
          var o = JSON.parse(String(fr.result));
          d = (o && o.db) ? o.db : o;
        } catch (e) { d = null; }
        if (!d || !Array.isArray(d.classes)) { toast('这个文件不是有效的备份'); return; }
        ask({ title: '恢复备份', body: '将用备份覆盖本机现有的名单和成绩，确定吗？', ok: '恢复', cancel: '取消' })
          .then(function (ok) {
            if (!ok) return;
            DB = migrate(d);
            undoStack = []; expanded = {};
            save(); renderAll(); renderWho();
            toast('已恢复备份');
          });
      };
      fr.readAsText(f);
    };
    inp.click();
  }

  if (window.Auth) {
    try { window.Auth.boot('pe').catch(function () {}); } catch (e) {}
    window.Auth.ready(function () { startAll(); });
  } else {
    startAll();
  }

})();
