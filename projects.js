/**
 * 项目定义与成绩计算（纯函数，可单独测试）
 *
 * kind:
 *   timed   —— 计时类（50米 / 800米 / 1000米）：发令计时，按冲线顺序点名字
 *   measure —— 计量类（立定跳远 / 坐位体前屈）：输一个数值（厘米）
 *   count   —— 计数类（引体向上 / 仰卧起坐）：输一个个数（个）
 *
 * dir: lower = 越小越好（计时），higher = 越大越好（跳远、个数）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Projects = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var LIST = [
    { id: 'sprint50', name: '50米',     short: '50米',    kind: 'timed',   unit: '秒',   dir: 'lower',  digits: 2, placeholder: '7.85' },
    { id: 'run800',   name: '800米',    short: '800米',   kind: 'timed',   unit: '',     dir: 'lower',  clock: true },
    { id: 'run1000',  name: '1000米',   short: '1000米',  kind: 'timed',   unit: '',     dir: 'lower',  clock: true },
    { id: 'longjump', name: '立定跳远', short: '跳远',    kind: 'measure', unit: '厘米', dir: 'higher', digits: 0, step: 1,   min: 0,   max: 350, placeholder: '185' },
    { id: 'sitreach', name: '坐位体前屈', short: '体前屈', kind: 'measure', unit: '厘米', dir: 'higher', digits: 1, step: 0.5, min: -30, max: 60, placeholder: '12.5' },
    { id: 'pullup',   name: '引体向上', short: '引体',    kind: 'count',   unit: '个',   dir: 'higher', digits: 0, step: 1,   min: 0,   max: 80, placeholder: '8' },
    { id: 'situp',    name: '仰卧起坐', short: '仰卧',    kind: 'count',   unit: '个',   dir: 'higher', digits: 0, step: 1,   min: 0,   max: 120, placeholder: '42' }
  ];

  var byId = {};
  LIST.forEach(function (p) { byId[p.id] = p; });
  var IDS = LIST.map(function (p) { return p.id; });

  function get(id) { return byId[id] || LIST[0]; }
  function has(id) { return !!byId[id]; }
  function isTimed(id) { return get(id).kind === 'timed'; }
  function digitsOf(id) { return get(id).digits || 0; }
  function unitOf(id) { return get(id).unit || ''; }
  function kindLabel(id) {
    var k = get(id).kind;
    return k === 'timed' ? '计时' : (k === 'measure' ? '测量' : '计数');
  }

  function pad2(n) { return String(n).padStart(2, '0'); }

  /** 数值 → 展示文字（不含单位） */
  function fmt(id, v) {
    var p = get(id);
    if (v == null || typeof v !== 'number' || !isFinite(v)) return '—';
    if (p.clock) {
      var tot = Math.round(v);
      var m = Math.floor(tot / 60), s = tot % 60;
      return m + '\'' + pad2(s) + '"';
    }
    return Number(v).toFixed(digitsOf(id));
  }

  /** 数值 → 带单位（用于提示语） */
  function fmtUnit(id, v) {
    var p = get(id);
    if (v == null) return '—';
    if (p.clock) return fmt(id, v);
    return fmt(id, v) + (p.unit ? ' ' + p.unit : '');
  }

  /** a 是否比 b 更好（null 视为没有） */
  function better(id, a, b) {
    if (a == null || !isFinite(a)) return false;
    if (b == null || !isFinite(b)) return true;
    return get(id).dir === 'lower' ? a < b : a > b;
  }

  /** 一组成绩记录里的最好值 */
  function bestOf(id, records) {
    var best = null;
    (records || []).forEach(function (r) {
      if (!r || r.foul) return;
      if (typeof r.v !== 'number' || !isFinite(r.v)) return;
      if (best == null || better(id, r.v, best)) best = r.v;
    });
    return best;
  }

  /** 一组成绩记录里的最近一次（最后一条） */
  function lastOf(id, records) {
    var arr = records || [];
    for (var i = arr.length - 1; i >= 0; i--) {
      var r = arr[i];
      if (r && !r.foul && typeof r.v === 'number' && isFinite(r.v)) return r.v;
    }
    return null;
  }

  /**
   * 排名：rows = [{ v, foul }]，按项目方向排，犯规/无成绩排最后，并列同名次
   * @returns 新数组（前面是有效成绩，后面是无效的），每行带 rank
   */
  function rankRows(id, rows) {
    var lower = get(id).dir === 'lower';
    var valid = (rows || []).filter(function (r) {
      return r && r.v != null && !r.foul && isFinite(r.v);
    }).sort(function (a, b) { return lower ? a.v - b.v : b.v - a.v; });

    var rank = 0, prev = null;
    valid.forEach(function (r, i) {
      if (prev == null || Math.abs(r.v - prev) > 1e-9) { rank = i + 1; prev = r.v; }
      r.rank = rank;
    });
    (rows || []).forEach(function (r) { if (!valid.some(function (x) { return x === r; })) r.rank = null; });
    return valid.concat((rows || []).filter(function (r) {
      return r.v == null || r.foul || !isFinite(r.v);
    }));
  }

  /** 男女分开排名：男生在前，各自从第 1 名开始 */
  function rankByGender(id, rows) {
    var out = [];
    ['男', '女'].forEach(function (g) {
      var sub = (rows || []).filter(function (r) { return (r.gender === '女' ? '女' : '男') === g; });
      if (sub.length) out = out.concat(rankRows(id, sub));
    });
    return out;
  }

  /* ================= 评分：国家学生体质健康标准（2014 年修订） =================
   * 依据教育部《国家学生体质健康标准（2014 年修订）》（教体艺〔2014〕5 号）
   * 初中阶段单项评分表（七年级/八年级/九年级，男/女分列，每项 20 个分值档）。
   * 这是全国统一的「国标」，广东省各级学校体质健康测试即按此执行。
   *
   * 表结构：GB[项目][性别] = [[分值, 初一, 初二, 初三], ...]，成绩从好到差。
   * 计时项目单位是秒，跳远/体前屈是厘米，引体向上/仰卧起坐是个。
   * 引体向上在 78/74/70/66/62 档国标对初中不设值，故为 null（只有小学仰卧起坐用）。
   */
  var GB = {
    sprint50: {
      '男': [
        [100, 7.8, 7.5, 7.3], [95, 7.9, 7.6, 7.4], [90, 8.0, 7.7, 7.5], [85, 8.1, 7.8, 7.6],
        [80, 8.2, 7.9, 7.7], [78, 8.4, 8.1, 7.9], [76, 8.6, 8.3, 8.1], [74, 8.8, 8.5, 8.3],
        [72, 9.0, 8.7, 8.5], [70, 9.2, 8.9, 8.7], [68, 9.4, 9.1, 8.9], [66, 9.6, 9.3, 9.1],
        [64, 9.8, 9.5, 9.3], [62, 10.0, 9.7, 9.5], [60, 10.2, 9.9, 9.7], [50, 10.4, 10.1, 9.9],
        [40, 10.6, 10.3, 10.1], [30, 10.8, 10.5, 10.3], [20, 11.0, 10.7, 10.5], [10, 11.2, 10.9, 10.7]
      ],
      '女': [
        [100, 8.1, 8.0, 7.9], [95, 8.2, 8.1, 8.0], [90, 8.3, 8.2, 8.1], [85, 8.6, 8.5, 8.4],
        [80, 8.9, 8.8, 8.7], [78, 9.1, 9.0, 8.9], [76, 9.3, 9.2, 9.1], [74, 9.5, 9.4, 9.3],
        [72, 9.7, 9.6, 9.5], [70, 9.9, 9.8, 9.7], [68, 10.1, 10.0, 9.9], [66, 10.3, 10.2, 10.1],
        [64, 10.5, 10.4, 10.3], [62, 10.7, 10.6, 10.5], [60, 10.9, 10.8, 10.7], [50, 11.1, 11.0, 10.9],
        [40, 11.3, 11.2, 11.1], [30, 11.5, 11.4, 11.3], [20, 11.7, 11.6, 11.5], [10, 11.9, 11.8, 11.7]
      ]
    },
    longjump: {
      '男': [
        [100, 225, 240, 250], [95, 218, 233, 245], [90, 211, 226, 240], [85, 203, 218, 233],
        [80, 195, 210, 225], [78, 191, 206, 221], [76, 187, 202, 217], [74, 183, 198, 213],
        [72, 179, 194, 209], [70, 175, 190, 205], [68, 171, 186, 201], [66, 167, 182, 197],
        [64, 163, 178, 193], [62, 159, 174, 189], [60, 155, 170, 185], [50, 150, 165, 180],
        [40, 145, 160, 175], [30, 140, 155, 170], [20, 135, 150, 165], [10, 130, 145, 160]
      ],
      '女': [
        [100, 196, 200, 202], [95, 190, 194, 196], [90, 184, 188, 190], [85, 177, 181, 183],
        [80, 170, 174, 176], [78, 167, 171, 173], [76, 164, 168, 170], [74, 161, 165, 167],
        [72, 158, 162, 164], [70, 155, 159, 161], [68, 152, 156, 158], [66, 149, 153, 155],
        [64, 146, 150, 152], [62, 143, 147, 149], [60, 140, 144, 146], [50, 135, 139, 141],
        [40, 130, 134, 136], [30, 125, 129, 131], [20, 120, 124, 126], [10, 115, 119, 121]
      ]
    },
    sitreach: {
      '男': [
        [100, 17.6, 19.6, 21.6], [95, 15.9, 17.7, 19.7], [90, 14.2, 15.8, 17.8], [85, 12.3, 13.7, 15.8],
        [80, 10.4, 11.6, 13.8], [78, 9.1, 10.3, 12.4], [76, 7.8, 9.0, 11.0], [74, 6.5, 7.7, 9.6],
        [72, 5.2, 6.4, 8.2], [70, 3.9, 5.1, 6.8], [68, 2.6, 3.8, 5.4], [66, 1.3, 2.5, 4.0],
        [64, 0.0, 1.2, 2.6], [62, -1.3, -0.1, 1.2], [60, -2.6, -1.4, -0.2], [50, -3.8, -2.6, -1.4],
        [40, -5.0, -3.8, -2.6], [30, -6.2, -5.0, -3.8], [20, -7.4, -6.2, -5.0], [10, -8.6, -7.4, -6.2]
      ],
      '女': [
        [100, 21.8, 22.7, 23.5], [95, 20.1, 21.0, 21.8], [90, 18.4, 19.3, 20.1], [85, 16.7, 17.6, 18.4],
        [80, 15.0, 15.9, 16.7], [78, 13.7, 14.6, 15.4], [76, 12.4, 13.3, 14.1], [74, 11.1, 12.0, 12.8],
        [72, 9.8, 10.7, 11.5], [70, 8.5, 9.4, 10.2], [68, 7.2, 8.1, 8.9], [66, 5.9, 6.8, 7.6],
        [64, 4.6, 5.5, 6.3], [62, 3.3, 4.2, 5.0], [60, 2.0, 2.9, 3.7], [50, 1.2, 1.7, 2.5],
        [40, 0.4, 0.5, 1.3], [30, -0.4, -0.7, 0.1], [20, -1.2, -1.9, -1.1], [10, -2.0, -3.1, -2.3]
      ]
    },
    pullup: {
      '男': [
        [100, 13, 14, 15], [95, 12, 13, 14], [90, 11, 12, 13], [85, 10, 11, 12],
        [80, 9, 10, 11], null, [76, 8, 9, 10], null,
        [72, 7, 8, 9], null, [68, 6, 7, 8], null,
        [64, 5, 6, 7], null, [60, 4, 5, 6], [50, 3, 4, 5],
        [40, 2, 3, 4], [30, 1, 2, 3], [20, null, 1, 2], [10, null, null, 1]
      ]
    },
    situp: {
      '女': [
        [100, 50, 51, 52], [95, 48, 49, 50], [90, 46, 47, 48], [85, 43, 44, 45],
        [80, 40, 41, 42], [78, 38, 39, 40], [76, 36, 37, 38], [74, 34, 35, 36],
        [72, 32, 33, 34], [70, 30, 31, 32], [68, 28, 29, 30], [66, 26, 27, 28],
        [64, 24, 25, 26], [62, 22, 23, 24], [60, 20, 21, 22], [50, 18, 19, 20],
        [40, 16, 17, 18], [30, 14, 15, 16], [20, 12, 13, 14], [10, 10, 11, 12]
      ]
    },
    run1000: {
      '男': [
        [100, 235, 230, 220], [95, 245, 235, 225], [90, 255, 240, 230], [85, 262, 247, 237],
        [80, 270, 255, 245], [78, 275, 260, 250], [76, 280, 265, 255], [74, 285, 270, 260],
        [72, 290, 275, 265], [70, 295, 280, 270], [68, 300, 285, 275], [66, 305, 290, 280],
        [64, 310, 295, 285], [62, 315, 300, 290], [60, 320, 305, 295], [50, 340, 325, 315],
        [40, 360, 345, 335], [30, 380, 365, 355], [20, 400, 385, 375], [10, 420, 405, 395]
      ]
    },
    run800: {
      '女': [
        [100, 215, 210, 205], [95, 222, 217, 212], [90, 229, 224, 219], [85, 237, 232, 227],
        [80, 245, 240, 235], [78, 250, 245, 240], [76, 255, 250, 245], [74, 260, 255, 250],
        [72, 265, 260, 255], [70, 270, 265, 260], [68, 275, 270, 265], [66, 280, 275, 270],
        [64, 285, 280, 275], [62, 290, 285, 280], [60, 295, 290, 285], [50, 305, 300, 295],
        [40, 315, 310, 305], [30, 325, 320, 315], [20, 335, 330, 325], [10, 345, 340, 335]
      ]
    }
  };

  /* 单项权重（国标初中组）：50米 20%、1000/800 米 20%、坐位体前屈 10%、
   * 立定跳远 10%、引体向上(男)/仰卧起坐(女) 10%。BMI 15% 与肺活量 15% 本工具不测，
   * 所以总分按「已测项目的权重之和」折算成百分制，并标出已计分几项。 */
  var GB_WEIGHT = {
    sprint50: 0.20, run1000: 0.20, run800: 0.20,
    sitreach: 0.10, longjump: 0.10, pullup: 0.10, situp: 0.10
  };

  function gradeIndex(grade) {
    var g = parseInt(grade, 10);
    return (g === 1 || g === 2 || g === 3) ? g : 2;   // 默认初二
  }

  /** 这个项目对这一性别有没有官方评分表 */
  function scored(id, gender) {
    var g = (gender === '女') ? '女' : '男';
    return !!(GB[id] && GB[id][g]);
  }

  function weightOf(id) { return GB_WEIGHT[id] || 0; }

  /**
   * 成绩 → 国标单项得分（0-100）
   * @param grade 1=初一 2=初二 3=初三（可省略，默认 2）
   * @returns { s: 单项得分, grade: 年级 } 或 null（该项对性别不计分 / 无成绩）
   */
  function scoreOf(id, gender, v, grade) {
    if (v == null || typeof v !== 'number' || !isFinite(v)) return null;
    var g = (gender === '女') ? '女' : '男';
    var t = GB[id] && GB[id][g];
    if (!t) return null;
    var gi = gradeIndex(grade);
    var lower = get(id).dir === "lower";
    for (var i = 0; i < t.length; i++) {
      var row = t[i];
      if (!row) continue;
      var th = row[gi];
      if (th == null) continue;          // 这一档国标对初中不设值
      if (lower ? v <= th + 1e-9 : v >= th - 1e-9) return { s: row[0], grade: gi };
    }
    return { s: 0, grade: gi };          // 差于最低档（10 分）
  }

  /** 总分等级：90 优秀 / 80 良好 / 60 及格 */
  function levelOf(total) {
    if (total == null || !isFinite(total)) return null;
    if (total >= 90) return '优秀';
    if (total >= 80) return '良好';
    if (total >= 60) return '及格';
    return '不及格';
  }

  /**
   * 加权总分：scores = { 项目id: 单项得分 }
   * 只把有分、且有官方权重（且该性别有表）的项目算进去，按权重归一化到百分制。
   * @returns { total, w, n, level } 或 null
   */
  function totalOf(scores) {
    var sum = 0, w = 0, n = 0;
    Object.keys(scores || {}).forEach(function (pid) {
      var sc = scores[pid];
      var wt = weightOf(pid);
      if (sc == null || !wt) return;
      sum += sc * wt; w += wt; n++;
    });
    if (!w) return null;
    var total = sum / w;
    return { total: total, w: w, n: n, level: levelOf(total) };
  }

  return {
    LIST: LIST, IDS: IDS,
    get: get, has: has, isTimed: isTimed, digitsOf: digitsOf, unitOf: unitOf, kindLabel: kindLabel,
    fmt: fmt, fmtUnit: fmtUnit, better: better, bestOf: bestOf, lastOf: lastOf,
    rankRows: rankRows, rankByGender: rankByGender,
    scoreOf: scoreOf, scored: scored, weightOf: weightOf, totalOf: totalOf, levelOf: levelOf,
    gradeIndex: gradeIndex, GB: GB, GB_WEIGHT: GB_WEIGHT
  };
});
