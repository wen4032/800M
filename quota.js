/* quota.js —— 使用情况上报（只统计多少台设备在用、本机规模有多大）
 *
 * 说明：人数、班数上限已彻底取消，本文件不做任何限制判断，仅上报数字。
 *
 * 设计原则：
 *   1. 学生姓名、成绩、班级名，一个字节都不上传；
 *   2. 上传的只有：随机设备码、打开次数、本机总人数（数字）、班数（数字）、浏览器标识、版本号；
 *   3. 云端连不上时完全静默，软件照常在本机使用。
 */
(function (root) {
  'use strict';

  var K_DID  = 'ws_did_v1';        // 随机设备码（非个人信息）
  var K_LAST = 'ws_last_ping_v1';  // 上次上报时间，避免频繁请求
  var VERSION = '1.0.6';

  var CAP_STUDENTS = Infinity;   // 每班人数上限已彻底取消（保留仅为兼容，勿改回有限数字）
  var CAP_CLASSES  = Infinity;   // 班数上限已彻底取消（保留仅为兼容，勿改回有限数字）

  function lsGet(k, dv) { try { var v = localStorage.getItem(k); return v === null ? dv : v; } catch (e) { return dv; } }
  function lsSet(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }

  function deviceId() {
    var d = lsGet(K_DID, '');
    if (d && d.length >= 12) return d;
    d = 'd' + Date.now().toString(36) +
        Math.random().toString(36).slice(2, 10) +
        Math.random().toString(36).slice(2, 10);
    lsSet(K_DID, d);
    return d;
  }

  var cloud = null;
  function client() {
    if (cloud) return cloud;
    if (!root.WorkBuddyCloud || !root.WB_CLOUD_CONF) throw new Error('云端组件未就绪');
    cloud = root.WorkBuddyCloud.createWorkBuddyCloud(root.WB_CLOUD_CONF);
    return cloud;
  }

  var last = { ok: null, total: 0, at: 0, err: '' };
  var inflight = false;

  /** 上报一次（节流 30 秒）。返回 Promise，失败也 resolve，从不抛错 */
  function report(db) {
    return new Promise(function (resolve) {
      var now = Date.now();
      if (inflight || now - last.at < 30000) { resolve(last); return; }
      var students = 0, classes = 0;
      try {
        var cs = (db && db.classes) || [];
        classes = cs.length;
        cs.forEach(function (c) { students += ((c.students || []).length); });
      } catch (e) {}

      inflight = true;
      var p;
      try {
        p = client().database.rpc('ws_ping', {
          p_did: deviceId(),
          p_ver: VERSION,
          p_ua: String(navigator.userAgent || '').slice(0, 180),
          p_students: students,
          p_classes: classes
        });
      } catch (e) {
        inflight = false;
        last.err = 'cloud';
        resolve(last);
        return;
      }

      Promise.resolve(p).then(function (r) {
        var d = (r && r.data !== undefined && r.data !== null) ? r.data : r;
        if (d && d.ok) {
          last.ok = true; last.total = d.total || 0; last.err = '';
          lsSet(K_LAST, String(now));
        } else {
          last.ok = false; last.err = (d && d.msg) || 'fail';
        }
        last.at = now;
        inflight = false;
        resolve(last);
      }).catch(function () {
        last.ok = false; last.err = 'offline';
        last.at = now;
        inflight = false;
        resolve(last);
      });
    });
  }

  root.WSQuota = {
    version: VERSION,
    capStudents: CAP_STUDENTS,
    capClasses: CAP_CLASSES,
    deviceId: deviceId,
    report: report,
    last: function () { return last; }
  };
})(window);
