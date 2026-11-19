/* local-auth.js —— 公开版身份替身
 *
 * 这一版软件没有账号体系：谁打开都能用，数据只存在本机。
 * app.js 里原本通过 window.Auth 判断"是不是管理员、能看哪些班"，
 * 这里提供一个同名的空壳，让那些判断全部放行，界面逻辑不用改一行。
 */
(function (root) {
  'use strict';

  var U = {
    id: 'local',
    name: '',
    username: '',
    role: 'owner',
    mods: { pe: 1 },
    teams: ['*'],
    classes: ['*']
  };

  var Auth = {
    /** 启动（没账号，直接成功） */
    boot: function () { return Promise.resolve(U); },
    /** 就绪回调（同步触发，避免白屏等待） */
    ready: function (cb) { try { cb && cb(); } catch (e) {} return Promise.resolve(); },
    /** 当前用户：永远有一个“本机用户”，角色给管理员，业务逻辑全放行 */
    user: function () { return U; },
    isOwner: function () { return true; },
    canMod: function () { return true; },
    canClass: function () { return true; },
    canTeam: function () { return true; },
    classScope: function () { return { all: true, ids: [] }; },
    teamScope: function () { return { all: true, ids: [], names: [] }; },
    /* 没有密码可改、没有账号可退 */
    pwdDialog: null,
    logout: null,
    admin: null
  };

  root.Auth = Auth;
})(window);
