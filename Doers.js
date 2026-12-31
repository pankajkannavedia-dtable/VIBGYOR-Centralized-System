/**
 * DELEGATION / CHECKLIST DOERS, managed from the Control Center (Super Admin only).
 * A doer is a user in AUTH_USERS with a role (AUTH_USER_ACCESS) in Delegation, Checklist or Help Ticket.
 * The Delegation app reads them straight from these tabs; its own "Doer List" tab is not used.
 * A doer's name is fixed here: tasks are linked to people by FULL_NAME.
 */

const DOER_SYSTEMS = ['DELEGATION', 'CHECKLIST', 'HELP_TICKET'];
const DOER_ROLES = [['ADMIN', 'Admin', true], ['VIEWER', 'Viewer', false], ['TL', 'Team Lead', false], ['DOER', 'Doer', false]];

function doerRoleOf_(userId, systemId) {
  const a = read_('ACCESS').find(x => s_(x.USER_ID) === userId && up_(x.SYSTEM_ID) === systemId && (up_(x.STATUS) || 'ACTIVE') === 'ACTIVE');
  if (!a) return '';
  const r = read_('ROLES').find(x => s_(x.ROLE_ID) === s_(a.ROLE_ID));
  return r ? up_(r.ROLE_CODE) : '';
}

/** Gives (or with roleCode '' removes) one system role. */
function doerSetRole_(userId, systemId, roleCode, by) {
  const same = r => s_(r.USER_ID) === userId && up_(r.SYSTEM_ID) === systemId;
  if (!roleCode) { rewrite_('ACCESS', r => !same(r)); return; }
  const cur = read_('ACCESS').find(same);
  const rec = { USER_ID: userId, SYSTEM_ID: systemId, ROLE_ID: systemId + '_' + roleCode, STATUS: 'ACTIVE' };
  if (!cur) Object.assign(rec, { ACCESS_ID: nextId_('ACCESS', 'ACCESS_ID', 'A', 5), VALID_FROM: '', VALID_TO: '' });
  if (!cur || s_(cur.ROLE_ID) !== rec.ROLE_ID) Object.assign(rec, { GRANTED_BY: by, GRANTED_ON: new Date() });
  write_('ACCESS', rec, cur ? cur._row : null);
}

/** Adds the four roles of each doer system when missing. */
function doerEnsureRoles_() {
  DOER_SYSTEMS.forEach(sys => {
    if (!read_('SYSTEMS').some(x => up_(x.SYSTEM_ID) === sys)) return;
    DOER_ROLES.forEach(([code, name, admin]) => {
      const id = sys + '_' + code;
      if (read_('ROLES').some(r => s_(r.ROLE_ID) === id)) return;
      write_('ROLES', { ROLE_ID: id, SYSTEM_ID: sys, ROLE_CODE: code, ROLE_NAME: name, IS_SYSTEM_ADMIN: admin, STATUS: 'ACTIVE', REMARKS: '' }, null);
    });
  });
}

/** Every user, with their three doer roles. */
function doerList_() {
  return read_('USERS').filter(u => s_(u.USER_ID)).map(u => {
    const id = s_(u.USER_ID), roles = {};
    DOER_SYSTEMS.forEach(s => { roles[s] = doerRoleOf_(id, s); });
    return {
      userId: id, name: s_(u.FULL_NAME) || s_(u.USERNAME), username: s_(u.USERNAME), email: s_(u.EMAIL),
      mobile: s_(u.MOBILE), status: up_(u.STATUS), roles: roles
    };
  });
}

function doer_list(token) { admGuard_(token); return { ok: true, doers: withLock_(() => { invalidate_(); return doerList_(); }) }; }

/** d = {userId ('' = new), name, email, mobile, username, password, status, roles:{DELEGATION, CHECKLIST, HELP_TICKET}} */
function doer_save(token, d) {
  const me = admGuard_(token);
  withLock_(() => {
    invalidate_();
    d = d || {};
    doerEnsureRoles_();
    const email = lc_(d.email), password = s_(d.password), status = up_(d.status) || 'ACTIVE', username = lc_(d.username);
    const users = read_('USERS').filter(x => s_(x.USER_ID));
    const u = s_(d.userId) ? users.find(x => s_(x.USER_ID) === s_(d.userId)) : null;
    if (s_(d.userId) && !u) throw new Error('User not found. Reload the screen and try again.');
    const name = u ? s_(u.FULL_NAME) : s_(d.name);

    // check everything before writing anything
    if (!u) {
      if (!name) throw new Error('Name is required.');
      assertUniqueName_(name, null);
      if (!/^[a-z0-9._-]{3,40}$/.test(username)) throw new Error('Username: 3-40 characters (a-z, 0-9, dot, dash, underscore).');
      if (users.some(x => lc_(x.USERNAME) === username)) throw new Error('Username "' + username + '" is already taken. Edit that user in the list instead.');
      if (!password) throw new Error('Enter a password.');
    }
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Email is not valid.');
    if (email && users.some(x => lc_(x.EMAIL) === email && (!u || x._row !== u._row))) throw new Error('Email is already used by another user.');
    if (USER_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');
    if (password) checkPassword_(password);
    if (u && s_(u.USER_ID) === s_(me.USER_ID) && status !== 'ACTIVE') throw new Error('You cannot deactivate your own account.');
    const roles = {};
    DOER_SYSTEMS.forEach(s => {
      const code = up_((d.roles || {})[s]);
      if (code && !DOER_ROLES.some(x => x[0] === code)) throw new Error('Invalid role: ' + code);
      roles[s] = code;
    });

    const rec = { EMAIL: email, MOBILE: s_(d.mobile), STATUS: status };
    if (password) rec.PASSWORD = password;
    let userId = u ? s_(u.USER_ID) : '';
    if (!u) {
      userId = nextId_('USERS', 'USER_ID', 'U', 4);
      Object.assign(rec, { USER_ID: userId, USERNAME: username, FULL_NAME: name, IS_SUPER_ADMIN: false, CREATED_ON: new Date() });
    }
    write_('USERS', rec, u ? u._row : null);
    DOER_SYSTEMS.forEach(s => doerSetRole_(userId, s, roles[s], s_(me.USERNAME)));
  });
  invalidate_();
  return { ok: true, data: adminData_(me), doers: doerList_() };
}

/** Takes away the Delegation / Checklist / Help Ticket access. The login stays. */
function doer_remove(token, userId) {
  const me = admGuard_(token);
  withLock_(() => {
    invalidate_();
    if (!findUserById_(userId)) throw new Error('User not found.');
    DOER_SYSTEMS.forEach(s => doerSetRole_(s_(userId), s, '', s_(me.USERNAME)));
  });
  invalidate_();
  return { ok: true, data: adminData_(me), doers: doerList_() };
}

/**
 * Run ONCE from the editor: adds the Admin / Viewer / Team Lead / Doer roles, turns the old "User" access into "Doer",
 * and makes every Super Admin an Admin. Nobody else gets access they did not have. Safe to run again.
 */
function setupDoerRoles_RUN_ONCE() {
  withLock_(() => {
    invalidate_();
    doerEnsureRoles_();
    read_('USERS').filter(u => s_(u.USER_ID)).forEach(u => {
      const id = s_(u.USER_ID), boss = isTrue_(u.IS_SUPER_ADMIN);
      DOER_SYSTEMS.forEach(s => {
        const now = doerRoleOf_(id, s);
        const next = boss && (now === '' || now === 'USER') ? 'ADMIN' : (now === 'USER' ? 'DOER' : '');
        if (!next || !read_('ROLES').some(r => s_(r.ROLE_ID) === s + '_' + next)) return;
        doerSetRole_(id, s, next, 'setup');
        Logger.log(s_(u.USERNAME) + ': ' + s + ' -> ' + next);
      });
    });
  });
  invalidate_();
}
