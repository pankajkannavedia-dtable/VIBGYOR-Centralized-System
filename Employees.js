/**
 * ATTENDANCE EMPLOYEES, managed from the Control Center (Super Admin only).
 * The only copy of "Employees" and "Employee_Locations" is in the ATTENDANCE spreadsheet; this screen
 * edits those tabs directly. Logins and passwords are in AUTH_USERS. Nothing is deleted: set the login
 * to INACTIVE.
 */

let BOOK_ = null;
function empBook_() { return BOOK_ || (BOOK_ = SpreadsheetApp.openById(ATTENDANCE_SS_ID)); }

const EMP_FIELDS = ['employeeid', 'name', 'role', 'salary', 'email', 'joiningdate', 'resignationdate', 'department'];
function empKey_(h) { return lc_(h).replace(/[\s_]+/g, ''); }

/** Column position (0-based) of every needed field in a header row. */
function empCols_(header, where) {
  const head = header.map(empKey_), col = {};
  EMP_FIELDS.forEach(k => {
    col[k] = head.indexOf(k);
    if (col[k] < 0) throw new Error('Column not found in ' + where + ': ' + k);
  });
  return col;
}

/** Employees tab of the Attendance sheet, with columns found by header name. */
function empSheet_() {
  const sh = empBook_().getSheetByName('Employees');
  if (!sh) throw new Error('Employees tab not found in the Attendance sheet.');
  const data = sh.getDataRange().getValues();
  return { sh: sh, data: data, col: empCols_(data[0], 'Employees') };
}

/** The login of an employee: Employee ID = username or user ID, else same email. */
function empUser_(empId, email) {
  const id = lc_(empId), mail = lc_(email), users = read_('USERS').filter(u => s_(u.USER_ID));
  return users.find(u => lc_(u.USERNAME) === id) || users.find(u => lc_(u.USER_ID) === id) ||
    (mail ? users.find(u => lc_(u.EMAIL) === mail) : null) || null;
}

/** Employee_Locations tab of the Attendance sheet. */
function locSheet_() {
  const book = empBook_();
  let sh = book.getSheetByName('Employee_Locations');
  if (!sh) {
    sh = book.insertSheet('Employee_Locations');
    sh.appendRow(['Employee ID', 'Location Name', 'Latitude', 'Longitude']);
  }
  return sh;
}

function empDay_(v) {
  return v instanceof Date ? Utilities.formatDate(v, empBook_().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : s_(v);
}

function empList_() {
  const e = empSheet_(), locs = {};
  locSheet_().getDataRange().getValues().slice(1).forEach(r => {
    const k = lc_(r[0]);
    if (k) (locs[k] = locs[k] || []).push({ name: s_(r[1]), lat: s_(r[2]), lon: s_(r[3]) });
  });
  return e.data.slice(1).filter(r => s_(r[e.col.employeeid])).map(r => {
    const id = s_(r[e.col.employeeid]), u = empUser_(id, r[e.col.email]);
    return {
      employeeId: id, name: s_(r[e.col.name]), email: s_(r[e.col.email]), department: s_(r[e.col.department]),
      role: lc_(r[e.col.role]) === 'admin' ? 'Admin' : 'Employee',
      salary: s_(r[e.col.salary]), joiningDate: empDay_(r[e.col.joiningdate]), resignationDate: empDay_(r[e.col.resignationdate]),
      status: u ? up_(u.STATUS) : '', username: u ? s_(u.USERNAME) : '',
      locations: locs[lc_(id)] || []
    };
  });
}

function emp_list(token) { admGuard_(token); return { ok: true, employees: withLock_(empList_) }; }

/** Checks one punch location; returns [name, lat, lon]. */
function empLocation_(l, label) {
  const n = s_(l.name), la = s_(l.lat), lo = s_(l.lon), lat = Number(la), lon = Number(lo);
  if (!n || !la || !lo || isNaN(lat) || isNaN(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
    throw new Error(label + ': give a name, a latitude (-90 to 90) and a longitude (-180 to 180).');
  }
  return [n, lat, lon];
}

/** Gives every employee this one punch location, replacing the ones they had. */
function emp_setLocationForAll(token, loc) {
  admGuard_(token);
  return withLock_(() => {
    invalidate_();
    const l = empLocation_(loc || {}, 'Location'), e = empSheet_(), ls = locSheet_();
    const rows = e.data.slice(1).filter(r => s_(r[e.col.employeeid])).map(r => [s_(r[e.col.employeeid]), clean_(l[0]), l[1], l[2]]);
    if (!rows.length) throw new Error('No employees found.');
    // keep the previous locations in a dated backup tab before replacing them all
    ls.copyTo(empBook_()).setName('Locations_backup_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss'));
    if (ls.getLastRow() > 1) ls.getRange(2, 1, ls.getLastRow() - 1, 4).clearContent();
    ls.getRange(2, 1, rows.length, 4).setValues(rows);
    return { ok: true, count: rows.length, employees: empList_() };
  });
}

/** d = {isNew, employeeId, name, email, department, role, salary, joiningDate, resignationDate, status, password, locations} */
function emp_save(token, d) {
  const me = admGuard_(token);
  withLock_(() => {
    invalidate_();
    d = d || {};
    const id = s_(d.employeeId), name = s_(d.name), email = lc_(d.email), dept = s_(d.department);
    const role = d.role === 'Admin' ? 'Admin' : 'Employee';
    const status = up_(d.status) || 'ACTIVE', password = s_(d.password);

    // 1) check everything before writing anything
    if (!/^[A-Za-z0-9_.-]{3,20}$/.test(id)) throw new Error('Employee ID: 3-20 letters, numbers, dot, dash or underscore.');
    if (!name) throw new Error('Name is required.');
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Email is not valid.');
    if (USER_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');
    if (password) checkPassword_(password);

    const locs = [];
    (d.locations || []).forEach((l, i) => {
      const n = s_(l.name), la = s_(l.lat), lo = s_(l.lon);
      if (!n && !la && !lo) return;
      locs.push([id].concat(empLocation_(l, 'Location ' + (i + 1))));
    });

    const e = empSheet_();
    const rowIdx = e.data.findIndex((r, i) => i > 0 && lc_(r[e.col.employeeid]) === lc_(id));
    if (d.isNew && rowIdx > 0) throw new Error('Employee ID "' + id + '" already exists.');
    if (!d.isNew && rowIdx < 0) throw new Error('Employee not found: ' + id);
    if (rowIdx > 0 && role !== 'Admin' && lc_(e.data[rowIdx][e.col.role]) === 'admin' &&
        e.data.filter((r, i) => i > 0 && lc_(r[e.col.role]) === 'admin').length <= 1) {
      throw new Error('You cannot remove the last Attendance admin.');
    }

    const u = empUser_(id, rowIdx > 0 ? e.data[rowIdx][e.col.email] : email);
    if (!u && !password) throw new Error('This employee has no login yet. Enter a password.');
    if (email && read_('USERS').some(x => lc_(x.EMAIL) === email && (!u || x._row !== u._row))) throw new Error('Email is already used by another user.');
    if (u && s_(u.USER_ID) === s_(me.USER_ID) && status !== 'ACTIVE') throw new Error('You cannot deactivate your own account.');

    if (!u || lc_(u.FULL_NAME) !== lc_(name)) assertUniqueName_(name, u ? u._row : null);

    // salary and dates: only written when they were changed in the form
    const extra = {};
    const old0 = rowIdx > 0 ? e.data[rowIdx] : null;
    const salary = s_(d.salary);
    if (salary !== (old0 ? s_(old0[e.col.salary]) : '')) {
      if (salary && !(Number(salary) >= 0)) throw new Error('Salary must be a number.');
      extra.salary = salary ? Number(salary) : '';
    }
    [['joiningdate', s_(d.joiningDate), 'Joining date'], ['resignationdate', s_(d.resignationDate), 'Resignation date']].forEach(x => {
      if (x[1] === (old0 ? empDay_(old0[e.col[x[0]]]) : '')) return;
      if (x[1] && !/^\d{4}-\d{2}-\d{2}$/.test(x[1])) throw new Error(x[2] + ': use yyyy-mm-dd.');
      extra[x[0]] = x[1] ? Utilities.parseDate(x[1], empBook_().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : '';
    });

    // 2) login
    const rec = { FULL_NAME: name, EMAIL: email, DEPARTMENT: dept, STATUS: status };
    if (password) rec.PASSWORD = password;
    let userId = u ? s_(u.USER_ID) : '';
    if (!u) {
      userId = nextId_('USERS', 'USER_ID', 'U', 4);
      Object.assign(rec, { USER_ID: userId, USERNAME: lc_(id), IS_SUPER_ADMIN: false, CREATED_ON: new Date() });
    }
    write_('USERS', rec, u ? u._row : null);

    // 3) Attendance access
    const acc = read_('ACCESS').find(a => s_(a.USER_ID) === userId && up_(a.SYSTEM_ID) === 'ATTENDANCE');
    const access = { USER_ID: userId, SYSTEM_ID: 'ATTENDANCE', ROLE_ID: 'ATTENDANCE_' + role.toUpperCase(), STATUS: 'ACTIVE' };
    if (!acc) Object.assign(access, { ACCESS_ID: nextId_('ACCESS', 'ACCESS_ID', 'A', 5), GRANTED_BY: s_(me.USERNAME), GRANTED_ON: new Date() });
    write_('ACCESS', access, acc ? acc._row : null);

    // 4) Employees row
    const rowNum = rowIdx > 0 ? rowIdx + 1 : e.sh.getLastRow() + 1;
    const cells = Object.assign({ name: name, role: role, email: email, department: dept }, extra);
    if (rowIdx < 0) cells.employeeid = id;
    Object.keys(cells).forEach(k => {
      const cell = e.sh.getRange(rowNum, e.col[k] + 1);
      if (typeof cells[k] === 'string') cell.setNumberFormat('@');
      cell.setValue(clean_(cells[k]));
    });

    // 5) Employee_Locations: replace this employee's rows
    const ls = locSheet_();
    const old = ls.getDataRange().getDisplayValues();
    for (let i = old.length - 1; i >= 1; i--) if (lc_(old[i][0]) === lc_(id)) ls.deleteRow(i + 1);
    locs.forEach(l => ls.appendRow([l[0], clean_(l[1]), l[2], l[3]]));
  });
  invalidate_();
  return { ok: true, data: adminData_(me), employees: empList_() };
}
